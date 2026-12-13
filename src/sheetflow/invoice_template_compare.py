"""发票报表模板的语义比较器。

比较两份 openpyxl 工作簿的版式、样式、超级表、工作表级名称、条件格式与
元数据，不比较字节、zip 时间戳、XML 序列化顺序、style/dxf 内部编号或
sharedStrings。模板契约测试与 ``make template`` 的重生成门禁共用这一份
比较器；只依赖 openpyxl，不感知生成或交付链路。
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook


def stored_column_width(sheet, index: int) -> float:
    """Excel 会把相邻同宽列合并成一个宽度区间；按列序号找所属区间。"""
    for dimension in sheet.column_dimensions.values():
        if (
            dimension.min is not None
            and dimension.max is not None
            and dimension.min <= index <= dimension.max
        ):
            return dimension.width
    return (
        sheet.sheet_format.defaultColWidth
        or sheet.sheet_format.baseColWidth
        or 8.43
    )


def _color_signature(color) -> tuple | None:
    """颜色只表达语义：RGB 统一大写，主题色保留 theme 与 tint，忽略内部编号。"""
    if color is None:
        return None
    if color.type == "rgb":
        return ("rgb", (color.rgb or "").upper())
    if color.type == "theme":
        return ("theme", color.theme, color.tint)
    if color.type == "indexed":
        return ("indexed", color.indexed)
    if color.type == "auto":
        return ("auto",)
    return (color.type,)


def _font_signature(font) -> tuple:
    return (
        font.name,
        font.sz,
        bool(font.b),
        bool(font.i),
        font.u,
        bool(font.strike),
        font.vertAlign,
        _color_signature(font.color),
    )


def _fill_signature(fill) -> tuple:
    return (
        fill.fill_type,
        _color_signature(fill.fgColor),
        _color_signature(fill.bgColor),
    )


def _border_side_signature(side) -> tuple | None:
    if side is None or side.style is None:
        return None
    return (side.style, _color_signature(side.color))


def _border_signature(border) -> tuple:
    return (
        _border_side_signature(border.left),
        _border_side_signature(border.right),
        _border_side_signature(border.top),
        _border_side_signature(border.bottom),
        _border_side_signature(border.diagonal),
        bool(border.outline),
    )


def _alignment_signature(alignment) -> tuple:
    return (
        alignment.horizontal,
        alignment.vertical,
        bool(alignment.wrap_text),
        alignment.text_rotation or 0,
        alignment.indent or 0,
        bool(alignment.shrink_to_fit),
    )


def _protection_signature(protection) -> tuple:
    return (bool(protection.locked), bool(protection.hidden))


def _value_signature(value):
    """空字符串与空单元格语义相同；其余值原样比较（1 与 1.0 视为相等）。"""
    return None if value == "" else value


def _number_format_signature(number_format: str) -> str:
    return (number_format or "").replace("\\", "")


def _cell_signature(cell) -> tuple:
    value = _value_signature(cell.value)
    # 空白且无显式样式的单元格继承生成机器的默认字体；默认字体不归一，
    # 这里不比较，避免 Excel 模板与 openpyxl 生成器因机器默认字体不同
    # 而误报。带内容或显式样式的单元格仍逐格比较字体。
    font = (
        None
        if value is None and not cell.has_style
        else _font_signature(cell.font)
    )
    return (
        value,
        font,
        _fill_signature(cell.fill),
        _border_signature(cell.border),
        _alignment_signature(cell.alignment),
        _number_format_signature(cell.number_format),
        _protection_signature(cell.protection),
    )


def _column_width_signature(sheet) -> dict[int, float]:
    indices: set[int] = set(range(1, sheet.max_column + 1))
    for dimension in sheet.column_dimensions.values():
        if dimension.min is not None and dimension.max is not None:
            indices.update(range(dimension.min, dimension.max + 1))
    return {index: stored_column_width(sheet, index) for index in sorted(indices)}


def _row_height_signature(sheet, last_row: int) -> dict[int, float]:
    default = sheet.sheet_format.defaultRowHeight
    default = 15.0 if default is None else default
    indices = set(range(1, last_row + 1))
    indices.update(row for row in sheet.row_dimensions if row <= last_row)
    heights: dict[int, float] = {}
    for index in sorted(indices):
        dimension = sheet.row_dimensions.get(index)
        height = dimension.height if dimension is not None else None
        heights[index] = default if height is None else height
    return heights


def _flag(value) -> bool:
    return value is not None and bool(value)


def _differential_style_signature(dxf) -> tuple | None:
    """dxf 的语义签名：字体、数字格式、填充、边框、对齐与保护。

    只比较语义，不比较 dxf 在 styles.xml 里的内部编号；Excel 基线模板与
    openpyxl 生成模板可以用不同的编号表达同一列样式。
    """
    if dxf is None:
        return None
    return (
        _font_signature(dxf.font) if dxf.font is not None else None,
        _number_format_signature(dxf.numFmt.formatCode or "")
        if dxf.numFmt is not None
        else None,
        _fill_signature(dxf.fill) if dxf.fill is not None else None,
        _border_signature(dxf.border) if dxf.border is not None else None,
        _alignment_signature(dxf.alignment)
        if dxf.alignment is not None
        else None,
        _protection_signature(dxf.protection)
        if dxf.protection is not None
        else None,
    )


def _table_column_style_signature(column, workbook) -> tuple | None:
    """表列数据 dxf 的语义签名；``dataDxfId`` 为 None 时返回 None。"""
    if column.dataDxfId is None:
        return None
    return _differential_style_signature(
        workbook._differential_styles[column.dataDxfId]
    )


def _table_signature(table, workbook) -> tuple:
    style = table.tableStyleInfo
    return (
        table.ref,
        style.name if style is not None else None,
        _flag(style.showRowStripes) if style else False,
        _flag(style.showColumnStripes) if style else False,
        _flag(style.showFirstColumn) if style else False,
        _flag(style.showLastColumn) if style else False,
        tuple(column.name for column in table.tableColumns),
        tuple(
            _table_column_style_signature(column, workbook)
            for column in table.tableColumns
        ),
        table.autoFilter.ref if table.autoFilter is not None else None,
        table.totalsRowCount or 0,
        table.headerRowCount if table.headerRowCount is not None else 1,
    )


def _defined_name_signature(names) -> dict[str, tuple]:
    return {
        name: tuple(defined.destinations) for name, defined in names.items()
    }


def _conditional_formatting_signature(sheet) -> list[tuple]:
    rules = []
    for conditional in sheet.conditional_formatting:
        for rule in conditional.rules:
            color = None
            if rule.dxf is not None and rule.dxf.font is not None:
                color = _color_signature(rule.dxf.font.color)
            rules.append(
                (
                    str(conditional.sqref),
                    rule.type,
                    rule.operator,
                    tuple(rule.formula or ()),
                    color,
                )
            )
    return sorted(rules)


def _sheet_semantic_differences(
    reference_sheet, candidate_sheet, reference, candidate
) -> list[str]:
    """收集单个工作表的语义差异摘要；每类最多一条。"""
    sheet_name = reference_sheet.title
    differences: list[str] = []

    def report(label: str, reference_value, candidate_value) -> None:
        if reference_value != candidate_value:
            differences.append(
                f"{sheet_name}: {label}不一致："
                f"{reference_value} != {candidate_value}"
            )

    report(
        "默认行高",
        reference_sheet.sheet_format.defaultRowHeight,
        candidate_sheet.sheet_format.defaultRowHeight,
    )
    report(
        "默认列宽",
        reference_sheet.sheet_format.defaultColWidth,
        candidate_sheet.sheet_format.defaultColWidth,
    )
    report(
        "网格线开关",
        reference_sheet.sheet_view.showGridLines,
        candidate_sheet.sheet_view.showGridLines,
    )
    report(
        "冻结位置",
        reference_sheet.freeze_panes,
        candidate_sheet.freeze_panes,
    )
    report(
        "合并区域",
        sorted(str(area) for area in reference_sheet.merged_cells.ranges),
        sorted(str(area) for area in candidate_sheet.merged_cells.ranges),
    )

    reference_widths = _column_width_signature(reference_sheet)
    candidate_widths = _column_width_signature(candidate_sheet)
    if reference_widths != candidate_widths:
        differing = sorted(
            index
            for index in set(reference_widths) | set(candidate_widths)
            if reference_widths.get(index) != candidate_widths.get(index)
        )
        differences.append(f"{sheet_name}: 列宽不一致：{differing}")

    last_row = max(reference_sheet.max_row, candidate_sheet.max_row)
    reference_heights = _row_height_signature(reference_sheet, last_row)
    candidate_heights = _row_height_signature(candidate_sheet, last_row)
    if reference_heights != candidate_heights:
        differing = sorted(
            row
            for row in set(reference_heights) | set(candidate_heights)
            if reference_heights.get(row) != candidate_heights.get(row)
        )
        differences.append(f"{sheet_name}: 行高不一致：{differing}")

    last_column = max(reference_sheet.max_column, candidate_sheet.max_column)
    cell_differences: list[tuple[str, tuple, tuple]] = []
    for row in range(1, last_row + 1):
        for column in range(1, last_column + 1):
            reference_cell = reference_sheet.cell(row, column)
            candidate_cell = candidate_sheet.cell(row, column)
            reference_signature = _cell_signature(reference_cell)
            candidate_signature = _cell_signature(candidate_cell)
            if reference_signature != candidate_signature:
                cell_differences.append(
                    (
                        reference_cell.coordinate,
                        reference_signature,
                        candidate_signature,
                    )
                )
    if cell_differences:
        coordinate, reference_signature, candidate_signature = (
            cell_differences[0]
        )
        message = (
            f"{sheet_name}!{coordinate}: "
            f"{reference_signature} != {candidate_signature}"
        )
        if len(cell_differences) > 1:
            message += f"（另有 {len(cell_differences) - 1} 个单元格差异）"
        differences.append(message)

    reference_tables = {
        name: _table_signature(reference_sheet.tables[name], reference)
        for name in reference_sheet.tables
    }
    candidate_tables = {
        name: _table_signature(candidate_sheet.tables[name], candidate)
        for name in candidate_sheet.tables
    }
    if reference_tables != candidate_tables:
        differing = sorted(
            name
            for name in set(reference_tables) | set(candidate_tables)
            if reference_tables.get(name) != candidate_tables.get(name)
        )
        differences.append(f"{sheet_name}: 超级表不一致：{differing}")

    report(
        "工作表级名称",
        _defined_name_signature(reference_sheet.defined_names),
        _defined_name_signature(candidate_sheet.defined_names),
    )

    reference_rules = _conditional_formatting_signature(reference_sheet)
    candidate_rules = _conditional_formatting_signature(candidate_sheet)
    if reference_rules != candidate_rules:
        only_reference = [
            rule for rule in reference_rules if rule not in candidate_rules
        ]
        only_candidate = [
            rule for rule in candidate_rules if rule not in reference_rules
        ]
        differences.append(
            f"{sheet_name}: 条件格式不一致："
            f"仅旧模板 {only_reference}；仅候选 {only_candidate}"
        )

    return differences


def semantic_differences(
    reference_path: str | Path,
    candidate_path: str | Path,
    *,
    require_sheetflow_metadata: bool = True,
) -> list[str]:
    """按类别收集两份模板的语义差异摘要；空列表表示语义一致。

    比较范围见 :func:`assert_semantically_identical`。每类差异只报告一条；
    单元格差异合并为首个差异的完整签名与差异数量。
    """
    reference = load_workbook(reference_path)
    candidate = load_workbook(candidate_path)
    differences: list[str] = []
    try:
        if reference.sheetnames != candidate.sheetnames:
            differences.append(
                f"工作表列表不一致："
                f"{reference.sheetnames} != {candidate.sheetnames}"
            )
        reference_names = _defined_name_signature(reference.defined_names)
        candidate_names = _defined_name_signature(candidate.defined_names)
        if reference_names != candidate_names:
            differences.append(
                f"工作簿级名称不一致："
                f"{reference_names} != {candidate_names}"
            )
        for reference_sheet, candidate_sheet in zip(
            reference.worksheets, candidate.worksheets
        ):
            differences.extend(
                _sheet_semantic_differences(
                    reference_sheet, candidate_sheet, reference, candidate
                )
            )

        for label, reference_value, candidate_value in (
            ("creator", reference.properties.creator, candidate.properties.creator),
            (
                "lastModifiedBy",
                reference.properties.lastModifiedBy,
                candidate.properties.lastModifiedBy,
            ),
        ):
            if require_sheetflow_metadata:
                if not (
                    reference_value == candidate_value == "sheetflow"
                ):
                    differences.append(
                        f"元数据 {label} 不一致："
                        f"{reference_value} != {candidate_value}"
                    )
            elif reference_value != candidate_value:
                differences.append(
                    f"元数据 {label} 不一致："
                    f"{reference_value} != {candidate_value}"
                )
    finally:
        reference.close()
        candidate.close()
    return differences


def assert_semantically_identical(
    reference_path: str | Path,
    candidate_path: str | Path,
    *,
    require_sheetflow_metadata: bool = True,
) -> None:
    """比较两份模板的语义等价性：版式、样式、表、名称与约束，不比较字节。

    逐项比较工作簿结构、使用范围内每个单元格的值与样式、精确列宽/行高、
    合并、冻结、网格线、超级表、工作表级名称、条件格式与元数据；默认字体
    随生成机器，不比较，空白且无显式样式的单元格字体也不比较。忽略 zip
    时间戳、XML 序列化顺序、style/dxf 内部编号、sharedStrings 与打印设置等
    不影响 Excel 行为或版式语义的差异。

    ``require_sheetflow_metadata`` 为 True 时要求 creator/lastModifiedBy 都是
    ``sheetflow``（模板契约与 ``make template`` 门禁）；比较交付版时传 False，
    只要求两边一致，因为 Excel 保存会把 lastModifiedBy 改成当前用户。
    """
    differences = semantic_differences(
        reference_path,
        candidate_path,
        require_sheetflow_metadata=require_sheetflow_metadata,
    )
    if differences:
        raise AssertionError("\n".join(differences))

