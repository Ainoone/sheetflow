"""把发票报表模板写成只含两张报表的干净交付版，并提供票种块读取契约。
"""

from __future__ import annotations

import logging
import shutil
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path
from string import Template
from typing import Any

import pandas as pd
import xlwings as xw

from .common import pop_required
from .invoice_excel import (
    ParsedReference,
    apply_expanded_row_heights,
    canonical_reference,
    parse_reference,
)
from .invoice_report import (
    SIDE_BUYER,
    SIDE_SELLER,
    CounterpartySide,
    ReportPeriod,
    ReportPlan,
)
from .invoice_template import INVOICE_TEMPLATE_PATH, invoice_template_for_use
from .invoice_template_generator import (
    COMPANY_SUMMARY_TABLE,
    DETAIL_ANCHORS,
    DETAIL_CONTENT,
    DETAIL_SHEET,
    DETAIL_TABLE,
    HEADER_DATA_SUMMARY_ROW,
    HEADER_PERIOD_ROW,
    HEADER_TEXT_ANCHORS,
    HEADER_TITLE_ROW,
    SUMMARY_ANCHORS,
    SUMMARY_CONTENT,
    SUMMARY_SHEET,
    ColumnLayout,
    NamedGridAnchors,
)
from .named_ranges import NamedRangeDict
from .user_errors import (
    ERR_MISSING_NAMED_RANGE,
    ERR_OUTPUT_PATH,
    ascii_safe,
    format_user_error,
)

_LOGGER = logging.getLogger(__name__)

TICKET_SUMMARY_NAME = SUMMARY_ANCHORS.ticket_summary.name
MISSING_TICKET_TEXT = "—"
# 方向决定的对方名称列标题；其余静态列文案来自生成器。
_COUNTERPARTY_HEADER_BY_SIDE = {
    SIDE_SELLER: "销方名称",
    SIDE_BUYER: "购买方名称",
}
# 缺值显示：序号留空，占比为零分母时显示破折号。
_MISSING_TEXT_BY_ROLE: dict[str, str | None] = {
    "sequence": "",
    "ratio": "—",
}


@dataclass(frozen=True)
class TextCellSpec:
    """按工作表级名称写入的单格文本：名称与 ``string.Template`` 模板。

    名称是模板产物（由 ``invoice_template_generator`` 创建），模板与值映射
    属于渲染层；生成器与 ``invoice_report`` 都不承载运行时文案。
    """

    name: str
    template: str

    def render(self, values: Mapping[str, str]) -> str:
        """用预格式化值替换模板占位符；缺值立即失败。"""
        return Template(self.template).substitute(values)


# 表头区名称按生成器锚点的行号取，避免渲染层另写一套名称。
_HEADER_TEXT_NAME_BY_ROW = {
    anchor.row: anchor.name for anchor in HEADER_TEXT_ANCHORS
}
# 两张表共享的表头区文本规格；同一组名称分别定义在两表。
HEADER_TITLE_TEXT = TextCellSpec(
    _HEADER_TEXT_NAME_BY_ROW[HEADER_TITLE_ROW],
    "${company} · ${direction}全量发票数据分析",
)
HEADER_PERIOD_TEXT = TextCellSpec(
    _HEADER_TEXT_NAME_BY_ROW[HEADER_PERIOD_ROW],
    "发票期间：${period}，金额单位：元",
)
HEADER_DATA_SUMMARY_TEXT = TextCellSpec(
    _HEADER_TEXT_NAME_BY_ROW[HEADER_DATA_SUMMARY_ROW],
    "金额（不含税）：${amount} 、税额：${tax} ，价税合计：${gross} 元",
)
HEADER_TEXT_SPECS: tuple[TextCellSpec, ...] = (
    HEADER_TITLE_TEXT,
    HEADER_PERIOD_TEXT,
    HEADER_DATA_SUMMARY_TEXT,
)
# 发票明细 B5 信息摘要的两条变体：无异常与有异常。
INVOICE_NOTE_NO_ANOMALY_TEXT = TextCellSpec(
    DETAIL_ANCHORS.invoice_note.name,
    "注：本期无抬头异常。",
)
INVOICE_NOTE_ANOMALY_TEXT = TextCellSpec(
    DETAIL_ANCHORS.invoice_note.name,
    "注：抬头异常 ${count} 份、价税合计 ${gross} 元，"
    "不得作为企业所得税税前扣除凭证，应在汇算清缴期结束前要求对方换开"
    "（换开后金额不变，本表不扣减）。",
)


def _counterparty_header(counterparty_side: CounterpartySide) -> str:
    """对方名称列的列标题，按已判定的语义侧别选择文案。"""
    return _COUNTERPARTY_HEADER_BY_SIDE[counterparty_side]


def _table_frame(
    frame: pd.DataFrame,
    columns: tuple[ColumnLayout, ...],
    *,
    header_role: str,
    header: str,
) -> pd.DataFrame:
    """按静态列从计划行帧投影表帧；方向标题覆盖对应角色的静态文案。

    只选静态列、换列标题并保留原始 Python 类型；缺值占位按角色填充，没有
    该角色的帧不受影响：``None`` 的序号写成空串、``None`` 的占比写成破折号。
    """
    labels = [
        header if column.role == header_role else column.label
        for column in columns
    ]
    projected = frame.loc[:, [column.role for column in columns]].copy()
    for role, text in _MISSING_TEXT_BY_ROLE.items():
        if role in projected.columns:
            projected[role] = projected[role].where(
                projected[role].notna(), text
            )
    projected.columns = pd.Index(labels)
    return projected.astype(object)


def summary_table_frame(plan: ReportPlan) -> pd.DataFrame:
    """公司汇总对方块的 DataFrame；列序与标签来自模板生成器静态列。

    对方名称列标题由方向决定；序号缺失写空串、占比缺分母写破折号，保持与
    交付版显示一致。
    """
    return _table_frame(
        plan.counterparty_frame,
        SUMMARY_CONTENT.counterparty_columns,
        header_role="name",
        header=_counterparty_header(plan.counterparty_side),
    )


def detail_table_frame(plan: ReportPlan) -> pd.DataFrame:
    """发票明细的 DataFrame；列序、标签与角色来自模板生成器静态列。

    对方名称列标题由方向决定；各列按角色从明细行帧取列，保留原始 Python
    类型（日期保持 ``date``，长号码与识别号保持文本）。
    """
    return _table_frame(
        plan.detail_frame,
        DETAIL_CONTENT.detail_columns,
        header_role="counterparty",
        header=_counterparty_header(plan.counterparty_side),
    )


def _local_name(name: str) -> str:
    """去掉 xlwings 工作表级名称的 sheet 前缀。"""
    return name.rsplit("!", 1)[-1]


def _expected_cell(row: int, column: int) -> ParsedReference:
    """单格名称的期望引用：全绝对、无范围。"""
    return ParsedReference.absolute_cell(row, column)


def _expected_grid(named: NamedGridAnchors) -> ParsedReference:
    """网格名称的期望引用：两端全绝对、带范围。"""
    return ParsedReference.absolute_grid(
        named.first_row,
        named.first_column,
        named.last_row,
        named.last_column,
    )


def _ticket_summary_shape() -> tuple[int, int]:
    """票种块输入区的行列数；几何只来自生成器命名网格锚点。"""
    named = SUMMARY_ANCHORS.ticket_summary
    return (
        named.last_row - named.first_row + 1,
        named.last_column - named.first_column + 1,
    )


def _require_sheet_scoped_name(
    sheet: xw.Sheet, name: str, expected: ParsedReference
) -> None:
    """写数据前预检工作表级名称：缺失、错名、错址或形式不符就中止。

    只认当前工作表的工作表级名称；解析 ``Name.RefersTo``，要求全绝对、
    精确范围形状，且单格名称不接受 ``$B$5:$B$5`` 这类范围形式。跨表
    引用与非法引用一律拒绝。地址不一致与形式不符使用不同文案；两者都报
    ``ERR_MISSING_NAMED_RANGE``。不做地址回退，旧模板缺名称时要求执行
    ``make template``。
    """
    expected_text = canonical_reference(expected)
    actual: ParsedReference | None = None
    for name_obj in sheet.names:
        if _local_name(name_obj.name).casefold() != name.casefold():
            continue
        try:
            parsed = parse_reference(name_obj.refers_to or "")
        except Exception:
            actual = None
            break
        actual = parsed
        if (
            parsed.sheet is None
            or parsed.sheet.casefold() != sheet.name.casefold()
        ):
            break
        if parsed.matches(expected):
            return
        break

    if (
        actual is not None
        and actual.sheet is not None
        and actual.sheet.casefold() == sheet.name.casefold()
        and actual.is_fully_absolute()
        and actual.has_range == expected.has_range
    ):
        actual_text = canonical_reference(actual)
        raise RuntimeError(
            format_user_error(
                ERR_MISSING_NAMED_RANGE,
                f"Named range {name} on sheet {sheet.name} points to "
                f"{actual_text}, expected {expected_text}; run `make template` "
                "to regenerate the template",
                f"工作表「{sheet.name}」的命名区域 {name} 指向 {actual_text}，"
                f"应为 {expected_text}；请执行 make template 重新生成模板。",
            )
        )

    raise RuntimeError(
        format_user_error(
            ERR_MISSING_NAMED_RANGE,
            f"Missing or invalid named range {name} on sheet {sheet.name}; "
            f"expected the fully absolute address {expected_text}; names must "
            "point to this sheet, use absolute references, and single-cell "
            "names must not use a range shape; run `make template` to "
            "regenerate the template",
            (
                f"工作表「{sheet.name}」缺少命名区域 {name} 或形式不符："
                "名称必须指向本表、使用全绝对引用，单格名称不接受范围形状；"
                f"应为 {expected_text}；请执行 make template 重新生成模板。"
            ),
        )
    )


def _header_text_requirements() -> tuple[tuple[str, ParsedReference], ...]:
    """表头区三格名称与生成器锚点给出的期望单元格；两表同名同址。"""
    return tuple(
        (anchor.name, _expected_cell(anchor.row, anchor.column))
        for anchor in HEADER_TEXT_ANCHORS
    )


def _require_sheet_names(
    sheet: xw.Sheet,
    requirements: tuple[tuple[str, ParsedReference], ...],
) -> None:
    """逐个预检工作表级名称；任一缺失、形式不符或错址即中止。"""
    for name, expected in requirements:
        _require_sheet_scoped_name(sheet, name, expected)


def _ticket_input_columns() -> tuple[ColumnLayout, ...]:
    """票种块命名网格覆盖的静态输入列（D–G）。"""
    ticket_anchors = SUMMARY_ANCHORS.ticket_block
    named = SUMMARY_ANCHORS.ticket_summary
    first = named.first_column - ticket_anchors.start_column
    last = named.last_column - ticket_anchors.start_column
    return SUMMARY_CONTENT.ticket_columns[first : last + 1]


def _ticket_input_roles() -> tuple[str, ...]:
    """票种块输入列的角色名，顺序与命名网格一致。"""
    return tuple(column.role for column in _ticket_input_columns())


def _ticket_input_rows(plan: ReportPlan) -> list[list[Any]]:
    """票种块 4×4 输入值：按命名网格切片静态列角色，缺类整行写破折号。

    静态类别标签、占比公式与合计行由模板承载，运行时只写 D8:G11；数据来自
    计划层的票种行帧，缺类由份数为 0 判定。
    """
    roles = list(_ticket_input_roles())
    projected = plan.ticket_frame.loc[:, roles]
    rows: list[list[Any]] = []
    for _, record in projected.iterrows():
        if record["count"] == 0:
            rows.append([MISSING_TICKET_TEXT] * len(roles))
        else:
            rows.append([record[role] for role in roles])
    return rows


def _normalize_ticket_rows(
    rows: list[list[Any]], roles: tuple[str, ...]
) -> list[list[Any]]:
    """按静态输入列角色归一票种块：份数转 int，整行缺类归一为 0。"""
    count_index = roles.index("count")
    normalized: list[list[Any]] = []
    for row in rows:
        cells = [0 if cell == MISSING_TICKET_TEXT else cell for cell in row]
        count = cells[count_index]
        cells[count_index] = 0 if count in (None, "") else int(count)
        normalized.append(cells)
    return normalized


def _ticket_summary_rows(value: Any, sheet_name: str) -> list[list[Any]]:
    """校验名称读取值为生成器锚点给定的行列数，并按静态输入列角色归一。"""
    rows = value if isinstance(value, list) else [[value]]
    row_count, column_count = _ticket_summary_shape()
    shape_ok = len(rows) == row_count and all(
        isinstance(row, list) and len(row) == column_count
        for row in rows
    )
    if not shape_ok:
        raise RuntimeError(
            format_user_error(
                ERR_MISSING_NAMED_RANGE,
                f"Named range {TICKET_SUMMARY_NAME} on sheet {sheet_name} must "
                f"cover {row_count}x{column_count} cells; run `make template` "
                "to regenerate the template",
                f"工作表「{sheet_name}」的命名区域 {TICKET_SUMMARY_NAME} 不是 "
                f"{row_count}×{column_count}；请执行 make template 重新生成模板。",
            )
        )
    return _normalize_ticket_rows(rows, _ticket_input_roles())


def read_ticket_summary(sheet: xw.Sheet) -> list[list[Any]]:
    """读取公司汇总的票种块输入区（sheet 级 ``Report_TicketSummary``）。

    只对 ``write_clean_invoice_report`` 产出的交付版调用；写入侧已在写数据
    前预检名称地址，本函数不重复校验地址。返回 4×4 列表：行序固定为
    ``TICKET_CATEGORIES``，列序为 ``SUMMARY_CONTENT.ticket_columns`` 的
    D–G 输入列（当前为 count/amount/tax/gross）。份数按 ``count`` 角色归一
    为 ``int``；缺类整行的「—」归一为 0，非缺类行的其他列保持 Excel 返回值。
    名称缺失或形状不是 4×4 时抛 ``ERR_MISSING_NAMED_RANGE``。
    """
    data = NamedRangeDict(sheet).data
    value = pop_required(data, TICKET_SUMMARY_NAME, source=sheet.name)
    return _ticket_summary_rows(value, sheet.name)


def _period_text(period: ReportPeriod | None) -> str:
    """期间文本固定为 ``起 至 止``；没有期间显示破折号。

    起止同日也写全，不压缩为单日。
    """
    if period is None:
        return "—"
    return f"{period.start.isoformat()} 至 {period.end.isoformat()}"


def _header_text_values(plan: ReportPlan) -> dict[str, dict[str, str]]:
    """共享表头区三格的预格式化值：期间缺值写破折号，金额两位小数。

    按规格名返回，写入侧遍历 ``HEADER_TEXT_SPECS``；新增规格漏给值会在
    写入时以 ``KeyError`` 响亮失败，不会静默漏写。
    """
    return {
        HEADER_TITLE_TEXT.name: {
            "company": plan.identity.company_label,
            "direction": plan.identity.direction,
        },
        HEADER_PERIOD_TEXT.name: {"period": _period_text(plan.period)},
        HEADER_DATA_SUMMARY_TEXT.name: {
            "amount": f"{plan.totals.amount:,.2f}",
            "tax": f"{plan.totals.tax:,.2f}",
            "gross": f"{plan.totals.gross:,.2f}",
        },
    }


def _invoice_note(plan: ReportPlan) -> tuple[TextCellSpec, dict[str, str]]:
    """B5 信息摘要的变体与值：无异常不占位，有异常写整数份数与两位小数金额。"""
    if plan.header_anomaly.count == 0:
        return INVOICE_NOTE_NO_ANOMALY_TEXT, {}
    return INVOICE_NOTE_ANOMALY_TEXT, {
        "count": str(plan.header_anomaly.count),
        "gross": f"{plan.header_anomaly.gross:,.2f}",
    }


def _write_text_cell(
    sheet: xw.Sheet,
    spec: TextCellSpec,
    values: Mapping[str, str],
) -> None:
    """按工作表级名称写单格文本；只写值，不使用地址回退。"""
    sheet.range(spec.name).value = spec.render(values)


def _write_shared_header(sheet: xw.Sheet, plan: ReportPlan) -> None:
    """按名称写两张表共享的第 2–4 行表头文案；字体与行高由模板承载。

    第 1 行模板留白，第 5 行各表自定；运行时只写值，不再重复套样式或行高，
    也不使用地址回退。
    """
    values_by_name = _header_text_values(plan)
    for spec in HEADER_TEXT_SPECS:
        _write_text_cell(sheet, spec, values_by_name[spec.name])


def _write_invoice_note(sheet: xw.Sheet, plan: ReportPlan) -> None:
    """按 ``Report_InvoiceNote`` 写 B5 信息摘要；只写值。"""
    spec, values = _invoice_note(plan)
    _write_text_cell(sheet, spec, values)


def _write_company_summary(sheet: xw.Sheet, plan: ReportPlan) -> None:
    """按计划直接写公司汇总，不构造中间视图类型树。

    共享表头区来自动态计划；票种块只按名称写 4×4 输入区，静态标签、占比
    公式与合计行由模板承载；对方块由超级表更新，并只为 Excel 扩展出的数据
    行套用行高。公司汇总不再写末尾注释。
    """
    _write_shared_header(sheet, plan)
    named = SUMMARY_ANCHORS.ticket_summary
    sheet.range(named.name).value = _ticket_input_rows(plan)
    anchors = SUMMARY_ANCHORS.counterparty_block
    data_row_count = len(plan.counterparty_frame)
    sheet.tables[COMPANY_SUMMARY_TABLE].update(
        summary_table_frame(plan), index=False
    )
    apply_expanded_row_heights(sheet, anchors, data_row_count=data_row_count)


def _write_invoice_detail(sheet: xw.Sheet, plan: ReportPlan) -> None:
    """按计划直接写发票明细，不构造中间视图类型树。

    共享表头区只写第 2–4 行；抬头异常信息摘要随后按工作表级名称写入 B5，
    只写值，字体与行高由模板承载。明细超级表由 ``update`` 接收 DataFrame，
    行扩展交给 Excel；表更新后只为 Excel 扩展出的数据行写行高。明细无汇总
    行，不写任何打印设置。
    """
    _write_shared_header(sheet, plan)
    _write_invoice_note(sheet, plan)
    sheet.tables[DETAIL_TABLE].update(detail_table_frame(plan), index=False)
    data_row_count = len(plan.detail_frame)
    apply_expanded_row_heights(
        sheet, DETAIL_ANCHORS.grid, data_row_count=data_row_count
    )


def write_clean_invoice_report(
    output_path: str | Path,
    plan: ReportPlan,
    *,
    template_path: str | Path = INVOICE_TEMPLATE_PATH,
    app: xw.App | None = None,
) -> Path:
    """用模板生成只含「公司汇总」与「发票明细」的干净交付版。

    复制模板到输出路径后打开副本：先逐个预检全部 8 个 defined name（两表各
    三个表头区文本名称 + ``Report_TicketSummary`` / ``Report_InvoiceNote``），
    再按计划直接写公司汇总（不再写末尾注释）、按名称与 ``TextCellSpec``
    写表头区与 4×4 输入区，并按名称把抬头异常信息摘要写入发票明细 B5；
    两张超级表通过 ``update`` 接收 DataFrame（不写索引），行扩展交给
    Excel；明细无汇总行，不写任何打印设置。模板本身只读，工作簿保存后保持
    打开。模板缺失时由 ``invoice_template_for_use`` 生成临时模板继续。

    Args:
        output_path: 输出路径；必须不存在。
        plan: 已计算好的报表计划。
        template_path: 发票报表模板路径；缺失时回退到临时生成的模板。
        app: 指定 Excel 实例；Run main 传入调用者所在实例，避免多实例时
            交付版开到另一个 Excel。

    Returns:
        实际写出的路径；工作簿保持打开。

    Raises:
        ValueError: 输出路径已存在。
    """
    output = Path(output_path)
    if output.exists():
        raise ValueError(
            format_user_error(
                ERR_OUTPUT_PATH,
                f"Output already exists: {ascii_safe(output)}",
                f"输出文件已存在：{output}",
            )
        )

    book = None
    try:
        # 模板只作为复制来源；临时生成的模板随上下文退出清理。
        with invoice_template_for_use(template_path, app=app) as template:
            shutil.copyfile(template, output)
        book = app.books.open(str(output)) if app is not None else xw.Book(str(output))
        summary = book.sheets[SUMMARY_SHEET]
        detail = book.sheets[DETAIL_SHEET]
        # 写任何数据前逐个预检全部 8 个 defined name（两表各三个表头区文本
        # 名称 + 票种输入区 / 信息摘要）；旧模板缺名称或地址漂移时明确失败，
        # 绝不按地址回退。
        ticket = SUMMARY_ANCHORS.ticket_summary
        note = DETAIL_ANCHORS.invoice_note
        header_names = _header_text_requirements()
        _require_sheet_names(
            summary,
            (*header_names, (ticket.name, _expected_grid(ticket))),
        )
        _require_sheet_names(
            detail,
            (
                *header_names,
                (note.name, _expected_cell(note.row, note.column)),
            ),
        )
        _write_company_summary(summary, plan)
        _write_invoice_detail(detail, plan)
        summary.activate()
        book.save()
    except BaseException:
        # 失败时关闭副本并删除半成品；模板与旧输出都不动。
        if book is not None:
            try:
                book.close()
            except Exception:
                _LOGGER.warning(
                    "Failed to close workbook after clean report error",
                    exc_info=True,
                )
        try:
            output.unlink(missing_ok=True)
        except OSError as cleanup_error:
            _LOGGER.warning("无法清理半成品输出 %s: %s", output, cleanup_error)
        raise
    return output
