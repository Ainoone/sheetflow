


from __future__ import annotations

import re
from dataclasses import dataclass

import xlwings as xw
from xlwings.utils import col_name

from .invoice_template_generator import (
    BlockAnchors,
    NamedCellAnchors,
    NamedGridAnchors,
)

_CELL_REFERENCE = re.compile(
    r"^(?P<column_absolute>\$?)(?P<column>[A-Za-z]{1,3})"
    r"(?P<row_absolute>\$?)(?P<row>\d+)"
    r"(?::(?P<last_column_absolute>\$?)(?P<last_column>[A-Za-z]{1,3})"
    r"(?P<last_row_absolute>\$?)(?P<last_row>\d+))?$"
)
_SHEET_PREFIX = re.compile(
    r"^(?:'(?P<quoted>(?:[^']|'')+)'|(?P<plain>[^!]+))!"
    r"(?P<reference>.+)$"
)


@dataclass(frozen=True)
class CellReference:
    """A1 引用的一个端点；absolute 标记保留 ``$`` 形式。"""

    row: int
    column: int
    absolute_row: bool
    absolute_column: bool


@dataclass(frozen=True)
class ParsedReference:
    """``Name.RefersTo`` 解析结果；保留 sheet、范围形状与绝对性。"""

    sheet: str | None
    first: CellReference
    last: CellReference
    has_range: bool

    @classmethod
    def absolute_cell(cls, row: int, column: int) -> ParsedReference:
        """构造全绝对单格期望引用。"""
        cell = CellReference(row, column, True, True)
        return cls(sheet=None, first=cell, last=cell, has_range=False)

    @classmethod
    def absolute_grid(
        cls,
        first_row: int,
        first_column: int,
        last_row: int,
        last_column: int,
    ) -> ParsedReference:
        """构造全绝对网格期望引用。"""
        first = CellReference(first_row, first_column, True, True)
        last = CellReference(last_row, last_column, True, True)
        return cls(sheet=None, first=first, last=last, has_range=True)

    def is_fully_absolute(self) -> bool:
        """所有端点是否都带 ``$``。"""
        cells = (self.first, self.last) if self.has_range else (self.first,)
        return all(
            cell.absolute_row and cell.absolute_column for cell in cells
        )

    def same_geometry(self, other: ParsedReference) -> bool:
        """范围形状与两端行列是否一致。"""
        return self.has_range == other.has_range and (
            self.first.row,
            self.first.column,
            self.last.row,
            self.last.column,
        ) == (
            other.first.row,
            other.first.column,
            other.last.row,
            other.last.column,
        )

    def matches(self, other: ParsedReference) -> bool:
        """形式全绝对且几何一致；sheet 由调用方单独校验。"""
        return self.is_fully_absolute() and self.same_geometry(other)


def _column_number(letters: str) -> int:
    """A1 列字母转 1-based 列号。"""
    number = 0
    for letter in letters.upper():
        number = number * 26 + ord(letter) - ord("A") + 1
    return number


def _sheet_name(raw: str) -> str:
    """去掉 Excel 的单引号并拒绝外部/3D 引用。"""
    sheet = raw
    if sheet.startswith("'"):
        if len(sheet) < 2 or not sheet.endswith("'"):
            raise ValueError("unterminated sheet name")
        sheet = sheet[1:-1].replace("''", "'")
    if not sheet:
        raise ValueError("empty sheet name")
    if any(character in sheet for character in "[]:"):
        raise ValueError("unsupported sheet reference")
    return sheet


def parse_reference(refers_to: str) -> ParsedReference:
    """解析 ``Name.RefersTo``；只接受单个 A1 单元格或两端 A1 范围。

    前导 ``=`` 与带引号/不带引号的 sheet 前缀都接受。公式、外部引用、
    3D 引用、union、整列/整行与空引用抛 ``ValueError``。
    """
    text = refers_to.strip()
    if text.startswith("="):
        text = text[1:].strip()
    if not text:
        raise ValueError("empty reference")

    sheet: str | None = None
    reference = text
    if "!" in text:
        sheet_match = _SHEET_PREFIX.fullmatch(text)
        if sheet_match is None:
            raise ValueError(f"unsupported reference: {text}")
        quoted = sheet_match.group("quoted")
        raw_sheet = quoted if quoted is not None else sheet_match.group("plain")
        if raw_sheet is None:
            raise ValueError("empty sheet name")
        if quoted is not None:
            raw_sheet = raw_sheet.replace("''", "'")
        sheet = _sheet_name(raw_sheet)
        reference = sheet_match.group("reference")

    match = _CELL_REFERENCE.fullmatch(reference)
    if match is None:
        raise ValueError(f"unsupported reference: {reference}")

    first = CellReference(
        row=int(match.group("row")),
        column=_column_number(match.group("column")),
        absolute_row=bool(match.group("row_absolute")),
        absolute_column=bool(match.group("column_absolute")),
    )
    if match.group("last_row") is None:
        last = first
        has_range = False
    else:
        last = CellReference(
            row=int(match.group("last_row")),
            column=_column_number(match.group("last_column")),
            absolute_row=bool(match.group("last_row_absolute")),
            absolute_column=bool(match.group("last_column_absolute")),
        )
        has_range = True

    if first.row < 1 or first.column < 1 or last.row < 1 or last.column < 1:
        raise ValueError("row and column must be positive")
    return ParsedReference(
        sheet=sheet,
        first=first,
        last=last,
        has_range=has_range,
    )


def canonical_reference(parsed: ParsedReference) -> str:
    """输出全绝对 defined-name 形式（``$D$8:$G$11`` / ``$B$5``）。"""
    first = f"${col_name(parsed.first.column)}${parsed.first.row}"
    if not parsed.has_range:
        return first
    return f"{first}:${col_name(parsed.last.column)}${parsed.last.row}"


def plain_cell(row: int, column: int) -> str:
    """普通 A1 单元格地址（不带 ``$``）。"""
    return f"{col_name(column)}{row}"


def address(row: int, column: int) -> str:
    """兼容旧名；普通 A1 单元格地址。新代码用 ``plain_cell``。"""
    return plain_cell(row, column)


def plain_range(
    first_row: int,
    first_column: int,
    last_row: int,
    last_column: int,
) -> str:
    """普通 A1 范围地址（不带 ``$``）。"""
    return (
        f"{plain_cell(first_row, first_column)}:"
        f"{plain_cell(last_row, last_column)}"
    )


def named_grid_address(named: NamedGridAnchors) -> str:
    """命名网格的普通 A1 地址（如 D8:G11）；行列号全部来自生成器锚点。"""
    return plain_range(
        named.first_row,
        named.first_column,
        named.last_row,
        named.last_column,
    )


def named_cell_address(named: NamedCellAnchors) -> str:
    """命名单元格的普通 A1 地址（如 B5）；行列号全部来自生成器锚点。"""
    return plain_cell(named.row, named.column)


def apply_expanded_row_heights(
    sheet: xw.Sheet,
    anchors: BlockAnchors,
    *,
    data_row_count: int,
) -> None:
    """只为 Excel 扩展出来的数据行写行高；模板静态行由模板承载。

    首数据行是模板占位行，块标题、列标题与合计行同样由模板承载，运行时都
    不再重写。``table.update`` 扩展出来的 ``data_row_count - 1`` 行不继承
    模板行高，由这里写到 ``anchors.data_height``；``data_row_count`` 为 0
    或 1 时不写。行高是行级属性，单列锚点足够，不触碰 A 列（A 列可能是
    留白列）。
    """
    if data_row_count <= 1:
        return
    first_expanded_row = anchors.first_data_row + 1
    last_expanded_row = anchors.first_data_row + data_row_count - 1
    sheet.range(
        f"{address(first_expanded_row, anchors.start_column)}:"
        f"{address(last_expanded_row, anchors.start_column)}"
    ).row_height = anchors.data_height
