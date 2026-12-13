"""用 openpyxl 生成「发票报表模板.xlsx」，并承载全部静态版式数据。

自包含的模板生成器：只依赖标准库与 openpyxl
"""

from __future__ import annotations

import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Literal

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

_LOGGER = logging.getLogger(__name__)

COLOR_DARK = "#263445"
COLOR_NEGATIVE = "#B42318"
HEADER_FILL = "#E7EDF2"
BORDER_COLOR = "#A6A6A6"

SUMMARY_SHEET = "公司汇总"
DETAIL_SHEET = "发票明细"
DEFAULT_ROW_HEIGHT = 14
# 数字格式是生成器静态数据；模板契约与交付链直接消费这些 Excel 格式串。
MONEY = "#,##0.00"
PERCENT = "0.00%"
DATE = "yyyy-mm-dd"
TEXT = "@"


@dataclass(frozen=True)
class SheetLayout:
    """一张表的版式数据：Excel 存储列宽、行高、冻结地址与文本行。只承载数据。

    ``widths`` 是 Excel 的存储列宽（``<col width>``），不是界面显示的字符数；
    显示宽度 = 存储值 − 默认字体 padding（本机 0.6328125）。
    """

    widths: dict[int, float]
    heights: dict[int, float]
    freeze: str
    title_row: int
    # 共享表头区的空白/摘要行与 spacer：只落正文字体，不写文案。
    text_rows: tuple[int, ...]


@dataclass(frozen=True)
class SheetContent:
    """一张表的静态文案与列定义；地址与写入逻辑不在这里。"""

    ticket_title: str = ""
    ticket_columns: tuple[ColumnLayout, ...] = ()
    ticket_row_titles: tuple[str, ...] = ()
    total_label: str = ""
    counterparty_title: str = ""
    counterparty_columns: tuple[ColumnLayout, ...] = ()
    detail_columns: tuple[ColumnLayout, ...] = ()


@dataclass(frozen=True)
class SheetFormulas:
    """公司汇总的公式与静态值；占位符由 applier 按锚点填充。"""

    ratio_formula: str
    total_formula_columns: tuple[int, ...]
    total_static_percent: float


@dataclass(frozen=True)
class BlockAnchors:
    """一块静态数据区的锚点：列起点、标题/列标题/首数据行与各段行高。

    ``title_row``/``title_height``/``total_height`` 为 None 表示该块没有块
    标题或合计行。行高只由锚点承载，版式对象不再保存数据行；``SheetApplier``
    直接按锚点写块标题、列标题、数据行与合计行的高度。
    """

    start_column: int
    title_row: int | None
    header_row: int
    first_data_row: int
    title_height: float | None
    header_height: float
    data_height: float
    total_height: float | None


@dataclass(frozen=True)
class NamedGridAnchors:
    """命名网格几何：名称与 1 基矩形；止于最后一条数据行，不含合计行。"""

    name: str
    first_row: int
    last_row: int
    first_column: int
    last_column: int


@dataclass(frozen=True)
class NamedCellAnchors:
    """命名单元格几何：名称与 1 基行列；单格地址不带范围冒号。"""

    name: str
    row: int
    column: int


@dataclass(frozen=True)
class SummaryAnchors:
    """公司汇总的锚点数据：文本行起始列、两个数据块与票种输入区名称。"""

    text_start_column: int
    ticket_block: BlockAnchors
    counterparty_block: BlockAnchors
    ticket_summary: NamedGridAnchors


@dataclass(frozen=True)
class DetailAnchors:
    """发票明细的锚点数据：文本行起始列、明细数据块与信息摘要单元格。"""

    text_start_column: int
    grid: BlockAnchors
    invoice_note: NamedCellAnchors


# 两张表共享的 5 行文本区（第 1 行空白、第 2–4 行标题/期间摘要/数据摘要、
# 第 5 行空白）与公司汇总的 spacer；静态位置与行高归生成器。交付版渲染器
# 只填动态文案与扩展行行高，不再各自定义行号或静态行高。
HEADER_BLANK_TOP_ROW = 1
HEADER_TITLE_ROW = 2
HEADER_PERIOD_ROW = 3
HEADER_DATA_SUMMARY_ROW = 4
HEADER_BLANK_BOTTOM_ROW = 5
TITLE_ROW_HEIGHT = 31
# 正文文本行、块标题与模板数据行共用标准行高；异常值由标题/列标题/合计行承载。
STANDARD_ROW_HEIGHT = 23
SUMMARY_SPACER_ROW = 13
BLOCK_HEADER_HEIGHT = 29
TOTAL_ROW_HEIGHT = 28

SUMMARY_ANCHORS = SummaryAnchors(
    text_start_column=2,
    ticket_block=BlockAnchors(
        start_column=3,
        title_row=6,
        header_row=7,
        first_data_row=8,
        title_height=STANDARD_ROW_HEIGHT,
        header_height=BLOCK_HEADER_HEIGHT,
        data_height=STANDARD_ROW_HEIGHT,
        total_height=TOTAL_ROW_HEIGHT,
    ),
    counterparty_block=BlockAnchors(
        start_column=2,
        title_row=14,
        header_row=15,
        first_data_row=16,
        title_height=STANDARD_ROW_HEIGHT,
        header_height=BLOCK_HEADER_HEIGHT,
        data_height=STANDARD_ROW_HEIGHT,
        total_height=None,
    ),
    ticket_summary=NamedGridAnchors(
        name="Report_TicketSummary",
        first_row=8,
        last_row=11,
        first_column=4,
        last_column=7,
    ),
)
DETAIL_ANCHORS = DetailAnchors(
    text_start_column=2,
    grid=BlockAnchors(
        start_column=2,
        title_row=None,
        header_row=6,
        first_data_row=7,
        title_height=None,
        header_height=BLOCK_HEADER_HEIGHT,
        data_height=STANDARD_ROW_HEIGHT,
        total_height=None,
    ),
    invoice_note=NamedCellAnchors(
        name="Report_InvoiceNote",
        row=HEADER_BLANK_BOTTOM_ROW,
        column=2,
    ),
)
# 两张表共享的表头区文本单元格名称；同一组局部名分别定义在两表。
HEADER_TEXT_ANCHORS: tuple[NamedCellAnchors, ...] = (
    NamedCellAnchors(
        name="Report_HeaderTitle",
        row=HEADER_TITLE_ROW,
        column=SUMMARY_ANCHORS.text_start_column,
    ),
    NamedCellAnchors(
        name="Report_HeaderPeriod",
        row=HEADER_PERIOD_ROW,
        column=SUMMARY_ANCHORS.text_start_column,
    ),
    NamedCellAnchors(
        name="Report_HeaderDataSummary",
        row=HEADER_DATA_SUMMARY_ROW,
        column=SUMMARY_ANCHORS.text_start_column,
    ),
)


def _named_grid_address(named: NamedGridAnchors) -> str:
    """命名网格的绝对地址（如 ``$D$8:$G$11``）；行列全部来自锚点。"""
    return (
        f"${get_column_letter(named.first_column)}${named.first_row}:"
        f"${get_column_letter(named.last_column)}${named.last_row}"
    )


def _named_cell_address(named: NamedCellAnchors) -> str:
    """命名单元格的绝对地址（如 ``$B$5``）；单格不带范围冒号。"""
    return f"${get_column_letter(named.column)}${named.row}"


def _block_range(
    block: BlockAnchors, first_row: int, last_row: int, column_count: int
) -> str:
    """由块锚点与列数派生 A1 范围；不写死列字母。"""
    first_column = get_column_letter(block.start_column)
    last_column = get_column_letter(block.start_column + column_count - 1)
    return f"{first_column}{first_row}:{last_column}{last_row}"


@dataclass(frozen=True)
class FontStyle:
    """字体意图：名称、字号、加粗与颜色（十六进制；None 表示主题默认）。"""

    name: str
    size: float
    bold: bool = False
    color: str | None = None


# openpyxl Side 接受的线粗；静态数据里的 weight 必须是这个集合里的值。
SideWeight = Literal[
    "dashDot",
    "dashDotDot",
    "dashed",
    "dotted",
    "double",
    "hair",
    "medium",
    "mediumDashDot",
    "mediumDashDotDot",
    "mediumDashed",
    "slantDashDot",
    "thick",
    "thin",
]


@dataclass(frozen=True)
class BorderStyle:
    """边框意图：颜色、线型与粗细；``top_weight`` 只用于合计行上边框。

    openpyxl 的 Side 只用 ``weight``；``style`` 保留为静态数据对拍字段。
    """

    color: str
    style: str = "continuous"
    weight: SideWeight = "thin"
    top_weight: SideWeight = "thin"


@dataclass(frozen=True)
class AlignmentStyle:
    """对齐意图：目前只表达文本行是否自动换行。"""

    wrap_text: bool = False


@dataclass(frozen=True)
class SheetStyles:
    """两张表共享的样式意图；模板契约与交付链直接消费这份数据。"""

    title: FontStyle
    text: FontStyle
    number: FontStyle
    header: FontStyle
    block_title: FontStyle
    total_label: FontStyle
    text_alignment: AlignmentStyle
    header_fill: str
    data_border: BorderStyle
    total_border: BorderStyle
    negative_font_color: str


@dataclass(frozen=True)
class ColumnLayout:
    """静态列定义：列角色、列标题文案、字体与数字格式（Excel 格式串）。

    ``role`` 是列的语义角色：多数列对应 ``ReportPlan`` 行帧的列名；票种占比
    是公式列，不是行帧列。生成器写模板时忽略它，交付版渲染器按角色取列。
    角色与物理列序同在这里，列序只有一份。
    """

    role: str
    label: str
    font: FontStyle
    number_format: str | None = None


@dataclass(frozen=True)
class TableLayout:
    """静态超级表定义：表名、表样式、汇总行与自动筛选开关。"""

    name: str
    style: str
    show_totals: bool = False
    show_autofilter: bool = True


SUMMARY_LAYOUT = SheetLayout(
    # 存储列宽（显示宽度约 10.36/8.36/34.36…）：原显示宽 + 1，整数。
    widths={
        1: 11,
        2: 9,
        3: 35,
        4: 11,
        5: 17,
        6: 15,
        7: 19,
        8: 13,
        9: 11,
    },
    # 块标题/列标题/数据行/合计行高由 SUMMARY_ANCHORS 承载；这里只留文本行。
    heights={
        HEADER_BLANK_TOP_ROW: DEFAULT_ROW_HEIGHT,
        HEADER_TITLE_ROW: TITLE_ROW_HEIGHT,
        HEADER_PERIOD_ROW: STANDARD_ROW_HEIGHT,
        HEADER_DATA_SUMMARY_ROW: STANDARD_ROW_HEIGHT,
        HEADER_BLANK_BOTTOM_ROW: STANDARD_ROW_HEIGHT,
        SUMMARY_SPACER_ROW: STANDARD_ROW_HEIGHT,
    },
    freeze=f"A{SUMMARY_ANCHORS.counterparty_block.first_data_row}",
    title_row=HEADER_TITLE_ROW,
    text_rows=(
        HEADER_BLANK_TOP_ROW,
        HEADER_PERIOD_ROW,
        HEADER_DATA_SUMMARY_ROW,
        HEADER_BLANK_BOTTOM_ROW,
        SUMMARY_SPACER_ROW,
    ),
)
DETAIL_LAYOUT = SheetLayout(
    # 存储列宽（显示宽度约 10.36/5.36/14.36…）：原显示宽 + 1，整数。
    widths={
        1: 11,
        2: 6,
        3: 15,
        4: 27,
        5: 41,
        6: 17,
        7: 17,
        8: 19,
        9: 26,
        10: 14,
        11: 14,
        12: 27,
        13: 11,
    },
    # 列标题/数据行高由 DETAIL_ANCHORS 承载；这里只留共享表头区的文本行。
    heights={
        HEADER_BLANK_TOP_ROW: DEFAULT_ROW_HEIGHT,
        HEADER_TITLE_ROW: TITLE_ROW_HEIGHT,
        HEADER_PERIOD_ROW: STANDARD_ROW_HEIGHT,
        HEADER_DATA_SUMMARY_ROW: STANDARD_ROW_HEIGHT,
        HEADER_BLANK_BOTTOM_ROW: STANDARD_ROW_HEIGHT,
    },
    freeze=f"A{DETAIL_ANCHORS.grid.first_data_row}",
    title_row=HEADER_TITLE_ROW,
    text_rows=(
        HEADER_BLANK_TOP_ROW,
        HEADER_PERIOD_ROW,
        HEADER_DATA_SUMMARY_ROW,
        HEADER_BLANK_BOTTOM_ROW,
    ),
)

SHEET_STYLES = SheetStyles(
    title=FontStyle("Microsoft YaHei", 16, bold=True, color=COLOR_DARK),
    text=FontStyle("Microsoft YaHei", 11),
    number=FontStyle("Calibri", 11),
    header=FontStyle("Microsoft YaHei", 11, bold=True, color=COLOR_DARK),
    block_title=FontStyle(
        "Microsoft YaHei", 11, bold=True, color=COLOR_DARK
    ),
    total_label=FontStyle("Microsoft YaHei", 11, bold=True),
    text_alignment=AlignmentStyle(),
    header_fill=HEADER_FILL,
    data_border=BorderStyle(BORDER_COLOR),
    total_border=BorderStyle(BORDER_COLOR, top_weight="medium"),
    negative_font_color=COLOR_NEGATIVE,
)

SUMMARY_CONTENT = SheetContent(
    ticket_title="按发票类别汇总",
    ticket_columns=(
        ColumnLayout("category", "发票类别", SHEET_STYLES.text, TEXT),
        ColumnLayout("count", "发票份数", SHEET_STYLES.number),
        ColumnLayout("amount", "金额（不含税）", SHEET_STYLES.number, MONEY),
        ColumnLayout("tax", "税额", SHEET_STYLES.number, MONEY),
        ColumnLayout("gross", "价税合计", SHEET_STYLES.number, MONEY),
        ColumnLayout("ratio", "占比", SHEET_STYLES.number, PERCENT),
    ),
    ticket_row_titles=(
        "  增值税专用发票",
        "  增值税普通发票",
        "  通行费、铁路及航空客票",
        "  其他",
    ),
    total_label="合计",
    counterparty_title="按公司汇总（价税合计降序）",
    counterparty_columns=(
        ColumnLayout("sequence", "序号", SHEET_STYLES.number),
        ColumnLayout("name", "对方名称", SHEET_STYLES.text, TEXT),
        ColumnLayout("count", "发票份数", SHEET_STYLES.number),
        ColumnLayout("amount", "金额（不含税）", SHEET_STYLES.number, MONEY),
        ColumnLayout("tax", "税额", SHEET_STYLES.number, MONEY),
        ColumnLayout("gross", "价税合计", SHEET_STYLES.number, MONEY),
        ColumnLayout("ratio", "占比", SHEET_STYLES.number, PERCENT),
    ),
)
DETAIL_CONTENT = SheetContent(
    detail_columns=(
        ColumnLayout("sequence", "序号", SHEET_STYLES.number),
        ColumnLayout("invoice_date", "开票日期", SHEET_STYLES.number, DATE),
        ColumnLayout("invoice_number", "发票号码", SHEET_STYLES.text, TEXT),
        ColumnLayout("counterparty", "对方名称", SHEET_STYLES.text, TEXT),
        ColumnLayout("amount", "金额", SHEET_STYLES.number, MONEY),
        ColumnLayout("tax", "税额", SHEET_STYLES.number, MONEY),
        ColumnLayout("gross", "价税合计", SHEET_STYLES.number, MONEY),
        ColumnLayout("ticket_type", "发票票种", SHEET_STYLES.text, TEXT),
        ColumnLayout("status", "发票状态", SHEET_STYLES.text, TEXT),
        ColumnLayout("is_positive", "是否正数发票", SHEET_STYLES.text, TEXT),
        ColumnLayout("counterparty_id", "对方识别号", SHEET_STYLES.text, TEXT),
    ),
)
SUMMARY_FORMULAS = SheetFormulas(
    ratio_formula=(
        '=IF(NOT(ISNUMBER({gross}{row})),"—",'
        'IF(${gross}${total_row}<=0,"—",{gross}{row}/${gross}${total_row}))'
    ),
    total_formula_columns=(4, 5, 6, 7),
    total_static_percent=1.0,
)

COMPANY_SUMMARY_TABLE = "CompanySummary"
DETAIL_TABLE = "InvoiceDetails"
TABLE_STYLE = "TableStyleLight1"
TICKET_NEGATIVE_COLUMNS = (5, 7)
DETAIL_NEGATIVE_COLUMNS = (6, 8)
COUNTERPARTY_TABLE_LAYOUT = TableLayout(
    name=COMPANY_SUMMARY_TABLE,
    style=TABLE_STYLE,
    show_totals=False,
    show_autofilter=False,
)
DETAIL_TABLE_LAYOUT = TableLayout(
    name=DETAIL_TABLE,
    style=TABLE_STYLE,
    show_totals=False,
    show_autofilter=True,
)

# 表列 dxf 的 numFmtId 只需是合法整型；Excel 以 formatCode 为准。
# 生产模板由 Excel 写入的编号不同，语义比较器只比较 formatCode。
DXF_NUMFMT_IDS = {
    TEXT: 49,
    MONEY: 4,
    PERCENT: 10,
    DATE: 164,
}


def _rgb(color: str) -> str:
    """把 ``#RRGGBB`` 意图换成 openpyxl 的 ``FFRRGGBB``。"""
    return "FF" + color.lstrip("#").upper()


def _font(style: FontStyle) -> Font:
    """把字体意图映射成 openpyxl Font。

    正文使用主题色 1（Excel Normal 样式的自动文字色），与已提交模板一致；
    显式写 None 会让 openpyxl 把字体存成另一种颜色记录，无法逐项对齐。
    """
    color = Color(theme=1) if style.color is None else _rgb(style.color)
    return Font(name=style.name, size=style.size, bold=style.bold, color=color)


def _dxf_font(style: FontStyle) -> Font:
    """表列/列标题行 dxf 的字体：Excel 在 dxf 里显式写 baseline 对齐。"""
    font = _font(style)
    font.vertAlign = "baseline"
    return font


def _header_fill(styles: SheetStyles) -> PatternFill:
    """列标题行填充；纯色填充的背景色不可见，Excel 存成 indexed 64（自动）。"""
    return PatternFill(
        fill_type="solid",
        fgColor=_rgb(styles.header_fill),
        bgColor=Color(indexed=64),
    )


def _side(weight: SideWeight, color: str) -> Side:
    return Side(style=weight, color=_rgb(color))


def _data_border(styles: SheetStyles) -> Border:
    side = _side(styles.data_border.weight, styles.data_border.color)
    return Border(left=side, right=side, top=side, bottom=side)


def _table_column_border(styles: SheetStyles) -> Border:
    """表列 dxf 的边框：左右与竖线用 A6A6A6，横线与上下边用自动色。"""
    side = _side(styles.data_border.weight, styles.data_border.color)
    auto = Side(style=styles.data_border.weight, color=Color(indexed=64))
    return Border(
        left=side,
        right=side,
        top=auto,
        bottom=auto,
        vertical=side,
        horizontal=auto,
    )


def _total_border(styles: SheetStyles) -> Border:
    side = _side(styles.data_border.weight, styles.data_border.color)
    top = _side(styles.total_border.top_weight, styles.total_border.color)
    return Border(left=side, right=side, top=top, bottom=side)


class SheetApplier:
    """把一张表的 layout/content/formulas/styles/anchors 写入 worksheet。

    数据对象只承载静态值；列号转字母、列宽/行高/冻结写入与单元格/公式
    写入等 openpyxl 专有操作都集中在本类。块锚点、文本行起始列、数据行高
    与命名网格几何全部来自锚点数据对象，本类不写死这些锚点地址；列格式
    分组仍由生成器的静态常量表达。
    """

    def __init__(self, sheet: Worksheet, styles: SheetStyles) -> None:
        self.sheet = sheet
        self.styles = styles

    def apply_company_summary(
        self,
        layout: SheetLayout,
        content: SheetContent,
        formulas: SheetFormulas,
        anchors: SummaryAnchors,
    ) -> None:
        """写「公司汇总」：共享表头区、票种块与对方块。"""
        self._apply_layout(layout)
        sheet = self.sheet
        styles = self.styles
        thin_border = _data_border(styles)
        total_border = _total_border(styles)
        thin_side = _side(styles.data_border.weight, styles.data_border.color)
        ticket = anchors.ticket_block
        counterparty = anchors.counterparty_block
        ticket_columns = content.ticket_columns
        counterparty_columns = content.counterparty_columns
        ticket_last_column = ticket.start_column + len(ticket_columns) - 1

        # 共享表头区与空白行：显式给字体；动态文本与行高由模板承载。
        self._write_text_rows_fonts(layout, anchors.text_start_column)

        # 票种块
        total_row = ticket.first_data_row + len(content.ticket_row_titles)
        self._apply_block_heights(
            ticket, len(content.ticket_row_titles), total_row
        )
        self._write_block_title(ticket, content.ticket_title)
        self._write_header_row(
            ticket.header_row, ticket.start_column, ticket_columns
        )
        # 价税合计是票种块倒数第二列，位于占比列之前。
        gross_letter = get_column_letter(ticket_last_column - 1)
        for offset, label in enumerate(content.ticket_row_titles):
            row = ticket.first_data_row + offset
            for index, column in enumerate(ticket_columns):
                cell = sheet.cell(
                    row=row, column=ticket.start_column + index
                )
                if index == 0:
                    sheet.cell(
                        row=row,
                        column=ticket.start_column + index,
                        value=label,
                    )
                elif index == len(ticket_columns) - 1:
                    sheet.cell(
                        row=row,
                        column=ticket.start_column + index,
                        value=formulas.ratio_formula.format(
                            gross=gross_letter, row=row, total_row=total_row
                        ),
                    )
                if column.number_format is not None:
                    cell.number_format = column.number_format
                cell.font = _font(column.font)
                cell.border = thin_border
        for formula_column in formulas.total_formula_columns:
            letter = get_column_letter(formula_column)
            sheet.cell(
                row=total_row,
                column=formula_column,
                value=f"=SUM({letter}{ticket.first_data_row}:"
                f"{letter}{total_row - 1})",
            )
        for index, column in enumerate(ticket_columns):
            cell = sheet.cell(
                row=total_row, column=ticket.start_column + index
            )
            if index == 0:
                sheet.cell(
                    row=total_row,
                    column=ticket.start_column + index,
                    value=content.total_label,
                )
            elif index == len(ticket_columns) - 1:
                sheet.cell(
                    row=total_row,
                    column=ticket.start_column + index,
                    value=formulas.total_static_percent,
                )
            cell.number_format = column.number_format or "General"
            cell.font = _font(
                styles.total_label if index == 0 else column.font
            )
            cell.border = total_border
            # 相邻单元格共用边框：合计行的 medium 上边框取代数据行底边，
            # 已提交模板在数据行上没有底边，这里同步。
            above = sheet.cell(
                row=total_row - 1, column=ticket.start_column + index
            )
            above.border = Border(
                left=thin_side, right=thin_side, top=thin_side
            )

        # 对方块
        self._apply_block_heights(counterparty, 1, None)
        self._write_block_title(counterparty, content.counterparty_title)
        self._write_header_row(
            counterparty.header_row,
            counterparty.start_column,
            counterparty_columns,
        )
        data_row = counterparty.first_data_row
        for index, column in enumerate(counterparty_columns):
            cell = sheet.cell(
                row=data_row, column=counterparty.start_column + index
            )
            if column.number_format is not None:
                cell.number_format = column.number_format
            cell.font = _font(column.font)
            cell.border = thin_border
        self._add_styled_table(
            COUNTERPARTY_TABLE_LAYOUT,
            _block_range(
                counterparty,
                counterparty.header_row,
                counterparty.first_data_row,
                len(counterparty_columns),
            ),
            counterparty_columns,
        )

        # 票种块工作表级名称
        named = anchors.ticket_summary
        sheet.defined_names[named.name] = DefinedName(
            named.name,
            attr_text=f"'{SUMMARY_SHEET}'!{_named_grid_address(named)}",
        )
        self._define_header_text_names()

        self._apply_negative_format(*TICKET_NEGATIVE_COLUMNS)

    def apply_invoice_detail(
        self,
        layout: SheetLayout,
        content: SheetContent,
        anchors: DetailAnchors,
    ) -> None:
        """写「发票明细」：共享表头区、列标题行、超级表、信息摘要名称与版式。"""
        self._apply_layout(layout)
        sheet = self.sheet
        styles = self.styles
        thin_border = _data_border(styles)
        grid = anchors.grid
        columns = content.detail_columns

        # 共享表头区与空白行：显式给字体；动态文本与行高由模板承载。
        self._write_text_rows_fonts(layout, anchors.text_start_column)

        self._apply_block_heights(grid, 1, None)
        self._write_header_row(grid.header_row, grid.start_column, columns)
        data_row = grid.first_data_row
        for index, column in enumerate(columns):
            cell = sheet.cell(row=data_row, column=grid.start_column + index)
            if column.number_format is not None:
                cell.number_format = column.number_format
            cell.font = _font(column.font)
            cell.border = thin_border
        self._add_styled_table(
            DETAIL_TABLE_LAYOUT,
            _block_range(
                grid, grid.header_row, grid.first_data_row, len(columns)
            ),
            columns,
        )

        # 信息摘要工作表级名称（单格）；运行时将按名称写 B5，不做地址回退。
        named_note = anchors.invoice_note
        sheet.defined_names[named_note.name] = DefinedName(
            named_note.name,
            attr_text=f"'{DETAIL_SHEET}'!{_named_cell_address(named_note)}",
        )
        self._define_header_text_names()

        self._apply_negative_format(*DETAIL_NEGATIVE_COLUMNS)

    def _define_header_text_names(self) -> None:
        """在两张表分别定义共享表头区文本名称；地址来自生成器锚点。"""
        for named in HEADER_TEXT_ANCHORS:
            self.sheet.defined_names[named.name] = DefinedName(
                named.name,
                attr_text=(
                    f"'{self.sheet.title}'!{_named_cell_address(named)}"
                ),
            )

    def _apply_layout(self, layout: SheetLayout) -> None:
        self._prepare()
        for column, width in layout.widths.items():
            self.sheet.column_dimensions[get_column_letter(column)].width = width
        for row, height in layout.heights.items():
            self.sheet.row_dimensions[row].height = height
        self.sheet.freeze_panes = layout.freeze

    def _prepare(self) -> None:
        sheet = self.sheet
        sheet.sheet_format.defaultRowHeight = DEFAULT_ROW_HEIGHT
        sheet.sheet_view.showGridLines = False

    def _write_text_rows_fonts(
        self, layout: SheetLayout, text_start_column: int
    ) -> None:
        """标题行 16pt，其余文本/空白行正文；空白行也显式给字体与对齐。"""
        styles = self.styles
        title_cell = self.sheet.cell(
            row=layout.title_row, column=text_start_column
        )
        title_cell.font = _font(styles.title)
        self._apply_text_alignment(title_cell)
        for row in layout.text_rows:
            cell = self.sheet.cell(row=row, column=text_start_column)
            cell.font = _font(styles.text)
            self._apply_text_alignment(cell)

    def _write_block_title(self, block: BlockAnchors, title: str) -> None:
        """块标题写在锚点给出的标题单元格；无标题的块不调用。"""
        if block.title_row is None:
            raise ValueError("block has no title row")
        cell = self.sheet.cell(
            row=block.title_row, column=block.start_column, value=title
        )
        cell.font = _font(self.styles.block_title)

    def _apply_block_heights(
        self,
        block: BlockAnchors,
        data_row_count: int,
        total_row: int | None,
    ) -> None:
        """块标题/列标题/数据行/合计行高只由锚点承载。"""
        if block.title_row is not None and block.title_height is not None:
            self.sheet.row_dimensions[block.title_row].height = (
                block.title_height
            )
        self.sheet.row_dimensions[block.header_row].height = block.header_height
        for row in range(
            block.first_data_row, block.first_data_row + data_row_count
        ):
            self.sheet.row_dimensions[row].height = block.data_height
        if total_row is not None and block.total_height is not None:
            self.sheet.row_dimensions[total_row].height = block.total_height

    def _apply_text_alignment(self, cell) -> None:
        if self.styles.text_alignment.wrap_text:
            cell.alignment = Alignment(wrap_text=True)

    def _add_styled_table(
        self,
        table_layout: TableLayout,
        ref: str,
        columns: tuple[ColumnLayout, ...],
    ) -> None:
        """按静态表定义建表，并给每列挂数据 dxf。

        Excel 扩展表行时只继承表列 dxf；没有 ``dataDxfId`` 的新行会丢边框、
        数字格式与文本 ``@``，长发票号码因此变成数字。
        """
        table = Table(displayName=table_layout.name, ref=ref)
        if table_layout.show_autofilter:
            table.autoFilter = AutoFilter(ref=ref)
        table.tableStyleInfo = TableStyleInfo(
            name=table_layout.style,
            showRowStripes=True,
            showColumnStripes=False,
            showFirstColumn=False,
            showLastColumn=False,
        )
        table.tableColumns = tuple(
            TableColumn(
                id=index,
                name=column.label,
                dataDxfId=self._add_dxf(self._column_dxf(column)),
            )
            for index, column in enumerate(columns, start=1)
        )
        self.sheet.add_table(table)

    def _column_dxf(self, column: ColumnLayout) -> DifferentialStyle:
        """一列的数据 dxf：字体、数字格式与表体边框。"""
        number_format = column.number_format
        return DifferentialStyle(
            font=_dxf_font(column.font),
            numFmt=(
                NumberFormat(
                    numFmtId=DXF_NUMFMT_IDS[number_format],
                    formatCode=number_format,
                )
                if number_format is not None
                else None
            ),
            border=_table_column_border(self.styles),
        )

    def _add_dxf(self, dxf: DifferentialStyle) -> int:
        """把 dxf 放进工作簿并返回索引；相同语义的 dxf 会复用。

        openpyxl 没有公开的 dxf 容器 API；``_differential_styles`` 是唯一入口。
        """
        workbook = self.sheet.parent
        if workbook is None:
            raise RuntimeError("worksheet has no parent workbook")
        differential_styles = getattr(workbook, "_differential_styles")
        return differential_styles.add(dxf)

    def _write_header_row(
        self,
        row: int,
        first_column: int,
        columns: tuple[ColumnLayout, ...],
    ) -> None:
        for offset, column in enumerate(columns):
            cell = self.sheet.cell(
                row=row, column=first_column + offset, value=column.label
            )
            cell.font = _font(self.styles.header)
            cell.fill = _header_fill(self.styles)

    def _apply_negative_format(
        self, first_column: int, last_column: int
    ) -> None:
        first = get_column_letter(first_column)
        last = get_column_letter(last_column)
        self.sheet.conditional_formatting.add(
            f"{first}1:{last}1048576",
            CellIsRule(
                operator="lessThan",
                formula=["0"],
                font=Font(color=_rgb(self.styles.negative_font_color)),
            ),
        )


def generate_template(output_path: str | Path) -> Path:
    """从静态版式数据生成模板；先写临时文件，成功后原子替换。

    Args:
        output_path: 模板输出路径；同目录临时文件写成功后才替换目标。

    Returns:
        实际写出的路径。

    Raises:
        OSError: 写入失败，包括输出或临时文件被占用（``PermissionError``）
            与磁盘已满等。
    """
    output = Path(output_path)
    temporary = output.with_name(f"{output.stem}.tmp{output.suffix}")
    workbook = Workbook()
    summary = workbook.worksheets[0]
    summary.title = SUMMARY_SHEET
    detail = workbook.create_sheet(DETAIL_SHEET)
    SheetApplier(summary, SHEET_STYLES).apply_company_summary(
        SUMMARY_LAYOUT, SUMMARY_CONTENT, SUMMARY_FORMULAS, SUMMARY_ANCHORS
    )
    SheetApplier(detail, SHEET_STYLES).apply_invoice_detail(
        DETAIL_LAYOUT, DETAIL_CONTENT, DETAIL_ANCHORS
    )
    workbook.properties.creator = "sheetflow"
    workbook.properties.lastModifiedBy = "sheetflow"
    try:
        workbook.save(temporary)
        temporary.replace(output)
    except BaseException:
        try:
            temporary.unlink(missing_ok=True)
        except OSError as cleanup_error:
            # 清理失败不能覆盖原始异常；旧模板仍未动。
            _LOGGER.warning(
                "无法清理半成品模板 %s: %s", temporary, cleanup_error
            )
        raise
    return output
