"""发票导出 → 公司汇总 / 发票明细的报表计划。
"""

from __future__ import annotations

import logging
import math
import re
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any, Final, Iterable, Literal, cast

import pandas as pd

from .user_errors import (
    ERR_FILE_NOT_FOUND,
    ERR_INVOICE_COLUMNS,
    ERR_INVOICE_DIRECTION,
    ERR_INVOICE_EMPTY,
    ERR_INVOICE_RECON,
    ERR_SOURCE_SHEET,
    ascii_safe,
    format_user_error,
)

SOURCE_SHEET = "发票基础信息"
TOTAL_ROW = "合计行"
Direction = Literal["取得", "开具"]
DIRECTION_OBTAINED: Final[Direction] = "取得"
DIRECTION_ISSUED: Final[Direction] = "开具"
CounterpartySide = Literal["销方", "购方"]
SIDE_SELLER: Final[CounterpartySide] = "销方"
SIDE_BUYER: Final[CounterpartySide] = "购方"

REQUIRED_COLUMNS = (
    "序号",
    "发票代码",
    "发票号码",
    "数电发票号码",
    "销方识别号",
    "销方名称",
    "购方识别号",
    "购买方名称",
    "开票日期",
    "金额",
    "税额",
    "价税合计",
    "发票票种",
    "发票状态",
    "是否正数发票",
)

# 方向判定后，把销方/购方四列投影成角色列；下游只读角色列。
COMPANY_NAME_COLUMN = "本公司名称"
COMPANY_ID_COLUMN = "本公司识别号"
COUNTERPARTY_NAME_COLUMN = "对方名称"
COUNTERPARTY_ID_COLUMN = "对方识别号"
_ROLE_COLUMNS = (
    COMPANY_NAME_COLUMN,
    COMPANY_ID_COLUMN,
    COUNTERPARTY_NAME_COLUMN,
    COUNTERPARTY_ID_COLUMN,
)


@dataclass(frozen=True)
class _DirectionProjection:
    """一个方向的源列改名与对方侧别；两者来自同一张表。"""

    columns: dict[str, str]
    counterparty_side: CounterpartySide


_DIRECTION_PROJECTIONS: dict[Direction, _DirectionProjection] = {
    DIRECTION_OBTAINED: _DirectionProjection(
        columns={
            "购买方名称": COMPANY_NAME_COLUMN,
            "购方识别号": COMPANY_ID_COLUMN,
            "销方名称": COUNTERPARTY_NAME_COLUMN,
            "销方识别号": COUNTERPARTY_ID_COLUMN,
        },
        counterparty_side=SIDE_SELLER,
    ),
    DIRECTION_ISSUED: _DirectionProjection(
        columns={
            "销方名称": COMPANY_NAME_COLUMN,
            "销方识别号": COMPANY_ID_COLUMN,
            "购买方名称": COUNTERPARTY_NAME_COLUMN,
            "购方识别号": COUNTERPARTY_ID_COLUMN,
        },
        counterparty_side=SIDE_BUYER,
    ),
}
_SOURCE_PARTY_COLUMNS = tuple(
    _DIRECTION_PROJECTIONS[DIRECTION_OBTAINED].columns
)
_INVARIANT_COLUMNS = tuple(
    column for column in REQUIRED_COLUMNS if column not in _SOURCE_PARTY_COLUMNS
)
_PROJECTED_COLUMNS = _INVARIANT_COLUMNS + _ROLE_COLUMNS

COUNTERPARTY_TOP_N = 12
_DIGITAL_NUMBER = re.compile(r"\d{20}")
_UNSAFE_FILENAME = re.compile(r'[\\/:*?"<>|\x00-\x1f]')

TICKET_DEDICATED = "增值税专用发票（含数电）"
TICKET_GENERAL = "增值税普通发票（含数电、电子）"
TICKET_TRAVEL = "通行费、铁路及航空客票"
TICKET_OTHER = "其他（机动车、二手车）"

TICKET_CATEGORIES = (TICKET_DEDICATED, TICKET_GENERAL, TICKET_TRAVEL, TICKET_OTHER)

# 按 19 种票种原文精确映射，不做子串匹配；未列明的一律落「其他」。
TICKET_CATEGORY_BY_TYPE = {
    "数电发票（增值税专用发票）": TICKET_DEDICATED,
    "数电纸质发票（增值税专用发票）": TICKET_DEDICATED,
    "增值税电子专用发票": TICKET_DEDICATED,
    "增值税专用发票": TICKET_DEDICATED,
    "数电发票（普通发票）": TICKET_GENERAL,
    "数电纸质发票（普通发票）": TICKET_GENERAL,
    "增值税电子普通发票": TICKET_GENERAL,
    "增值税普通发票": TICKET_GENERAL,
    "增值税普通发票（卷式）": TICKET_GENERAL,
    "数电发票（通行费发票）": TICKET_TRAVEL,
    "道路通行费电子普通发票": TICKET_TRAVEL,
    "数电发票（铁路电子客票）": TICKET_TRAVEL,
    "数电发票（航空运输电子客票行程单）": TICKET_TRAVEL,
    "机动车销售统一发票": TICKET_OTHER,
    "二手车销售统一发票": TICKET_OTHER,
    "数电发票（机动车销售统一发票）": TICKET_OTHER,
    "数电发票（二手车销售统一发票）": TICKET_OTHER,
    "数电纸质发票（机动车销售统一发票）": TICKET_OTHER,
    "数电纸质发票（二手车销售统一发票）": TICKET_OTHER,
}
_LOGGER = logging.getLogger(__name__)


_DETAIL_FRAME_COLUMNS: tuple[str, ...] = (
    "sequence",
    "invoice_date",
    "invoice_number",
    "counterparty",
    "amount",
    "tax",
    "gross",
    "ticket_type",
    "status",
    "is_positive",
    "counterparty_id",
)
_COUNTERPARTY_FRAME_COLUMNS: tuple[str, ...] = (
    "sequence",
    "name",
    "count",
    "amount",
    "tax",
    "gross",
    "ratio",
)
_TICKET_FRAME_COLUMNS: tuple[str, ...] = ("count", "amount", "tax", "gross")


def _frame(records: list[dict[str, Any]], columns: tuple[str, ...]) -> pd.DataFrame:
    """把记录列表按固定角色列构造行帧；列序与 dtype 只在这里集中。"""
    return pd.DataFrame(records, columns=pd.Index(list(columns)), dtype=object)


@dataclass(frozen=True)
class ReportIdentity:
    """一次导出中用于 B2 标题与输出文件名的本公司身份。

    名称与识别号来自方向判定后的角色列；方向来自同一次判定。``company_label``
    供标题与文件名共用，公司名缺失（含仅空白）时回退到识别号；``output_filename``
    由同一 label 与方向派生，不再由报表计划存储。``direction`` 也用于派生
    ``ReportPlan.counterparty_side``，但对方侧别不存储在这里。
    """

    company_name: str
    company_id: str
    direction: Direction

    @property
    def company_label(self) -> str:
        """标题与文件名共用的公司标签；公司名缺失（含仅空白）时用识别号。"""
        return self.company_name.strip() or self.company_id.strip()

    @property
    def output_filename(self) -> str:
        """固定输出文件名 ``{公司}_{取得|开具}_发票汇总.xlsx``，非法字符替换后返回。"""
        return _output_filename(self.company_label, self.direction)


@dataclass(frozen=True)
class ReportPeriod:
    """一次报表覆盖的实际发票日期区间；两端总是同时存在。

    ``start`` 与 ``end`` 取自全部可解析开票日期的最小值与最大值；起止同日
    仍是完整区间，不压缩为单日。整份报表没有可解析日期时由
    ``ReportPlan.period`` 用 ``None`` 表示，不存在只有一端的半开状态。
    """

    start: date
    end: date


@dataclass(frozen=True)
class ReportTotals:
    """整份报表三列金额的写表就绪合计。

    三个字段来自同一次数值化后的 pandas 求和；计划层与渲染器只从这里取
    报表合计，不再各自持有平行字段。票种块四行的金额之和与这里恒等。
    """

    amount: float
    tax: float
    gross: float


@dataclass(frozen=True)
class HeaderAnomaly:
    """本公司名称与众数不一致的发票份数与价税合计；只披露，不扣减。

    两个字段来自同一次异常掩码，始终成对出现；零值
    ``HeaderAnomaly(0, 0.0)`` 表示本期无抬头异常，是一个明确事实而非信息
    缺失。金额为异常行「价税合计」的代数和，红字按负数计入。
    """

    count: int
    gross: float


@dataclass(frozen=True)
class ReportPlan:
    """一张报表的全部已计算内容；不依赖 Excel。

    三个行帧只带角色列名，不带静态列标题、物理列序或交付版缺值占位；
    ``counterparty_side`` 由 ``identity.direction`` 派生，不单独存储。``period``
    没有可解析日期时为 ``None``；有值时两端同时存在，展示文本不在这里存储。
    ``totals`` 是三列金额的唯一来源；``header_anomaly`` 是抬头异常披露的唯一
    来源；发票份数与红字识别由 ``detail_frame`` 的行数与其 ``is_positive`` 承担，
    不另存派生计数。DataFrame 字段让计划不再可哈希，当前无消费者依赖哈希或
    相等比较。
    """

    identity: ReportIdentity
    period: ReportPeriod | None
    totals: ReportTotals
    header_anomaly: HeaderAnomaly
    detail_frame: pd.DataFrame
    counterparty_frame: pd.DataFrame
    ticket_frame: pd.DataFrame

    @property
    def counterparty_side(self) -> CounterpartySide:
        """对方侧别：由方向查静态投影表，不单独存储。"""
        return _DIRECTION_PROJECTIONS[self.identity.direction].counterparty_side


def _project_source_rows(
    data: pd.DataFrame, direction: Direction
) -> pd.DataFrame:
    """把销方/购方四列投影成本公司/对方角色列，只保留下游使用的 15 列。

    方向判定必须在此步骤之前完成；合计行由调用方剔除。只保留不变量列与四个
    角色列，源表里的其余列（发票来源、风险等级、开票人、备注）不进入下游。
    对方侧别不在这里返回；需要时由方向查 ``_DIRECTION_PROJECTIONS``。
    """
    projection = _DIRECTION_PROJECTIONS[direction]
    projected = data.rename(columns=projection.columns)
    return projected.loc[:, list(_PROJECTED_COLUMNS)]


def _text(value: Any) -> str:
    """转为去空白文本；None 与 NaN 返回空字符串。"""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return str(value).strip()


_MONEY_COLUMNS = ("金额", "税额", "价税合计")


def _numeric_report(data: pd.DataFrame, source_name: str) -> pd.DataFrame:
    """返回三列金额已数值化、其余列保持原文的完整报表数据。

    三列金额只在这里转换一次，报表合计、票种块、对方块、抬头异常与明细
    全部读这一份结果。空白单元格留作 NaN，由 pandas 求和跳过；无法转换
    的列按 ``ERR_INVOICE_RECON`` 中止，只报列名与源文件，不报单元格值。
    """
    numeric: dict[str, pd.Series] = {}
    for column in _MONEY_COLUMNS:
        try:
            numeric[column] = cast(
                pd.Series, pd.to_numeric(data[column], errors="raise")
            )
        except (TypeError, ValueError):
            raise ValueError(
                format_user_error(
                    ERR_INVOICE_RECON,
                    f"Invalid money in {ascii_safe(column)}; "
                    f"source={ascii_safe(source_name)}",
                    f"列「{column}」的金额无法转换为数值；"
                    f"源文件：{source_name or '未提供'}。",
                )
            ) from None
    return pd.concat(
        [
            data.drop(columns=list(_MONEY_COLUMNS)),
            pd.DataFrame(numeric, index=data.index),
        ],
        axis=1,
    )


def _total_row_error(column: str, source_name: str) -> ValueError:
    """构造合计行金额非法的错误：只报列名与源文件。"""
    return ValueError(
        format_user_error(
            ERR_INVOICE_RECON,
            f"Invalid total row money in {ascii_safe(column)}; "
            f"source={ascii_safe(source_name)}",
            f"合计行的「{column}」不是有效金额；"
            f"源文件：{source_name or '未提供'}。",
        )
    )


def _total_row_number(
    total_row: pd.Series, column: str, source_name: str
) -> float:
    """合计行某列转 float；非数值、空值或非有限值一律中止。"""
    try:
        number = float(total_row[column])
    except (TypeError, ValueError):
        raise _total_row_error(column, source_name) from None
    if not math.isfinite(number):
        raise _total_row_error(column, source_name)
    return number


def _within_one_cent(actual: float, expected: float) -> bool:
    """两侧金额舍入到整分后相差不超过 1 分。

    直接比较 float 差值会被二进制表示干扰：``100.01 - 100.0`` 略大于
    ``0.01``，恰好一分的差异会被误判为超限。金额按分计量，先各自舍入到
    整分再比较，容差语义稳定；非有限值视为超限。
    """
    if not (math.isfinite(actual) and math.isfinite(expected)):
        return False
    return abs(round(actual * 100) - round(expected * 100)) <= 1


def _reconcile_totals(
    totals: ReportTotals, total_row: pd.Series, source_name: str
) -> None:
    """用 pandas 合计与合计行的金额、税额勾稽。

    只读合计行的 ``金额`` 与 ``税额``；``价税合计`` 在源表契约中为空，
    不参与。差异严格大于 0.01 才中止。
    """
    for column, actual in (("金额", totals.amount), ("税额", totals.tax)):
        expected = _total_row_number(total_row, column, source_name)
        if _within_one_cent(actual, expected):
            continue
        raise ValueError(
            format_user_error(
                ERR_INVOICE_RECON,
                f"Total row mismatch in {ascii_safe(column)}: "
                f"actual={actual:.2f}, expected={expected:.2f}; "
                f"source={ascii_safe(source_name)}",
                f"合计行对不上：{column} 实算 {actual:.2f}、"
                f"合计行 {expected:.2f}；源文件：{source_name or '未提供'}。",
            )
        )


def _header_anomalies(
    data: pd.DataFrame,
    company_name: str,
) -> HeaderAnomaly:
    """本方名称与本方名称众数不一致的发票份数与价税合计。

    比对前去首尾空白，其余精确匹配；名称为空的行同样计为异常（除非众数
    本身为空）。只做披露，不影响任何汇总口径；金额为异常行「价税合计」
    的数值求和，空白由求和跳过。零异常返回 ``HeaderAnomaly(0, 0.0)``。
    """
    anomalous = data[COMPANY_NAME_COLUMN].map(_text) != company_name
    return HeaderAnomaly(
        count=int(anomalous.sum()),
        gross=float(data.loc[anomalous, "价税合计"].sum()),
    )


def _unique_texts(values: Iterable[Any]) -> frozenset[str]:
    """非空去重文本，用于方向判定的唯一方规则。"""
    texts = {_text(value) for value in values}
    texts.discard("")
    return frozenset(texts)


def _mode(values: Iterable[Any]) -> str:
    """非空文本的众数；并列时取名称升序（Unicode 码位）。"""
    counts: dict[str, int] = {}
    for value in values:
        text = _text(value)
        if not text:
            continue
        counts[text] = counts.get(text, 0) + 1
    if not counts:
        return ""
    return min(counts, key=lambda name: (-counts[name], name))


def _infer_direction(
    data: pd.DataFrame, source_name: str
) -> tuple[Direction, str]:
    """按识别号唯一性判定取得/开具；无法判定时报错，不猜。

    正常导出由电子税务局按本公司侧识别号归集：取得时购方、开具时销方
    恒为 1 种非空识别号。本函数不额外校验该不变量，只处理「哪一侧是
    本公司」的歧义；双方都唯一（单票 / 单对手方）时无法判定。

    Returns:
        (方向, 本公司识别号)：方向为「取得」或「开具」；识别号是本公司侧
        唯一的非空识别号。
    """
    buyers = _unique_texts(data["购方识别号"])
    sellers = _unique_texts(data["销方识别号"])

    if len(buyers) == 1 and len(sellers) > 1:
        return DIRECTION_OBTAINED, next(iter(buyers))
    if len(sellers) == 1 and len(buyers) > 1:
        return DIRECTION_ISSUED, next(iter(sellers))

    raise ValueError(
        format_user_error(
            ERR_INVOICE_DIRECTION,
            "Cannot determine invoice direction: "
            f"buyer ids={len(buyers)}, seller ids={len(sellers)}; "
            f"source={ascii_safe(source_name)}",
            "无法识别本公司：购方识别号 "
            f"{len(buyers)} 种、销方识别号 {len(sellers)} 种；"
            "可能只有 1 张发票，或本期只有 1 个对手方。",
        )
    )


def _ticket_frame(data: pd.DataFrame) -> pd.DataFrame:
    """按四个固定类别汇总份数与金额，行序固定为 ``TICKET_CATEGORIES``。

    分组用固定类别序的 ``Categorical`` 与 ``observed=False``，没有发票的
    类别仍以 0 份、0 金额出现；金额来自同一次数值化结果，pandas 求和跳过
    空白。票种块合计行由模板公式对四行求和，这里不构造合计行；占比由模板
    公式计算，这里不派生静态占比值。行帧不带类别列，行身份由固定行序承担。
    """
    categorized = pd.DataFrame(
        {
            "category": pd.Categorical(
                data["发票票种"]
                .map(_text)
                .map(
                    lambda ticket_type: TICKET_CATEGORY_BY_TYPE.get(
                        cast(str, ticket_type), TICKET_OTHER
                    )
                ),
                categories=TICKET_CATEGORIES,
            ),
            "amount": data["金额"],
            "tax": data["税额"],
            "gross": data["价税合计"],
        },
        index=data.index,
    )
    grouped = categorized.groupby("category", observed=False)
    sums = grouped[["amount", "tax", "gross"]].sum()
    counts = grouped.size()

    records = []
    for category in TICKET_CATEGORIES:
        category_totals = cast(pd.Series, sums.loc[category])
        records.append(
            {
                "count": int(counts.loc[category]),
                "amount": float(category_totals["amount"]),
                "tax": float(category_totals["tax"]),
                "gross": float(category_totals["gross"]),
            }
        )

    return _frame(records, _TICKET_FRAME_COLUMNS)


def _counterparty_groups(data: pd.DataFrame) -> pd.DataFrame:
    """按对方名称分组，并按全量名次排序（不截断 Top 12）。

    分组键是名称（strip 后精确匹配），同名不同识别号合并，识别号不参与
    分组；排序为价税合计降序 → 份数降序 → 名称升序（Unicode 码位）。
    名称为空的行仍单独成组：名称缺失不等于金额可以消失，宁可显示空名。
    返回表的顺序就是全量公司名次，明细排序与对方块共用这一份名次。
    """
    group_keys = data[COUNTERPARTY_NAME_COLUMN].map(_text)
    # reset_index 用 Series 名承载分组键列名。
    group_keys.name = "name"
    grouped = data.groupby(group_keys, sort=False).agg(
        count=("金额", "size"),
        amount=("金额", "sum"),
        tax=("税额", "sum"),
        gross=("价税合计", "sum"),
    )
    return (
        grouped.reset_index()
        .sort_values(
            ["gross", "count", "name"],
            ascending=[False, False, True],
            kind="mergesort",
        )
        .reset_index(drop=True)
    )


def _ratio(part: float, total: float) -> float | None:
    """价税合计占报表合计的比例；分母 ≤ 0 时返回 None。"""
    return part / total if total > 0 else None


def _counterparty_frame(
    ordered: pd.DataFrame,
    gross_total: float,
) -> pd.DataFrame:
    """从全量名次取 Top 12 行，剩余公司合并成「其他（N 家）」行。

    金额与份数来自同一次分组求和；占比用 float 相除，分母为报表价税
    合计，分母 ≤ 0 时为 ``None``。行帧只带角色列，「其他」行的 ``sequence``
    为 ``None``，由渲染器投影成空串。
    """
    top = ordered.iloc[:COUNTERPARTY_TOP_N]
    records = []
    for index, (_, record) in enumerate(top.iterrows(), start=1):
        gross = float(record["gross"])
        records.append(
            {
                "sequence": index,
                "name": str(record["name"]),
                "count": int(record["count"]),
                "amount": float(record["amount"]),
                "tax": float(record["tax"]),
                "gross": gross,
                "ratio": _ratio(gross, gross_total),
            }
        )

    remaining = ordered.iloc[COUNTERPARTY_TOP_N:]
    if len(remaining):
        gross = float(remaining["gross"].sum())
        records.append(
            {
                "sequence": None,
                "name": f"其他（{len(remaining)} 家）",
                "count": int(remaining["count"].sum()),
                "amount": float(remaining["amount"].sum()),
                "tax": float(remaining["tax"].sum()),
                "gross": gross,
                "ratio": _ratio(gross, gross_total),
            }
        )
    return _frame(records, _COUNTERPARTY_FRAME_COLUMNS)


def _invoice_number(code: str, number: str, digital: str) -> str:
    """发票号码：数电票用 20 位号码，传统票用代码-号码。"""
    if _DIGITAL_NUMBER.fullmatch(digital):
        return digital
    if code or number:
        return f"{code}-{number}"
    return ""


def _output_filename(company_label: str, direction: Direction) -> str:
    """生成 ``{公司}_{方向}_发票汇总.xlsx``，替换非法字符。

    ``company_label`` 来自 ``ReportIdentity.company_label``，计划层保证 strip
    后非空；公司名缺失时已回退到本公司识别号。文件名不携带期间，期间只由
    报表 B3 展示；方向取 ``ReportIdentity.direction`` 的字面值。
    """
    safe = _UNSAFE_FILENAME.sub("_", company_label).strip()
    return f"{safe}_{direction}_发票汇总.xlsx"


@dataclass(frozen=True)
class _PreparedDetailRow:
    """排序前的一行明细：公司名次、日期、号码与最终帧记录。"""

    rank: int
    sort_date: date | None
    number: str
    record: dict[str, Any]

    @property
    def sort_key(self) -> tuple[int, bool, date, str]:
        """公司名次（全量）→ 日期（缺失排最后）→ 发票号码。"""
        return (
            self.rank,
            self.sort_date is None,
            self.sort_date or date.max,
            self.number,
        )


def _detail_frame(
    data: pd.DataFrame,
    name_to_rank: dict[str, int],
) -> tuple[pd.DataFrame, ReportPeriod | None]:
    """构造已排序的明细帧，并返回发票期间（无可解析日期时为 ``None``）。

    排序键是公司汇总名次（全量）→ 日期（缺失排最后）→ 发票号码；Top 12
    之外的公司按全量名次排在 Top 12 之后。每张发票的金额直接取同一次
    数值化的结果，不在 Python 侧另行取整。
    """
    parsed_dates = pd.to_datetime(data["开票日期"].map(_text), errors="coerce")

    prepared: list[_PreparedDetailRow] = []
    for position, (_, row) in enumerate(data.iterrows()):
        parsed_date = parsed_dates.iloc[position]
        sort_date = None if pd.isna(parsed_date) else parsed_date.date()
        number = _invoice_number(
            _text(row["发票代码"]),
            _text(row["发票号码"]),
            _text(row["数电发票号码"]),
        )
        if not number:
            _LOGGER.warning("Invoice row without invoice number at source row %s", position + 1)
        counterparty = _text(row[COUNTERPARTY_NAME_COLUMN])
        prepared.append(
            _PreparedDetailRow(
                rank=name_to_rank[counterparty],
                sort_date=sort_date,
                number=number,
                record={
                    "sequence": 0,
                    "invoice_date": sort_date,
                    "invoice_number": number,
                    "counterparty": counterparty,
                    "counterparty_id": _text(row[COUNTERPARTY_ID_COLUMN]),
                    "amount": float(row["金额"]),
                    "tax": float(row["税额"]),
                    "gross": float(row["价税合计"]),
                    "ticket_type": _text(row["发票票种"]),
                    "status": _text(row["发票状态"]),
                    "is_positive": _text(row["是否正数发票"]),
                },
            )
        )

    prepared.sort(key=lambda item: item.sort_key)
    records = []
    for index, item in enumerate(prepared, start=1):
        record = {
            column: item.record[column] for column in _DETAIL_FRAME_COLUMNS
        }
        record["sequence"] = index
        records.append(record)
    detail_frame = _frame(records, _DETAIL_FRAME_COLUMNS)

    dates = [
        item.sort_date for item in prepared if item.sort_date is not None
    ]
    if not dates:
        return detail_frame, None
    return detail_frame, ReportPeriod(min(dates), max(dates))


def plan_invoice_report(
    frame: pd.DataFrame,
    *,
    source_name: str = "",
) -> ReportPlan:
    """从「发票基础信息」原始行生成完整报表计划。

    Args:
        frame: 原始行，含末行合计行。
        source_name: 源文件名，仅用于错误信息。

    Returns:
        报表计划。

    Raises:
        ValueError: 缺列、无发票、方向不明、金额列无法数值化或合计行对不上。
    """
    data_frame = frame.copy()
    data_frame.columns = [str(column).strip() for column in data_frame.columns]

    missing = [column for column in REQUIRED_COLUMNS if column not in data_frame.columns]
    if missing:
        raise ValueError(
            format_user_error(
                ERR_INVOICE_COLUMNS,
                f"Missing invoice columns: {ascii_safe(', '.join(missing))}",
                f"发票基础信息缺少必需列：{'、'.join(missing)}。",
            )
        )

    sequence = data_frame["序号"].map(_text)
    total_mask = sequence == TOTAL_ROW
    if not total_mask.any() or sequence.iloc[-1] != TOTAL_ROW or int(total_mask.sum()) != 1:
        raise ValueError(
            format_user_error(
                ERR_INVOICE_RECON,
                f"Total row not found; source={ascii_safe(source_name)}",
                "发票基础信息末行缺少「合计行」，无法勾稽。",
            )
        )

    total_row = data_frame.iloc[-1]
    data = data_frame.iloc[:-1].copy()
    if data.empty:
        raise ValueError(
            format_user_error(
                ERR_INVOICE_EMPTY,
                f"No invoice rows after removing total row; source={ascii_safe(source_name)}",
                "剔除合计行后没有发票数据。",
            )
        )

    direction, company_id = _infer_direction(data, source_name)
    projected = _project_source_rows(data, direction)
    report_data = _numeric_report(projected, source_name)
    totals = ReportTotals(
        amount=float(report_data["金额"].sum()),
        tax=float(report_data["税额"].sum()),
        gross=float(report_data["价税合计"].sum()),
    )
    _reconcile_totals(totals, total_row, source_name)

    company_name = _mode(report_data[COMPANY_NAME_COLUMN])
    identity = ReportIdentity(
        company_name=company_name,
        company_id=company_id,
        direction=direction,
    )
    header_anomaly = _header_anomalies(report_data, company_name)
    ticket_frame = _ticket_frame(report_data)
    # 先算全量公司名次：对方块取 Top 12，明细按同一份名次排序。
    ordered_counterparties = _counterparty_groups(report_data)
    counterparty_frame = _counterparty_frame(
        ordered_counterparties, totals.gross
    )
    name_to_rank = {
        str(name): rank
        for rank, name in enumerate(ordered_counterparties["name"], start=1)
    }
    detail_frame, period = _detail_frame(report_data, name_to_rank)

    return ReportPlan(
        identity=identity,
        period=period,
        totals=totals,
        header_anomaly=header_anomaly,
        detail_frame=detail_frame,
        counterparty_frame=counterparty_frame,
        ticket_frame=ticket_frame,
    )


def read_invoice_base(source_path: str | Path) -> pd.DataFrame:
    """读取导出工作簿的「发票基础信息」表，保留合计行。

    Args:
        source_path: 导出工作簿路径。

    Returns:
        原始行的 DataFrame。

    Raises:
        FileNotFoundError: 文件不存在。
        ValueError: 工作簿无法读取或没有「发票基础信息」表。
    """
    path = Path(source_path)
    if not path.is_file():
        raise FileNotFoundError(
            format_user_error(
                ERR_FILE_NOT_FOUND,
                f"Invoice workbook not found: {ascii_safe(path)}",
                f"找不到发票工作簿：{path}",
            )
        )

    try:
        with pd.ExcelFile(path) as excel:
            if SOURCE_SHEET not in excel.sheet_names:
                raise ValueError(
                    format_user_error(
                        ERR_SOURCE_SHEET,
                        f"Sheet not found: {ascii_safe(SOURCE_SHEET)}; "
                        "available="
                        f"{ascii_safe(', '.join(map(str, excel.sheet_names)))}",
                        f"找不到数据表「{SOURCE_SHEET}」；"
                        f"可用工作表：{'、'.join(map(str, excel.sheet_names))}。",
                    )
                )
            frame = pd.read_excel(excel, sheet_name=SOURCE_SHEET, dtype=object)
    except FileNotFoundError:
        raise
    except ValueError as exc:
        if str(exc).startswith("ERR_"):
            raise
        raise ValueError(
            format_user_error(
                ERR_SOURCE_SHEET,
                f"Unable to read invoice workbook: {ascii_safe(path)}; "
                f"error={ascii_safe(exc)}",
                f"无法读取发票工作簿：{path}；错误：{exc}",
            )
        ) from exc
    except Exception as exc:
        raise ValueError(
            format_user_error(
                ERR_SOURCE_SHEET,
                f"Unable to read invoice workbook: {ascii_safe(path)}; "
                f"error={ascii_safe(exc)}",
                f"无法读取发票工作簿：{path}；错误：{exc}",
            )
        ) from exc

    frame.columns = [str(column).strip() for column in frame.columns]
    return frame
