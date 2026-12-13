"""全量发票查询导出的 Run main 入口。

把导出工作簿重命名为 ``invoice.xlsx`` 后在 Excel 中点击 Run main；入口读取
调用者工作簿自身，自动判定取得/开具，在源目录的时间戳子目录生成只含
「公司汇总」与「发票明细」的干净交付版。导出工作簿全程只读，作为底稿保留。
"""

from pathlib import Path

import xlwings as xw

from sheetflow import (
    create_output_dir_for_workbook,
    plan_invoice_report,
    read_invoice_base,
    run_main,
    write_clean_invoice_report,
)
from sheetflow.user_errors import ERR_INVALID_PATH, ascii_safe, format_user_error


@run_main("invoice")
def main() -> None:
    """读取调用者工作簿并生成干净交付版。

    Raises:
        ValueError: 工作簿没有绝对路径、缺表、缺列、方向不明或合计行对不上。
        RuntimeError: 无法创建输出目录或写入报表。
    """
    workbook = xw.Book.caller()
    source = Path(workbook.fullname)
    if not source.is_absolute():
        raise ValueError(
            format_user_error(
                ERR_INVALID_PATH,
                f"Cannot resolve workbook path: {ascii_safe(source)}",
                f"工作簿没有绝对保存路径：{source}",
            )
        )

    frame = read_invoice_base(source)
    plan = plan_invoice_report(frame, source_name=source.name)
    output_dir = create_output_dir_for_workbook(workbook)
    output = output_dir / plan.identity.output_filename
    write_clean_invoice_report(output, plan, app=workbook.app)
