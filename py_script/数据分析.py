"""单记录 Excel 模板填充。

对应 数据分析.xlsx 的 Run main 入口。

前提: namedrange.py 已完成命名区域创建，目标工作表已手动追加工作表级
Template 命名区域。
"""

import xlwings as xw

from sheetflow import (
    NamedRangeDict,
    create_output_dir_for_workbook,
    pop_required,
    require_template,
    run_main,
    write_template_fields,
)


@run_main("data_analysis")
def main() -> None:
    """xlwings 入口：将当前工作表的一条记录填入 Excel 模板。

    若当前活动表是 named range 配置表，会先切换到第一个非配置表。
    当前目标表必须包含 Template 命名区域；可选 Sheet 命名区域用于指定模板中的
    目标工作表，否则默认写入模板首个工作表。

    Raises:
        RuntimeError: 当前工作表缺少 Template 命名区域(ERR_MISSING_NAMED_RANGE)，
            无法创建输出目录(ERR_OUTPUT_DIR)，或模板字段写入失败
            (ERR_TEMPLATE_WRITE_FAILED)。
        FileNotFoundError: Template 指定的 Excel 模板不存在(ERR_TEMPLATE_NOT_FOUND)。
    """
    wb = xw.Book.caller()

    # 若误留在 named range 配置表，自动切换到目标表。
    if wb.sheets.active.name == 'named range':
        target = next((s for s in wb.sheets if s.name != 'named range'), None)
        if target is not None:
            target.activate()

    nrd = NamedRangeDict(wb.sheets.active).data

    template_name = pop_required(nrd, 'Template', source=wb.sheets.active.name)
    template_path = require_template(template_name, suffix='xlsx')
    output_dir = create_output_dir_for_workbook(wb)

    with xw.App(visible=False, add_book=False) as app:
        app.display_alerts = False
        app.screen_updating = False
        twb = app.books.open(template_path)
        try:
            # Template 只用于选择模板；Sheet 只用于选择模板工作表，
            # 其余命名区域才作为模板字段写入。
            sheet_name = nrd.pop('Sheet', None)
            sht = twb.sheets[sheet_name] if sheet_name else twb.sheets[0]

            # 任一字段写入失败都会抛出 ERR_TEMPLATE_WRITE_FAILED，不保存正式文件。
            write_template_fields(sht, nrd)

            output_path = output_dir / f'DONE_{template_name}.xlsx'
            twb.save(output_path)
        finally:
            twb.close()
