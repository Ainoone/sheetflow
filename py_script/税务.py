"""税务申报 Word/Excel 文档批量生成。

对应 税务.xlsx 的 Run main 入口。
支持普通税务模板渲染和个税压缩包两种模式；普通 Word 模板会在创建输出目录前校验。
"""

import xlwings as xw

from sheetflow import (
    NamedRangeDict,
    create_output_dir_for_workbook,
    generate_period_range,
    generate_personal_income_tax,
    pop_required,
    pop_required_many,
    render_periodic_tax_documents,
    require_template,
    run_main,
)

PERSONAL_INCOME_TAX_PACKAGE = '个税压缩包'
PERIOD_KEYS = ('start', 'end', 'freq')


@run_main("tax")
def main() -> None:
    """xlwings 入口：按时间区间生成税务 Word 文档或个税压缩包。

    当前工作表必须包含 Template、start、end、freq 命名区域。Template 为
    "个税压缩包" 时直接调用个税 Excel 生成流程；其他值按同名 Word 模板渲染
    周期性税务文档，并在创建输出目录前确认 Word 模板存在。

    Raises:
        RuntimeError: 当前工作表缺少必需命名区域(ERR_MISSING_NAMED_RANGE)，
            或无法创建输出目录(ERR_OUTPUT_DIR)。
        FileNotFoundError: Template 指定的模板文件不存在(ERR_TEMPLATE_NOT_FOUND)。
        TypeError: start 或 end 不是支持的日期类型。
        ValueError: freq 不是支持的时间切分频率、日期元组无效，或 Word 分支的
            CN 不是非空公司名称(ERR_OUTPUT_PATH)。
        KeyError: 文件名生成或模板渲染所需字段缺失。
    """
    wb = xw.Book.caller()

    named_data = NamedRangeDict(wb.sheets.active).data
    sheet_name = wb.sheets.active.name
    template_name = pop_required(named_data, 'Template', source=sheet_name)
    timeseries = pop_required_many(named_data, PERIOD_KEYS, source=sheet_name)
    # 此调用会立即校验日期与频率；返回的一次性迭代器再由下游消费。
    periods = generate_period_range(timeseries)

    # 个税流程生成 Excel 后压缩；普通 Word 流程先确认模板存在，避免空输出目录。
    if template_name == PERSONAL_INCOME_TAX_PACKAGE:
        output_dir = create_output_dir_for_workbook(wb)
        generate_personal_income_tax(named_data, periods, output_dir)
    else:
        template_path = require_template(template_name)
        render_periodic_tax_documents(
            named_data, periods, template_path,
            lambda: create_output_dir_for_workbook(wb),
        )
