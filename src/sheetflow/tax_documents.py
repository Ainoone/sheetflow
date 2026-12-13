"""周期性税务 Word 文档渲染。

税务入口的普通模板分支按时间区间批量生成 Word 文档；本模块承载公司名称
校验、文件名规则与记录组装，入口只负责读取命名区域与编排个税/Word 分流。
"""

from collections.abc import Callable, Iterable
from datetime import date
from pathlib import Path
from typing import Any

from .render import render_docx
from .user_errors import ERR_OUTPUT_PATH, format_user_error


def render_periodic_tax_documents(
    named_data: dict[str, Any],
    periods: Iterable[tuple[date, date]],
    template_path: Path,
    output_dir: Path | Callable[[], Path],
) -> None:
    """按时间区间渲染普通税务 Word 文档。

    Args:
        named_data: 当前工作表命名区域读取出的业务字段。
        periods: 已切分好的时间区间，每项可解包为 (start, end)。
        template_path: 已在创建输出目录前校验通过的 Word 模板路径。
        output_dir: 本次运行的输出目录，或文件名预检通过后调用的目录创建函数。

    Raises:
        ValueError: CN 不是非空公司名称(ERR_OUTPUT_PATH)，或生成的文件名
            无效/重复(ERR_OUTPUT_PATH)。
        FileNotFoundError: 模板文件不存在(ERR_FILE_NOT_FOUND)。
        KeyError: 模板渲染所需字段缺失。
    """
    company_name = named_data.get('CN')
    if not isinstance(company_name, str) or not company_name.strip():
        raise ValueError(
            format_user_error(
                ERR_OUTPUT_PATH,
                "CN must be a non-empty company name for the output filename",
                "生成文件名前，CN 必须填写非空的公司名称。",
            )
        )

    records = (
        {**named_data, 'start': start, 'end': end}
        for start, end in periods
    )
    render_docx(
        records,
        template_path,
        output_dir,
        filename=lambda m: f"{company_name[:6]}_{m['end'].year}年{m['end'].month:02}月.docx",
    )
