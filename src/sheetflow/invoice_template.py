"""提供发票报表模板的公开生成与取用接口。
"""

from __future__ import annotations

import tempfile
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path

from .invoice_template_generator import generate_template
from .user_errors import ERR_OUTPUT_PATH, ascii_safe, format_user_error

INVOICE_TEMPLATE_NAME = "发票报表模板.xlsx"
INVOICE_TEMPLATE_PATH = (
    Path(__file__).with_name("Template") / "Excel" / INVOICE_TEMPLATE_NAME
)

__all__ = [
    "INVOICE_TEMPLATE_NAME",
    "INVOICE_TEMPLATE_PATH",
    "generate_invoice_template",
    "invoice_template_for_use",
]


def _template_output_error(path: Path) -> ValueError:
    """模板文件被占用时给出可操作的错误，而不是裸 WinError。"""
    return ValueError(
        format_user_error(
            ERR_OUTPUT_PATH,
            f"Cannot write template file: {ascii_safe(path)}",
            f"无法写入模板文件，请先在 Excel 中关闭 {path.name}",
        )
    )


def generate_invoice_template(
    output_path: str | Path = INVOICE_TEMPLATE_PATH,
    *,
    app: object | None = None,
) -> Path:
    """从静态版式数据生成模板，不需要桌面 Excel。

    结构、表样式、字体、冻结与票种块名称由 ``invoice_template_generator``
    用 openpyxl 写入；产物先写同目录临时文件，成功后原子替换目标，失败时
    保留旧模板并清理半成品。默认字体与页边距随 openpyxl，属于语义比较器
    忽略项。``make check`` 与 ``make template`` 都不启动 Excel。

    Args:
        output_path: 模板输出路径。
        app: 兼容交付链签名而保留；生成忽略该参数。

    Returns:
        实际写出的路径。

    Raises:
        ValueError: 输出文件被占用（``ERR_OUTPUT_PATH``），提示先在 Excel
            中关闭。
    """
    output = Path(output_path)
    try:
        return generate_template(output)
    except PermissionError as exc:
        raise _template_output_error(output) from exc


@contextmanager
def invoice_template_for_use(
    template_path: str | Path = INVOICE_TEMPLATE_PATH,
    *,
    app: object | None = None,
) -> Iterator[Path]:
    """交出可直接复制的模板路径，缺失时临时生成并在退出时清理。

    模板文件存在即交出原路径，不生成、不做结构校验；缺失时创建临时目录，
    以 ``INVOICE_TEMPLATE_NAME`` 命名生成，交出该临时路径，退出时删除临时
    目录。生成不需要桌面 Excel；生成失败时异常原样传播且不留下半成品；
    本接口绝不写包内默认路径。

    Args:
        template_path: 模板路径；不存在时走临时生成兜底。
        app: 兼容交付链签名而保留；透传给生成入口并由其忽略。

    Yields:
        模板路径；只在上下文生命周期内有效。
    """
    template = Path(template_path)
    if template.is_file():
        yield template
        return
    with tempfile.TemporaryDirectory(
        prefix="sheetflow-invoice-template-"
    ) as directory:
        generated = Path(directory) / INVOICE_TEMPLATE_NAME
        generate_invoice_template(generated, app=app)
        yield generated
