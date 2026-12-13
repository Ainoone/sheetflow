


from collections.abc import Mapping
from typing import Any

from .user_errors import ERR_TEMPLATE_WRITE_FAILED, ascii_safe, format_user_error


def write_template_fields(sheet: Any, data: Mapping[str, Any]) -> None:
    """向工作表写入模板字段，任一失败时抛出统一错误。

    Args:
        sheet: xlwings 工作表对象；字段名按命名区域或单元格地址直接传给
            ``sheet.range(key)``。
        data: 字段名到字段值的映射。

    Raises:
        RuntimeError: 任一字段写入失败(ERR_TEMPLATE_WRITE_FAILED)，错误信息
            汇总全部失败项。
    """
    failed: list[tuple[str, Exception]] = []
    for key, value in data.items():
        try:
            sheet.range(key).value = value
        except Exception as exc:
            failed.append((key, exc))
    if not failed:
        return

    details = "; ".join(f"{ascii_safe(key)}: {ascii_safe(exc)}" for key, exc in failed)
    raise RuntimeError(
        format_user_error(
            ERR_TEMPLATE_WRITE_FAILED,
            f"Template fields failed: {details}",
            f"模板字段写入失败：{details}",
        )
    )
