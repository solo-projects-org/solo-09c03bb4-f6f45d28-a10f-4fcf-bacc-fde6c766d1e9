"""明细键归一化：把模板表头与事实 CSV 的标签统一成可连接的规范字符串。

模板侧的月份可能是 Excel 日期单元格（layout 已格式化为 ``YYYY-MM``），
也可能是 ``2026/1``、``2026年1月``、``2026.01``、``202601`` 等文本；
事实 CSV 里的月份写法同样可能五花八门。两侧都经过 :func:`canon_month`，
保证 SQL 脚本里内嵌的键与装入 ``facts`` 的键在同一口径上连接。

水厂号、指标名只做 NFKC、去首尾空白与内部空白折叠，不做语义改写。
"""

from __future__ import annotations

import datetime as _dt
import re
import unicodedata

_MONTH_SLASH_RE = re.compile(r"^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?\s*$")
_MONTH_COMPACT_RE = re.compile(r"^(\d{4})(\d{2})$")
_WS_RE = re.compile(r"\s+")


def canon_text(value) -> str:
    """普通标签归一化：None->''，日期->YYYY-MM，其余 NFKC + 空白折叠。"""
    if value is None:
        return ""
    if isinstance(value, (_dt.datetime, _dt.date)):
        return value.strftime("%Y-%m")
    text = unicodedata.normalize("NFKC", str(value))
    text = _WS_RE.sub(" ", text).strip()
    return text


def canon_month(value) -> str:
    """月份归一化为 ``YYYY-MM``；无法识别的文本原样返回（交由缺报逻辑暴露）。"""
    if isinstance(value, (_dt.datetime, _dt.date)):
        return value.strftime("%Y-%m")
    text = canon_text(value)
    if not text:
        return ""

    match = _MONTH_SLASH_RE.match(text)
    if match:
        year, month = int(match.group(1)), int(match.group(2))
        if 1 <= month <= 12 and 1900 <= year <= 2200:
            return f"{year:04d}-{month:02d}"

    compact = _MONTH_COMPACT_RE.match(text)
    if compact:
        year, month = int(compact.group(1)), int(compact.group(2))
        if 1 <= month <= 12 and 1900 <= year <= 2200:
            return f"{year:04d}-{month:02d}"

    return text


def canon_key(plant, month, metric) -> tuple[str, str, str]:
    """归一化三元明细键 ``(plant, month, metric)``。"""
    return (canon_text(plant), canon_month(month), canon_text(metric))
