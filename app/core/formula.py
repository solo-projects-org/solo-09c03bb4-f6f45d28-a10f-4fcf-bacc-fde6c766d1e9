"""合计页公式解析。

业务规则（需求）：每个合计项只支持 ``=SUM(明细页!一块矩形)`` 形式，
单参数、单 sheet、连续矩形；多参数、跨表、整列引用、非 SUM 函数等一律
返回解析错误，由上层标记“待复核”。
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from openpyxl.utils.cell import column_index_from_string, coordinate_to_tuple

_SUM_RE = re.compile(r"^\s*SUM\s*\(\s*([^()]*?)\s*\)\s*$", re.IGNORECASE)
_REF_RE = re.compile(
    r"^(?:'((?:[^']|'')*)'|([^'!]+))!"
    r"(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?$"
)
_NUM_HINT = ("编号", "序号", "代码", "号")


@dataclass(frozen=True)
class RectRange:
    sheet: str
    min_row: int
    min_col: int
    max_row: int
    max_col: int

    @property
    def cell_count(self) -> int:
        return (self.max_row - self.min_row + 1) * (self.max_col - self.min_col + 1)

    def coords(self):
        """逐个产出格子坐标，调用方自行分批消费。"""
        for r in range(self.min_row, self.max_row + 1):
            for c in range(self.min_col, self.max_col + 1):
                yield r, c


@dataclass
class SummaryItem:
    number: str            # 合计项编号（归一化字符串）
    row: int               # 所在合计页行号
    formula: str | None    # 原始公式
    parsed: RectRange | None = None
    error: str | None = None  # 非空表示公式无法识别 -> 待复核


def _strip_abs(ref: str) -> str:
    return ref.replace("$", "")


def parse_sum_rect(formula: str, detail_sheet: str) -> RectRange:
    """把 ``=SUM(...)`` 解析成 RectRange；不符合约定时抛 ValueError。"""
    if not isinstance(formula, str) or not formula.startswith("="):
        raise ValueError("不是公式单元格")
    match = _SUM_RE.match(formula[1:])
    if not match:
        raise ValueError("仅支持单个 SUM() 引用一块矩形区域")
    arg = match.group(1).strip()
    if "," in arg:
        raise ValueError("SUM 含多个参数，不是一块矩形")
    ref = _REF_RE.match(arg)
    if not ref:
        raise ValueError("引用形式无法识别（需为 工作表!矩形区域）")
    sheet_quoted, sheet_plain, start_ref, end_ref = ref.groups()
    sheet = sheet_quoted.replace("''", "'") if sheet_quoted is not None else sheet_plain.strip()
    if sheet != detail_sheet:
        raise ValueError(f"引用的工作表 {sheet!r} 不是明细页 {detail_sheet!r}")

    s_row, s_col = coordinate_to_tuple(_strip_abs(start_ref))
    if end_ref:
        e_row, e_col = coordinate_to_tuple(_strip_abs(end_ref))
    else:
        e_row, e_col = s_row, s_col
    # 整列/整行引用（如 A:A、1:1）在上面的正则里已被排除，这里再兜底一次
    if min(s_row, e_row) < 1 or min(s_col, e_col) < 1:
        raise ValueError("不支持整行/整列引用")
    return RectRange(
        sheet=sheet,
        min_row=min(s_row, e_row),
        min_col=min(s_col, e_col),
        max_row=max(s_row, e_row),
        max_col=max(s_col, e_col),
    )


def _find_number_column(ws) -> int:
    for c in range(1, min(ws.max_column, 20) + 1):
        header = ws.cell(1, c).value
        if header and any(h in str(header) for h in _NUM_HINT):
            return c
    return 1


def parse_summary_sheet(ws, detail_sheet: str) -> list[SummaryItem]:
    """读取合计页：按行找编号与公式，逐号解析。"""
    number_col = _find_number_column(ws)
    items: list[SummaryItem] = []
    # 第 1 行是列标题（编号/名称/公式），数据行从第 2 行开始
    for r in range(2, ws.max_row + 1):
        number = ws.cell(r, number_col).value
        if number is None or not str(number).strip():
            continue
        formulas: list[tuple[int, str]] = []
        for c in range(1, ws.max_column + 1):
            if c == number_col:
                continue
            cell = ws.cell(r, c)
            value = cell.value
            if isinstance(value, str) and value.startswith("="):
                formulas.append((c, value))
        number_text = str(number).strip()
        if not formulas:
            items.append(SummaryItem(number_text, r, None, error="该行未找到合计公式"))
            continue
        if len(formulas) > 1:
            items.append(
                SummaryItem(number_text, r, formulas[0][1],
                            error=f"该行存在 {len(formulas)} 个公式，每项只允许一条 SUM 引用")
            )
            continue
        formula_text = formulas[0][1]
        item = SummaryItem(number_text, r, formula_text)
        try:
            item.parsed = parse_sum_rect(formula_text, detail_sheet)
        except ValueError as exc:
            item.error = str(exc)
        items.append(item)
    return items
