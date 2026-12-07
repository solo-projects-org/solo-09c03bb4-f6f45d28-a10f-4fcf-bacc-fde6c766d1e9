"""月报模板解析：合计编号 + 单矩形 SUM 读法（沿用 formula.py / layout.py）。

输入一份月报 XLSX（含明细页与合计页），输出 :class:`TemplatePlan`：

* 每个合计项一条 ``=SUM(明细页!单矩形)``，矩形按坐标展开成模板预期明细键
  ``(plant, month, metric)``；
* 停发脚本的三类模板错误逐项收集，错误都带合计编号：
  - ``formula``         公式无法识别（含无公式、一行多公式、多参数、跨表等）；
  - ``out_of_bounds``    引用矩形有格子落在明细标签区域之外（引用越界）；
  - ``duplicate_key``   引用展开后的明细键不唯一（同一键对应多个格子）；
* 另外把“合计编号重复”视为模板结构错误（``duplicate_number``），
  否则两个合计项会在 SQL 里被合并成同一项。

只要 :attr:`TemplatePlan.issues` 非空，就不得生成/下发 SQL 脚本。
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter

from .formula import RectRange, _find_number_column, parse_summary_sheet
from .keys import canon_key
from .layout import parse_detail_layout

DETAIL_HINTS = ("明细", "明细页", "数据")
SUMMARY_HINTS = ("合计", "汇总", "总计")

# 问题类别（同时作为 API/页面上的稳定标识）
ISSUE_FORMULA = "formula"
ISSUE_OUT_OF_BOUNDS = "out_of_bounds"
ISSUE_DUPLICATE_KEY = "duplicate_key"
ISSUE_DUPLICATE_NUMBER = "duplicate_number"
ISSUE_WORKBOOK = "workbook"


class TemplateLoadError(ValueError):
    """工作簿本身无法打开或缺少必要工作表。"""


@dataclass(frozen=True)
class TemplateIssue:
    number: str
    kind: str
    reason: str

    def to_dict(self) -> dict:
        return {"number": self.number, "kind": self.kind, "reason": self.reason}


@dataclass
class ExpectedItem:
    """一个合计项展开后的预期键集合（项内键唯一、有序）。"""

    number: str
    seq: int                 # 合计页数据行序（从 0 开始，决定脚本输出顺序）
    row: int                 # 合计页行号（1 基）
    name: str
    formula: str
    ref_rect: str            # 归一化的矩形引用文本，如 明细!B3:E4
    rect: RectRange
    keys: list[tuple[str, str, str]] = field(default_factory=list)

    @property
    def expected_count(self) -> int:
        return len(self.keys)


@dataclass
class TemplatePlan:
    path: str
    detail_sheet: str
    summary_sheet: str
    orientation: str
    items: list[ExpectedItem]
    issues: list[TemplateIssue]
    sheet_names: list[str]
    data_cell_count: int = 0
    template_duplicate_keys: tuple = ()

    @property
    def ok(self) -> bool:
        return not self.issues

    @property
    def expected_key_rows(self) -> int:
        """所有合计项预期键行数之和（共用大片明细时会按项重复计）。"""
        return sum(item.expected_count for item in self.items)

    def item_by_number(self, number: str) -> ExpectedItem | None:
        return next((item for item in self.items if item.number == number), None)


def pick_sheets(names: list[str]) -> tuple[str, str]:
    """与旧核对工具一致的工作表识别：表名含 明细/合计 提示词。"""
    detail = next((n for n in names if any(h in n for h in DETAIL_HINTS)), None)
    summary = next((n for n in names if any(h in n for h in SUMMARY_HINTS)), None)
    if detail and summary and detail != summary:
        return detail, summary
    if len(names) >= 2:
        return names[0], names[1]
    raise TemplateLoadError("工作簿至少需要明细页与合计页两个工作表")


def rect_ref_text(rect: RectRange) -> str:
    """把 RectRange 还原成 ``工作表!左上:右下`` 文本。"""
    start = f"{get_column_letter(rect.min_col)}{rect.min_row}"
    end = f"{get_column_letter(rect.max_col)}{rect.max_row}"
    if start == end:
        return f"{rect.sheet}!{start}"
    return f"{rect.sheet}!{start}:{end}"


def _find_name_column(ws, number_col: int) -> int | None:
    """找“合计项名称”列：表头含 名称/项目/名字；找不到返回 None。"""
    for c in range(1, min(ws.max_column, 30) + 1):
        if c == number_col:
            continue
        header = ws.cell(1, c).value
        if header and any(h in str(header) for h in ("名称", "项目", "名字")):
            return c
    return None


def _global_key_coords(layout) -> dict[tuple[str, str, str], list[tuple[int, int]]]:
    """明细页全部数据格 -> 规范键 -> 坐标列表（用于模板级重键判断）。"""
    mapping: dict[tuple[str, str, str], list[tuple[int, int]]] = defaultdict(list)
    for coord in layout.data_cells:
        row, col = coord
        raw = layout.key(row, col)
        if raw is None:
            continue
        mapping[canon_key(*raw)].append((row, col))
    return mapping


def parse_template(path: str, orientation: str | None = None) -> TemplatePlan:
    """读取并校验月报模板，返回计划；结构性打不开的问题抛 TemplateLoadError。"""
    try:
        wb = load_workbook(path, data_only=False, read_only=False)
    except Exception as exc:  # 坏文件/非 xlsx
        raise TemplateLoadError(f"无法打开 XLSX 模板：{exc}") from exc

    names = wb.sheetnames
    detail_name, summary_name = pick_sheets(names)
    detail_ws = wb[detail_name]
    summary_ws = wb[summary_name]

    layout = parse_detail_layout(detail_ws, orientation)
    summary_items = parse_summary_sheet(summary_ws, detail_name)
    number_col = _find_number_column(summary_ws)
    name_col = _find_name_column(summary_ws, number_col)

    global_key_coords = _global_key_coords(layout)
    template_dup = {k for k, coords in global_key_coords.items() if len(coords) > 1}

    issues: list[TemplateIssue] = []
    items: list[ExpectedItem] = []

    # 合计编号重复检查（编号是 SQL 结果主键，必须唯一）
    number_counts = Counter(si.number for si in summary_items)
    for number, count in number_counts.items():
        if count > 1:
            issues.append(TemplateIssue(
                number, ISSUE_DUPLICATE_NUMBER,
                f"合计编号 {number!r} 在合计页出现 {count} 次，编号必须唯一",
            ))

    for seq, si in enumerate(summary_items):
        name = ""
        if name_col is not None:
            raw_name = summary_ws.cell(si.row, name_col).value
            name = "" if raw_name is None else str(raw_name).strip()

        # 1) 公式本身无法识别 —— 编号必须随错误指出
        if si.error is not None or si.parsed is None:
            issues.append(TemplateIssue(
                si.number, ISSUE_FORMULA,
                f"模板公式无法识别：{si.error or '该行未找到合计公式'}"
                f"（原始公式：{si.formula or '空'}）",
            ))
            continue

        rect = si.parsed
        ref_text = rect_ref_text(rect)

        # 2) 矩形逐格展开，越界/标签缺失记为引用越界
        expanded: list[tuple[tuple[int, int], tuple[str, str, str]]] = []
        bad_coords: list[tuple[int, int]] = []
        for row, col in rect.coords():
            if (row < 1 or col < 1 or row > layout.max_row
                    or col > layout.max_col):
                bad_coords.append((row, col))
                continue
            raw_key = layout.key(row, col)
            if raw_key is None:
                bad_coords.append((row, col))
                continue
            expanded.append(((row, col), canon_key(*raw_key)))

        if bad_coords:
            sample = ", ".join(
                f"{get_column_letter(c)}{r}" for r, c in bad_coords[:5]
            )
            more = "" if len(bad_coords) <= 5 else f" 等 {len(bad_coords)} 格"
            issues.append(TemplateIssue(
                si.number, ISSUE_OUT_OF_BOUNDS,
                f"引用越界：{ref_text} 有 {len(bad_coords)} 个格子落在明细标签区域之外"
                f"（如 {sample}{more}）",
            ))
            continue

        # 3a) 项内展开出现同键多格 —— 引用键不唯一，脚本无法按键一一编码
        key_coords: dict[tuple[str, str, str], list[tuple[int, int]]] = defaultdict(list)
        for coord, key in expanded:
            key_coords[key].append(coord)
        inside_dup = {k: cs for k, cs in key_coords.items() if len(cs) > 1}
        if inside_dup:
            key, coords = next(iter(inside_dup.items()))
            coord_text = ", ".join(
                f"{get_column_letter(c)}{r}" for r, c in coords[:6]
            )
            issues.append(TemplateIssue(
                si.number, ISSUE_DUPLICATE_KEY,
                f"引用键不唯一：键 ({key[0]}, {key[1]}, {key[2]}) 在 {ref_text} "
                f"内对应 {len(coords)} 个格子（{coord_text}），无法一一对应事实",
            ))
            continue

        items.append(ExpectedItem(
            number=si.number,
            seq=seq,
            row=si.row,
            name=name,
            formula=si.formula or "",
            ref_rect=ref_text,
            rect=rect,
            keys=[key for _, key in expanded],
        ))

    return TemplatePlan(
        path=path,
        detail_sheet=detail_name,
        summary_sheet=summary_name,
        orientation=layout.orientation,
        items=items,
        issues=issues,
        sheet_names=names,
        data_cell_count=len(layout.data_cells),
        template_duplicate_keys=tuple(sorted(template_dup)),
    )
