"""明细页表头解析。

两种版面（行列互换关系）：

plant_rows（旧版，水厂在行）
    第 1 行：水厂号 | 月份（可横向合并）……
    第 2 行：水厂号 | 指标 ……
    第 3 行起：首列水厂号，其余列为数据；数据列 = 月份 × 指标。

metric_rows（新版，水厂在列，即行列换位后）
    第 1 行：水厂号 | 水厂号……（每个数据列对应一个水厂，可横向合并）
    第 2 行起：第 1 列月份、第 2 列指标，第 3 列起为数据；
    月份列支持纵向合并（横向月份合并换位后的形态）。

两种版面最终都归一到 (水厂号, 月份, 指标) 三元组明细键。
"""

from __future__ import annotations

import datetime as _dt
import re
from dataclasses import dataclass

PLANT_ROWS = "plant_rows"
METRIC_ROWS = "metric_rows"
ORIENTATIONS = (PLANT_ROWS, METRIC_ROWS)

PLANT_COL = 1
PLANT_ROWS_DATA_START = 3
METRIC_ROWS_DATA_START = 2
_MONTH_RE = re.compile(r"^\d{4}[-/年.]\d{1,2}")


@dataclass(frozen=True)
class DetailLayout:
    orientation: str
    # 每个数据格坐标 -> 归一化标签
    month_label: dict  # {(row, col): "2026-01"}
    metric_label: dict  # {(row, col): "供水量"}
    plant_label: dict  # {(row, col): "W001"}
    data_cells: tuple  # ((row, col), ...)，按行优先排序
    max_row: int
    max_col: int

    def key(self, row: int, col: int):
        """返回 (水厂号, 月份, 指标)，标签缺失返回 None。"""
        plant = self.plant_label.get((row, col))
        month = self.month_label.get((row, col))
        metric = self.metric_label.get((row, col))
        if not plant or not month or not metric:
            return None
        return str(plant), str(month), str(metric)


def normalize_label(value) -> str:
    """月份/指标/水厂号统一成可比较的字符串。"""
    if value is None:
        return ""
    if isinstance(value, _dt.datetime):
        return value.strftime("%Y-%m")
    if isinstance(value, _dt.date):
        return value.strftime("%Y-%m")
    return str(value).strip()


def looks_like_month(value) -> bool:
    if isinstance(value, (_dt.date, _dt.datetime)):
        return True
    text = normalize_label(value)
    return bool(text) and ("月" in text or bool(_MONTH_RE.match(text)))


def _merged_value_map(ws) -> dict:
    """合并区域左上角值铺到区域内每个格子：{(row, col): value}。"""
    filled: dict[tuple[int, int], object] = {}
    for rng in ws.merged_cells.ranges:
        top = ws.cell(rng.min_row, rng.min_col).value
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                filled[(r, c)] = top
    return filled


def _cell(ws, row: int, col: int, merged_map: dict) -> object:
    if (row, col) in merged_map:
        return merged_map[(row, col)]
    return ws.cell(row, col).value


def detect_orientation(ws) -> str:
    """自动识别版面。

    换位后第 2 行第 1 列是月份标签；旧版第 2 行第 1 列是“水厂号/指标”类表头。
    识别不出来时按旧版 plant_rows 处理。
    """
    if looks_like_month(ws.cell(2, 1).value):
        return METRIC_ROWS
    return PLANT_ROWS


def parse_detail_layout(ws, orientation: str | None = None) -> DetailLayout:
    if orientation is None:
        orientation = detect_orientation(ws)
    if orientation not in ORIENTATIONS:
        raise ValueError(f"未知版面方向: {orientation!r}")

    max_row, max_col = ws.max_row, ws.max_column
    merged_map = _merged_value_map(ws)

    month_label: dict[tuple[int, int], str] = {}
    metric_label: dict[tuple[int, int], str] = {}
    plant_label: dict[tuple[int, int], str] = {}
    data_cells: list[tuple[int, int]] = []

    if orientation == PLANT_ROWS:
        # 列方向表头：第1行月份（可横向合并），第2行指标；行方向首列水厂号
        col_month: dict[int, str] = {}
        col_metric: dict[int, str] = {}
        for c in range(2, max_col + 1):
            m = normalize_label(_cell(ws, 1, c, merged_map))
            k = normalize_label(_cell(ws, 2, c, merged_map))
            if m:
                col_month[c] = m
            if k:
                col_metric[c] = k
        for r in range(PLANT_ROWS_DATA_START, max_row + 1):
            plant = normalize_label(ws.cell(r, PLANT_COL).value)
            if not plant:
                continue
            for c in range(2, max_col + 1):
                if c not in col_month or c not in col_metric:
                    continue
                coord = (r, c)
                month_label[coord] = col_month[c]
                metric_label[coord] = col_metric[c]
                plant_label[coord] = plant
                data_cells.append(coord)
    else:
        # 第 1 行水厂号表头（每列一个水厂，支持横向合并）
        col_plant: dict[int, str] = {}
        for c in range(2, max_col + 1):
            plant = normalize_label(_cell(ws, 1, c, merged_map))
            if plant:
                col_plant[c] = plant
        # 第 2 行起：第1列月份（可纵向合并），第2列指标，第3列起数据
        for r in range(METRIC_ROWS_DATA_START, max_row + 1):
            month = normalize_label(_cell(ws, r, 1, merged_map))
            metric = normalize_label(_cell(ws, r, 2, merged_map))
            if not month or not metric:
                continue
            for c in range(3, max_col + 1):
                if c not in col_plant:
                    continue
                coord = (r, c)
                month_label[coord] = month
                metric_label[coord] = metric
                plant_label[coord] = col_plant[c]
                data_cells.append(coord)

    return DetailLayout(
        orientation=orientation,
        month_label=month_label,
        metric_label=metric_label,
        plant_label=plant_label,
        data_cells=tuple(data_cells),
        max_row=max_row,
        max_col=max_col,
    )


def iter_batches(seq, batch_size: int):
    """把长序列切成批，避免一次性展开数十万明细键。"""
    if batch_size <= 0:
        raise ValueError("batch_size 必须为正整数")
    batch: list = []
    for item in seq:
        batch.append(item)
        if len(batch) >= batch_size:
            yield batch
            batch = []
    if batch:
        yield batch
