"""XLSX 工作簿加载与明细键索引。"""

from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass, field

from openpyxl import load_workbook

from .formula import SummaryItem, parse_summary_sheet
from .layout import DetailLayout, iter_batches, parse_detail_layout

DETAIL_HINTS = ("明细", "明细页", "数据")
SUMMARY_HINTS = ("合计", "汇总", "总计")


@dataclass
class KeyIndex:
    """(水厂号, 月份, 指标) -> 整数 id 的索引。

    重复键只保留首个 id，重复内容记录在 duplicate_keys 中；
    空单元格同样计入（空值也算被引用）。
    """

    key_to_id: dict = field(default_factory=dict)
    id_to_key: dict = field(default_factory=dict)
    coord_to_id: dict = field(default_factory=dict)
    duplicate_coords: list = field(default_factory=list)
    duplicate_keys: set = field(default_factory=set)
    non_numeric: list = field(default_factory=list)
    blank_cells: int = 0
    data_cells: int = 0

    @staticmethod
    def build(ws, layout: DetailLayout, batch_size: int = 20000) -> "KeyIndex":
        index = KeyIndex()
        for batch in iter_batches(layout.data_cells, batch_size):
            for row, col in batch:
                key = layout.key(row, col)
                if key is None:
                    continue
                index.data_cells += 1
                value = ws.cell(row, col).value
                if value is None or (isinstance(value, str) and not value.strip()):
                    index.blank_cells += 1
                elif isinstance(value, bool) or not isinstance(
                    value, (int, float, _dt.datetime, _dt.date)
                ):
                    index.non_numeric.append((row, col, key, value))
                if key in index.key_to_id:
                    index.duplicate_coords.append((row, col, key))
                    index.duplicate_keys.add(key)
                    index.coord_to_id[(row, col)] = index.key_to_id[key]
                else:
                    new_id = len(index.key_to_id)
                    index.key_to_id[key] = new_id
                    index.id_to_key[new_id] = key
                    index.coord_to_id[(row, col)] = new_id
        return index

    def id_of_coord(self, row: int, col: int):
        return self.coord_to_id.get((row, col))

    def key_of_id(self, item_id: int):
        return self.id_to_key.get(item_id)


@dataclass
class WorkbookBundle:
    path: str
    detail_sheet: str
    summary_sheet: str
    orientation: str
    layout: DetailLayout
    index: KeyIndex
    items: list  # list[SummaryItem]
    sheet_names: list


def _pick_sheets(names: list[str]) -> tuple[str, str]:
    detail = next((n for n in names if any(h in n for h in DETAIL_HINTS)), None)
    summary = next((n for n in names if any(h in n for h in SUMMARY_HINTS)), None)
    if detail and summary and detail != summary:
        return detail, summary
    if len(names) >= 2:
        return names[0], names[1]
    raise ValueError("工作簿至少需要明细页与合计页两个工作表")


def load_bundle(
    path: str,
    *,
    detail_sheet: str | None = None,
    summary_sheet: str | None = None,
    orientation: str | None = None,
    batch_size: int = 20000,
) -> WorkbookBundle:
    wb = load_workbook(path, data_only=False, read_only=False)
    names = wb.sheetnames
    if detail_sheet or summary_sheet:
        if not detail_sheet or not summary_sheet:
            raise ValueError("明细页和合计页需要同时指定")
        if detail_sheet not in names or summary_sheet not in names:
            raise ValueError("指定的工作表名不存在于工作簿中")
        detail_name, summary_name = detail_sheet, summary_sheet
    else:
        detail_name, summary_name = _pick_sheets(names)

    detail_ws = wb[detail_name]
    summary_ws = wb[summary_name]
    layout = parse_detail_layout(detail_ws, orientation)
    index = KeyIndex.build(detail_ws, layout, batch_size=batch_size)
    items = parse_summary_sheet(summary_ws, detail_name)
    return WorkbookBundle(
        path=path,
        detail_sheet=detail_name,
        summary_sheet=summary_name,
        orientation=layout.orientation,
        layout=layout,
        index=index,
        items=items,
        sheet_names=names,
    )
