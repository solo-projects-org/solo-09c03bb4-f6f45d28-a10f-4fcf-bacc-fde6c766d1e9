"""表头解析、合并单元格、版面自动识别与分批逻辑测试。"""

import datetime as dt

import pytest

from app.core.layout import (
    METRIC_ROWS,
    PLANT_ROWS,
    detect_orientation,
    iter_batches,
    normalize_label,
    parse_detail_layout,
)
from tests.builders import make_metric_rows_wb, make_plant_rows_wb

PLANTS = ["W1", "W2"]
MONTHS = ["2026-01", "2026-02"]
METRICS = ["供水量", "售水量"]
DETAIL = {
    ("W1", "2026-01", "供水量"): 10,
    ("W1", "2026-01", "售水量"): 9,
    ("W1", "2026-02", "供水量"): 11,
    ("W1", "2026-02", "售水量"): None,   # 留空
    ("W2", "2026-01", "供水量"): 20,
    ("W2", "2026-01", "售水量"): 19,
    ("W2", "2026-02", "供水量"): 21,
    ("W2", "2026-02", "售水量"): 18,
}


def test_plant_rows_merged_headers(tmp_path):
    path = str(tmp_path / "old.xlsx")
    make_plant_rows_wb(path, detail=DETAIL, plants=PLANTS,
                       months=MONTHS, metrics=METRICS, summary_rows=[("1", "=SUM(明细!B3:B4)")])
    from openpyxl import load_workbook
    ws = load_workbook(path)["明细"]

    assert detect_orientation(ws) == PLANT_ROWS
    layout = parse_detail_layout(ws)
    assert layout.orientation == PLANT_ROWS
    # 2 水厂 × 2 月 × 2 指标 = 8 个数据格
    assert len(layout.data_cells) == 8
    # 合并的月份表头铺到了两个指标列
    assert layout.month_label[(3, 2)] == "2026-01"
    assert layout.month_label[(3, 3)] == "2026-01"
    assert layout.month_label[(3, 4)] == "2026-02"
    assert layout.metric_label[(3, 4)] == "供水量"
    assert layout.plant_label[(4, 5)] == "W2"
    assert layout.key(3, 2) == ("W1", "2026-01", "供水量")


def test_metric_rows_merged_headers_and_detect(tmp_path):
    path = str(tmp_path / "new.xlsx")
    make_metric_rows_wb(path, detail=DETAIL, plants=PLANTS,
                        months=MONTHS, metrics=METRICS,
                        summary_rows=[("1", "=SUM(明细!C2:D2)")])
    from openpyxl import load_workbook
    ws = load_workbook(path)["明细"]

    assert detect_orientation(ws) == METRIC_ROWS
    layout = parse_detail_layout(ws)
    assert len(layout.data_cells) == 8
    # 月份纵向合并铺到两行；首行水厂号表头
    assert layout.month_label[(2, 3)] == "2026-01"
    assert layout.month_label[(3, 3)] == "2026-01"
    assert layout.plant_label[(5, 4)] == "W2"
    assert layout.key(2, 3) == ("W1", "2026-01", "供水量")
    assert layout.key(5, 4) == ("W2", "2026-02", "售水量")


def test_normalize_label_date_and_text():
    assert normalize_label(dt.datetime(2026, 1, 5)) == "2026-01"
    assert normalize_label(dt.date(2026, 2, 1)) == "2026-02"
    assert normalize_label(" 供水量 ") == "供水量"
    assert normalize_label(None) == ""
    assert normalize_label(1001) == "1001"


def test_iter_batches():
    batches = list(iter_batches(range(10), 3))
    assert [len(b) for b in batches] == [3, 3, 3, 1]
    assert [x for b in batches for x in b] == list(range(10))
    with pytest.raises(ValueError):
        list(iter_batches([1], 0))
