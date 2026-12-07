"""SUM 矩形公式解析与合计页读取测试。"""

import pytest

from app.core.formula import RectRange, parse_summary_sheet, parse_sum_rect
from tests.builders import make_plant_rows_wb

DETAIL = {("W1", "2026-01", "供水量"): 1}


def _parse(formula, sheet="明细"):
    return parse_sum_rect(formula, sheet)


def test_plain_and_absolute_refs():
    rect = _parse("=SUM(明细!B3:B4)")
    assert rect == RectRange("明细", 3, 2, 4, 2)
    rect_abs = _parse("=SUM(明细!$B$3:$B$4)")
    assert rect_abs == rect
    single = _parse("=SUM(明细!E4)")
    assert single == RectRange("明细", 4, 5, 4, 5)
    # 反向书写的矩形会被归一化
    reversed_rect = _parse("=SUM(明细!B4:B3)")
    assert reversed_rect == rect


def test_quoted_sheet_name():
    rect = _parse("=SUM('月度 明细'!B3:B4)", sheet="月度 明细")
    assert rect.sheet == "月度 明细"
    rect_escape = _parse("=SUM('it''s'!A1)", sheet="it's")
    assert rect_escape.sheet == "it's"


def test_rejected_formulas():
    bad_cases = [
        "=A1+B2",                       # 非 SUM
        "=SUM(明细!B3:B4,明细!D3:D4)",  # 多参数
        "=SUM(明细!B:B)",               # 整列
        "=AVERAGE(明细!B3:B4)",         # 其它函数
        "=SUM(3, 4)",                   # 无工作表引用
        "=SUM(其它表!B3:B4)",           # 工作表不是明细页
        "明细!B3:B4",                   # 不是公式
        "=SUM(SUM(明细!B3:B4))",        # 嵌套函数
    ]
    for formula in bad_cases:
        with pytest.raises(ValueError):
            _parse(formula)


def test_parse_summary_sheet_rows(tmp_path):
    path = str(tmp_path / "s.xlsx")
    make_plant_rows_wb(
        tmp_path and path,
        detail=DETAIL, plants=["W1"], months=["2026-01"], metrics=["供水量"],
        summary_rows=[
            ("1", "=SUM(明细!B3:B4)"),
            ("2", "=SUM(明细!B3:B4,明细!D3:D4)"),  # 无法识别
            ("3", "=A1+1"),                          # 非 SUM
            ("4", None),                             # 无公式
        ],
    )
    from openpyxl import load_workbook
    ws = load_workbook(path)["合计"]
    items = parse_summary_sheet(ws, "明细")
    assert [i.number for i in items] == ["1", "2", "3", "4"]
    assert items[0].parsed == RectRange("明细", 3, 2, 4, 2)
    assert items[0].error is None
    assert items[1].error and "多个参数" in items[1].error
    assert items[2].error and "SUM" in items[2].error
    assert items[3].error and "未找到" in items[3].error
    # 表头行不应被当成合计项
    assert all(i.row >= 2 for i in items)


def test_rect_coords():
    rect = RectRange("明细", 1, 1, 2, 2)
    assert list(rect.coords()) == [(1, 1), (1, 2), (2, 1), (2, 2)]
    assert rect.cell_count == 4
