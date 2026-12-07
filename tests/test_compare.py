"""端到端核对引擎测试：换位一致、漏计、多计、缺项、重复键、越界、空值。

新版版面固定行号（见 builders.make_metric_rows_wb）：
行2=(供水量,1月) 行3=(供水量,2月) 行4=(售水量,1月) 行5=(售水量,2月)；
列 C=W1，列 D=W2。
"""

from app.core.compare import (
    BOTH,
    EXTRA,
    MISSING,
    OK,
    OLD_ONLY,
    REVIEW,
    compare_bundles,
)
from app.core.workbook import load_bundle
from tests.builders import make_metric_rows_wb, make_plant_rows_wb

PLANTS = ["W1", "W2"]
MONTHS = ["2026-01", "2026-02"]
METRICS = ["供水量", "售水量"]
DETAIL = {
    ("W1", "2026-01", "供水量"): 10,
    ("W1", "2026-01", "售水量"): 9,
    ("W1", "2026-02", "供水量"): 11,
    ("W1", "2026-02", "售水量"): None,    # 空值也算被引用
    ("W2", "2026-01", "供水量"): None,    # 空值
    ("W2", "2026-01", "售水量"): 19,
    ("W2", "2026-02", "供水量"): 21,
    ("W2", "2026-02", "售水量"): 18,
}

# 新版固定坐标（月优先：行2=1月供水 行3=1月售水 行4=2月供水 行5=2月售水）
G1, S1, G2, S2 = 2, 3, 4, 5
W1_COL, W2_COL = "C", "D"


def _bundles(tmp_path, old_rows, new_rows, **old_kw):
    old_path = str(tmp_path / "old.xlsx")
    new_path = str(tmp_path / "new.xlsx")
    make_plant_rows_wb(old_path, detail=DETAIL, plants=PLANTS,
                       months=MONTHS, metrics=METRICS,
                       summary_rows=old_rows, **old_kw)
    make_metric_rows_wb(new_path, detail=DETAIL, plants=PLANTS,
                        months=MONTHS, metrics=METRICS,
                        summary_rows=new_rows)
    return load_bundle(old_path), load_bundle(new_path)


def test_blank_cells_counted_and_transpose_equal(tmp_path):
    # 旧版项1：一月两厂供水量 B3:B4（含 W2 空值格）；新版同键集 C2:D2
    old, new = _bundles(
        tmp_path,
        [("1", "=SUM(明细!B3:B4)")],
        [("1", f"=SUM(明细!{W1_COL}{G1}:{W2_COL}{G1})")],
    )
    assert old.index.blank_cells == 2
    report = compare_bundles(old, new)
    assert report.summary[OK] == 1
    item = report.item_results[0]
    assert item.old_count == item.new_count == 2  # 空值格仍计入
    assert item.missing_keys == [] and item.extra_keys == []


def test_missing_key_flagged(tmp_path):
    # 新版只引 W1 一格 -> 漏 W2 一月供水量（空值格，验证空值漏计也能发现）
    old, new = _bundles(
        tmp_path,
        [("1", "=SUM(明细!B3:B4)")],
        [("1", f"=SUM(明细!{W1_COL}{G1})")],
    )
    item = compare_bundles(old, new).item_results[0]
    assert item.status == MISSING
    assert item.missing_keys == [("W2", "2026-01", "供水量")]
    assert item.extra_keys == []


def test_extra_key_flagged(tmp_path):
    old, new = _bundles(
        tmp_path,
        [("1", "=SUM(明细!B3)")],  # 只 W1 一月供水量
        [("1", f"=SUM(明细!{W1_COL}{G1}:{W2_COL}{G1})")],
    )
    item = compare_bundles(old, new).item_results[0]
    assert item.status == EXTRA
    assert item.extra_keys == [("W2", "2026-01", "供水量")]


def test_both_missing_and_extra(tmp_path):
    # 旧版 W1 一月供水+售水（B3:C3）；新版取 W2 一月供水+售水（D2:D3，连续矩形）
    old, new = _bundles(
        tmp_path,
        [("1", "=SUM(明细!B3:C3)")],
        [("1", f"=SUM(明细!{W2_COL}{G1}:{W2_COL}{S1})")],
    )
    item = compare_bundles(old, new).item_results[0]
    assert item.status == BOTH
    assert item.missing_keys == [("W1", "2026-01", "供水量"),
                                 ("W1", "2026-01", "售水量")]
    assert item.extra_keys == [("W2", "2026-01", "供水量"),
                               ("W2", "2026-01", "售水量")]

def test_missing_summary_item(tmp_path):
    old, new = _bundles(
        tmp_path,
        [("1", "=SUM(明细!B3:B4)"), ("2", "=SUM(明细!B3)")],
        [("1", f"=SUM(明细!{W1_COL}{G1}:{W2_COL}{G1})")],  # 新版缺编号2
    )
    report = compare_bundles(old, new)
    by_number = {i.number: i for i in report.item_results}
    assert by_number["2"].status == OLD_ONLY
    assert "缺少" in by_number["2"].review_reasons[0]


def test_unrecognized_formula_is_review(tmp_path):
    old, new = _bundles(
        tmp_path,
        [("1", "=SUM(明细!B3:B4)")],
        [("1", f"=SUM(明细!{W1_COL}{G1}),SUM(明细!{W2_COL}{G1})")],
    )
    item = compare_bundles(old, new).item_results[0]
    assert item.status == REVIEW
    assert any("无法识别" in r for r in item.review_reasons)


def test_duplicate_keys_trigger_review(tmp_path):
    # 旧版追加一行重复水厂号 W1 -> 明细键不唯一
    old, new = _bundles(
        tmp_path,
        [("1", "=SUM(明细!B3:B5)")],
        [("1", f"=SUM(明细!{W1_COL}{G1}:{W2_COL}{G1})")],
        dup_extra=["W1"],
    )
    assert ("W1", "2026-01", "供水量") in old.index.duplicate_keys
    report = compare_bundles(old, new)
    assert any("不唯一" in w for w in report.global_warnings)
    assert report.item_results[0].status == REVIEW


def test_out_of_label_range_is_review(tmp_path):
    # 引用到表头行（第1行），不在明细标签区域内
    old, new = _bundles(
        tmp_path,
        [("1", "=SUM(明细!B1:B4)")],
        [("1", f"=SUM(明细!{W1_COL}{G1}:{W2_COL}{G1})")],
    )
    item = compare_bundles(old, new).item_results[0]
    assert item.status == REVIEW
    assert any("标签区域之外" in r for r in item.review_reasons)


def test_non_numeric_warning_only(tmp_path):
    old, new = _bundles(
        tmp_path,
        [("1", "=SUM(明细!B3:B4)")],
        [("1", f"=SUM(明细!{W1_COL}{G1}:{W2_COL}{G1})")],
        non_numeric_cell=(3, 2, "异常文本"),
    )
    assert len(old.index.non_numeric) == 1
    report = compare_bundles(old, new)
    assert report.item_results[0].status == OK  # 不影响引用核对
    assert any("非数值" in w for w in report.global_warnings)


def test_sheet_auto_pick_and_explicit_names(tmp_path):
    old, new = _bundles(tmp_path,
                        [("1", "=SUM(明细!B3)")],
                        [("1", f"=SUM(明细!{W1_COL}{G1})")])
    assert old.detail_sheet == "明细" and old.summary_sheet == "合计"
    bundle = load_bundle(new.path, detail_sheet="明细", summary_sheet="合计")
    assert bundle.summary_sheet == "合计"
