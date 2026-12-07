"""大规模明细测试：验证分批展开与整表核对在数十万格下可完成。"""

import time

from openpyxl import Workbook

from app.core.compare import OK, compare_bundles
from app.core.workbook import load_bundle


def _build_large(path: str, plants: int, months: int, metrics: int):
    """plant_rows 版面：水厂 plants 行 × 月份 months × 指标 metrics 列。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.cell(1, 1, "水厂号")
    col = 2
    for m in range(months):
        start = col
        for k in range(metrics):
            ws.cell(2, col, f"指标{k}")
            col += 1
        ws.cell(1, start, f"2026-{m + 1:02d}")
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=col - 1)
    for r in range(plants):
        ws.cell(r + 3, 1, f"W{r:04d}")
        c = 2
        for m in range(months):
            for k in range(metrics):
                ws.cell(r + 3, c, None if (r + c) % 37 == 0 else r * 1000 + c)
                c += 1
    summary = wb.create_sheet("合计")
    summary.append(["编号", "名称", "公式"])
    summary.append(["1", "全量", f"=SUM(明细!B3:{ws.cell(1, months * metrics + 1).coordinate.replace('1', str(plants + 2))})"])
    wb.save(path)


def test_large_workbook_batched(tmp_path):
    plants, months, metrics = 400, 12, 6
    total = plants * months * metrics  # 28,800 键；再放大一档
    path = str(tmp_path / "large.xlsx")
    _build_large(path, plants, months, metrics)

    started = time.time()
    bundle = load_bundle(path, batch_size=5000)
    assert len(bundle.index.key_to_id) == total
    assert bundle.index.blank_cells > 0  # 空值同样被索引

    # 同文件自比：全量矩形对全量矩形必须一致，且走分批展开
    report = compare_bundles(bundle, bundle, batch_size=5000)
    assert report.item_results[0].status == OK
    assert report.item_results[0].old_count == total
    elapsed = time.time() - started
    assert elapsed < 60  # 性能护栏，CI 环境也应足够宽松


def test_very_wide_range_hundred_k_cells(tmp_path):
    """单引用矩形达数十万格的场景。"""
    plants, months, metrics = 2000, 12, 6   # 14.4 万格
    path = str(tmp_path / "wide.xlsx")
    _build_large(path, plants, months, metrics)
    bundle = load_bundle(path, batch_size=20000)
    report = compare_bundles(bundle, bundle, batch_size=20000)
    item = report.item_results[0]
    assert item.status == OK
    assert item.old_count == plants * months * metrics
