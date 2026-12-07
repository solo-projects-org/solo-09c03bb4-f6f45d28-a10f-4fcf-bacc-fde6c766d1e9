"""大规模测试：单项引用 10 万格、多个合计项共用同一大片矩形。

验证模板展开、SQL 脚本体积/批处理、SQLite 集合式复算在十万级键下可完成，
且网页执行的脚本文件本身就是落盘的 recalc.sql。
"""

from __future__ import annotations

import csv
import time

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from app.core.pipeline import run_recalc

PLANTS = 500
MONTHS = 10
METRICS = 20
CELLS_PER_ITEM = PLANTS * MONTHS * METRICS  # 100,000


def _build_large_template(path: str, item_numbers: list[str]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.cell(1, 1, "水厂号")
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)

    col = 2
    for m in range(MONTHS):
        start = col
        month = f"2026-{m + 1:02d}"
        for k in range(METRICS):
            ws.cell(2, col, f"指标{k}")
            col += 1
        ws.cell(1, start, month)
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=col - 1)

    for r in range(PLANTS):
        ws.cell(r + 3, 1, f"W{r:04d}")
        # 模板数据格留空也没关系：预期键只来自表头/首列标签

    last_col = col - 1
    last_col_letter = get_column_letter(last_col)
    last_row = PLANTS + 2

    summary = wb.create_sheet("合计")
    summary.append(["编号", "合计项名称", "公式"])
    for number in item_numbers:
        summary.append([
            number, f"全量{number}",
            f"=SUM(明细!B3:{last_col_letter}{last_row})",
        ])
    wb.save(path)


def _write_large_facts(path: str) -> None:
    with open(path, "w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(["plant", "month", "metric", "value"])
        for p in range(PLANTS):
            plant = f"W{p:04d}"
            for m in range(MONTHS):
                month = f"2026-{m + 1:02d}"
                for k in range(METRICS):
                    writer.writerow([plant, month, f"指标{k}", 1])


def test_single_item_hundred_k_cells(tmp_path):
    xlsx = tmp_path / "large.xlsx"
    csv_path = tmp_path / "facts.csv"
    _build_large_template(str(xlsx), ["1"])
    _write_large_facts(str(csv_path))

    started = time.time()
    job = run_recalc(
        template_path=str(xlsx), facts_path=str(csv_path),
        job_dir=str(tmp_path / "job"),
    )
    elapsed = time.time() - started

    row = job.results[0]
    assert row["expected_keys"] == CELLS_PER_ITEM
    assert row["missing_keys"] == 0
    assert row["duplicate_keys"] == 0
    assert row["total_value"] == float(CELLS_PER_ITEM)  # 每键值 1
    assert row["status"] == "可出数"
    assert job.plan.expected_key_rows == CELLS_PER_ITEM
    script_size = (tmp_path / "job" / "recalc.sql").stat().st_size
    assert script_size > 3_000_000  # 十万行键字面量，脚本确为全量内嵌
    assert elapsed < 180, f"十万格复算耗时过长: {elapsed:.1f}s"


def test_multiple_items_share_large_range(tmp_path):
    xlsx = tmp_path / "shared.xlsx"
    csv_path = tmp_path / "facts.csv"
    _build_large_template(str(xlsx), ["1", "2", "3"])  # 三项共用同一片 10 万格
    _write_large_facts(str(csv_path))

    job = run_recalc(
        template_path=str(xlsx), facts_path=str(csv_path),
        job_dir=str(tmp_path / "job"),
    )
    assert len(job.results) == 3
    assert job.plan.expected_key_rows == CELLS_PER_ITEM * 3
    for row in job.results:
        assert row["expected_keys"] == CELLS_PER_ITEM
        assert row["missing_keys"] == 0
        assert row["duplicate_keys"] == 0
        assert row["total_value"] == float(CELLS_PER_ITEM)
