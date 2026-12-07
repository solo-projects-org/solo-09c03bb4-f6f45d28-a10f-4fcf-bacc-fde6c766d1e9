"""核对结果 CSV 导出：概要表 + 漏计/多计明细键全量清单。"""

from __future__ import annotations

import csv

from .compare import CompareReport, ItemResult

_HEADER = ["合计项编号", "状态", "旧版引用格数", "新版引用格数",
           "漏计数量", "多计数量", "待复核原因", "旧版公式", "新版公式"]
_KEY_HEADER = ["合计项编号", "差异类型", "水厂号", "月份", "指标"]


def write_summary_csv(path: str, report: CompareReport) -> None:
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(_HEADER)
        for item in report.item_results:
            writer.writerow([
                item.number,
                item.status,
                item.old_count,
                item.new_count,
                len(item.missing_keys),
                len(item.extra_keys),
                "；".join(item.review_reasons),
                item.old_formula or "",
                item.new_formula or "",
            ])


def write_key_details_csv(path: str, report: CompareReport,
                          batch_size: int = 10000) -> None:
    """全量漏计/多计明细键，按批写出，避免大结果集一次性占用内存。"""
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(_KEY_HEADER)
        for item in report.item_results:
            _write_batches(writer, item, item.missing_keys, "漏计", batch_size)
            _write_batches(writer, item, item.extra_keys, "多计", batch_size)


def _write_batches(writer, item: ItemResult, keys, kind: str, batch_size: int) -> None:
    start = 0
    while start < len(keys):
        for plant, month, metric in keys[start:start + batch_size]:
            writer.writerow([item.number, kind, plant, month, metric])
        start += batch_size
