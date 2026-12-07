"""运行生成的复算 SQL 并读取结果、导出 CSV。

网页与 CLI 都通过这里执行**同一份** ``recalc.sql``（即下载给用户的脚本），
保证“网页直接运行这份脚本”不是另写一套 Python 计算口径。
"""

from __future__ import annotations

import csv
import sqlite3
from pathlib import Path

RESULT_COLUMNS = [
    ("seq", "顺序"),
    ("item_no", "合计编号"),
    ("item_name", "合计项名称"),
    ("expected_keys", "预期键数"),
    ("reported_keys", "已报键数"),
    ("missing_keys", "缺报键数"),
    ("duplicate_keys", "重键数"),
    ("duplicate_rows", "重键多出行数"),
    ("total_value", "合计值"),
    ("status", "状态"),
]


def execute_script_text(db_path: str, sql_text: str) -> list[dict]:
    """在 ``db_path`` 上执行脚本原文，返回 recalc_result 全部行（按 seq 排序）。"""
    conn = sqlite3.connect(db_path)
    try:
        conn.row_factory = sqlite3.Row
        conn.executescript(sql_text)
        conn.commit()
        rows = conn.execute(
            "SELECT * FROM recalc_result ORDER BY seq"
        ).fetchall()
        return [dict(row) for row in rows]
    finally:
        conn.close()


def execute_script_file(db_path: str, sql_path: str) -> list[dict]:
    sql_text = Path(sql_path).read_text(encoding="utf-8")
    return execute_script_text(db_path, sql_text)


def fetch_key_details(db_path: str) -> dict[str, dict[str, list[dict]]]:
    """读取每个合计项的缺报键与重键明细（页面样例 + 全量 CSV 用）。

    返回 ``{item_no: {"missing": [{plant,month,metric}],
                      "duplicate": [{plant,month,metric,row_count}]}}``，
    顺序与脚本内 expected_keys 的展开顺序一致。
    """
    conn = sqlite3.connect(db_path)
    try:
        conn.row_factory = sqlite3.Row
        missing_rows = conn.execute(
            """
            SELECT e.item_no AS item_no, e.plant AS plant,
                   e.month AS month, e.metric AS metric
            FROM expected_keys e
            LEFT JOIN fact_key_counts c
              ON c.plant = e.plant AND c.month = e.month AND c.metric = e.metric
            WHERE c.row_count IS NULL
            ORDER BY e.item_no, e.seq
            """
        ).fetchall()
        dup_rows = conn.execute(
            """
            SELECT e.item_no AS item_no, e.plant AS plant,
                   e.month AS month, e.metric AS metric,
                   c.row_count AS row_count
            FROM expected_keys e
            JOIN fact_key_counts c
              ON c.plant = e.plant AND c.month = e.month AND c.metric = e.metric
            WHERE c.row_count > 1
            ORDER BY e.item_no, e.seq
            """
        ).fetchall()
    finally:
        conn.close()

    details: dict[str, dict[str, list[dict]]] = {}
    for row in missing_rows:
        bucket = details.setdefault(row["item_no"], {"missing": [], "duplicate": []})
        bucket["missing"].append(
            {"plant": row["plant"], "month": row["month"], "metric": row["metric"]}
        )
    for row in dup_rows:
        bucket = details.setdefault(row["item_no"], {"missing": [], "duplicate": []})
        bucket["duplicate"].append(
            {
                "plant": row["plant"],
                "month": row["month"],
                "metric": row["metric"],
                "row_count": row["row_count"],
            }
        )
    return details


def write_result_csv(path: str, results: list[dict]) -> None:
    """逐项复算结果 CSV（utf-8-sig，Excel 直接打开）。"""
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow([label for _, label in RESULT_COLUMNS])
        for row in results:
            writer.writerow([row.get(key) for key, _ in RESULT_COLUMNS])


def write_key_details_csv(path: str, details: dict[str, dict[str, list[dict]]]) -> None:
    """缺报/重键全量明细键 CSV。"""
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(["合计编号", "类型", "水厂", "月份", "指标", "facts行数"])
        for item_no in sorted(details):
            bucket = details[item_no]
            for key in bucket["missing"]:
                writer.writerow([
                    item_no, "缺报", key["plant"], key["month"], key["metric"], "",
                ])
            for key in bucket["duplicate"]:
                writer.writerow([
                    item_no, "重键", key["plant"], key["month"], key["metric"],
                    key["row_count"],
                ])
