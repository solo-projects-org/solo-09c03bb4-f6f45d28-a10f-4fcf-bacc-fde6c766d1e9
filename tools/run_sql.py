#!/usr/bin/env python3
"""在 SQLite 库上运行生成的月报复算 SQL 脚本并打印逐项结果。

这是没有 sqlite3 CLI 时的等价入口；脚本本身是纯 SQL，也可以直接：
    sqlite3 -header -column facts.db < 月报复算脚本.sql

用法：
    python tools/run_sql.py facts.db recalc.sql [--csv 结果.csv]
"""

from __future__ import annotations

import argparse
import os
import sys

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from app.core.recalc import RESULT_COLUMNS, execute_script_file, write_result_csv  # noqa: E402


def _print_table(rows: list[dict]) -> None:
    headers = [label for _, label in RESULT_COLUMNS]
    keys = [key for key, _ in RESULT_COLUMNS]
    str_rows = []
    widths = [len(h) for h in headers]
    for row in rows:
        values = []
        for key in keys:
            value = row.get(key)
            if value is None:
                text = "NULL" if key == "total_value" else ""
            elif key == "total_value":
                text = f"{float(value):g}"
            else:
                text = str(value)
            values.append(text)
        str_rows.append(values)
        for i, text in enumerate(values):
            widths[i] = max(widths[i], len(text))

    def line(values: list[str]) -> str:
        return "  ".join(v.ljust(widths[i]) for i, v in enumerate(values)).rstrip()

    print(line(headers))
    print("  ".join("-" * w for w in widths))
    for values in str_rows:
        print(line(values))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="运行月报复算 SQL 脚本")
    parser.add_argument("db_path")
    parser.add_argument("sql_path")
    parser.add_argument("--csv", dest="csv_out", default=None,
                        help="可选：把 recalc_result 导出为 CSV")
    args = parser.parse_args(argv)

    if not os.path.isfile(args.sql_path):
        print(f"找不到脚本：{args.sql_path}", file=sys.stderr)
        return 2
    if not os.path.isfile(args.db_path):
        print(f"找不到数据库：{args.db_path}（请先用 tools/load_facts.py 装载 CSV）",
              file=sys.stderr)
        return 2

    results = execute_script_file(args.db_path, args.sql_path)
    if not results:
        print("脚本执行成功，但 recalc_result 没有结果行（模板是否没有合计项？）")
    else:
        _print_table(results)
    if args.csv_out:
        write_result_csv(args.csv_out, results)
        print(f"结果 CSV 已写出：{args.csv_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
