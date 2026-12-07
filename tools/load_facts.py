#!/usr/bin/env python3
"""把本期事实 CSV 装入 SQLite 的 facts 表（换一批 facts 时使用）。

用法：
    python tools/load_facts.py facts.csv facts.db [--keep]

默认重建 facts 表（替换为新一批数据）；``--keep`` 表示在已有 facts 上追加
（不推荐，容易混入旧批次）。列名需为 plant,month,metric,value。
"""

from __future__ import annotations

import argparse
import os
import sys

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from app.core.facts import FactsError, load_facts_csv  # noqa: E402


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="装载事实 CSV 到 SQLite facts 表")
    parser.add_argument("csv_path", help="事实 CSV 路径（表头 plant,month,metric,value）")
    parser.add_argument("db_path", help="SQLite 数据库路径（不存在会创建）")
    parser.add_argument("--keep", action="store_true",
                        help="保留已有 facts 并追加（默认重建 facts）")
    args = parser.parse_args(argv)

    try:
        stats = load_facts_csv(
            args.csv_path, args.db_path, replace=not args.keep
        )
    except FactsError as exc:
        print(f"装载失败：{exc}", file=sys.stderr)
        return 2
    except FileNotFoundError as exc:
        print(f"找不到 CSV：{exc}", file=sys.stderr)
        return 2

    print(f"编码={stats.encoding}  数据行={stats.data_rows}  插入={stats.inserted}")
    print(f"空值行(已报)={stats.empty_values}  不同键={stats.distinct_keys}")
    print(f"全表重键数={stats.duplicate_keys}  重键多出行={stats.duplicate_extra_rows}")
    print(f"facts 已就绪：{stats.db_path}")
    print("下一步：python tools/run_sql.py "
          f"{args.db_path} 月报复算脚本.sql")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
