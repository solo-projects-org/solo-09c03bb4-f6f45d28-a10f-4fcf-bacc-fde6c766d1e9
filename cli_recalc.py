#!/usr/bin/env python3
"""无浏览器的月报复算入口：模板 XLSX + 事实 CSV -> SQL 脚本 + 逐项结果。

用法：
    python cli_recalc.py 月报模板.xlsx facts.csv --out-dir 输出目录 \
        [--orientation auto|plant_rows|metric_rows]

产物：
    月报复算脚本.sql   可下载/可脱离本工具与工作簿重跑的纯 SQL 脚本
    facts.db           装入本期事实的 SQLite 库（网页流程中位于任务目录）
    复算结果.csv       逐项 合计值/缺报键数/重键数
    明细键清单.csv     缺报/重键全量键

模板存在公式无法识别、引用越界、引用键不唯一等问题时，打印合计编号并以
退出码 3 结束，且不写出 SQL 脚本。
"""

from __future__ import annotations

import argparse
import os
import sys

_PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from app.core.facts import FactsError  # noqa: E402
from app.core.pipeline import TemplateValidationError, run_recalc  # noqa: E402
from app.core.template import TemplateLoadError  # noqa: E402


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="月报口径复算：生成并运行 SQL 脚本")
    parser.add_argument("template_xlsx")
    parser.add_argument("facts_csv")
    parser.add_argument("--out-dir", required=True)
    parser.add_argument("--orientation", choices=["auto", "plant_rows", "metric_rows"],
                        default="auto")
    args = parser.parse_args(argv)

    orientation = None if args.orientation == "auto" else args.orientation
    os.makedirs(args.out_dir, exist_ok=True)

    try:
        job = run_recalc(
            template_path=args.template_xlsx,
            facts_path=args.facts_csv,
            job_dir=args.out_dir,
            job_id=os.path.basename(os.path.abspath(args.out_dir)),
            orientation=orientation,
            template_name=os.path.basename(args.template_xlsx),
            facts_name=os.path.basename(args.facts_csv),
        )
    except TemplateValidationError as exc:
        print("模板校验未通过，已停止生成脚本：", file=sys.stderr)
        for issue in exc.issues:
            print(f"  [合计编号 {issue.number or '?'}] {issue.kind}: {issue.reason}",
                  file=sys.stderr)
        return 3
    except (TemplateLoadError, FactsError) as exc:
        print(f"失败：{exc}", file=sys.stderr)
        return 2

    print(f"模板: {job.template_name}（明细页 {job.plan.detail_sheet} / "
          f"合计页 {job.plan.summary_sheet} / 版面 {job.plan.orientation}）")
    print(f"合计项 {len(job.plan.items)}，内嵌预期键行 {job.plan.expected_key_rows}；"
          f"facts 行 {job.facts_stats.inserted}，空值行 {job.facts_stats.empty_values}，"
          f"全表重键 {job.facts_stats.duplicate_keys}")
    print("-" * 88)
    for row in job.results:
        value = "留空" if row["total_value"] is None else f"{row['total_value']:g}"
        print(
            f"编号 {row['item_no']:<4} {row['item_name'] or '':<16} "
            f"合计值={value:<12} 缺报={row['missing_keys']:<4} "
            f"重键={row['duplicate_keys']:<4}（多出行 {row['duplicate_rows']}） "
            f"状态={row['status']}"
        )
    print("-" * 88)
    print("SQL 脚本 :", job.script_path)
    print("SQLite 库:", job.db_path)
    print("结果 CSV :", job.result_csv_path)
    print("键清单   :", job.keys_csv_path)
    print("\n换一批 facts 后重跑（无需网页/工作簿）：")
    print(f"  python tools/load_facts.py 新facts.csv {job.db_path}")
    print(f"  python tools/run_sql.py {job.db_path} {job.script_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
