"""命令行核对入口，便于无浏览器环境试跑。

用法：
    python3 -I cli_compare.py 旧版.xlsx 新版.xlsx [--old-orient plant_rows|metric_rows]
                                                  [--new-orient ...] [--out-dir 目录]
"""

from __future__ import annotations

import argparse
import os
import sys

_PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
_VENDOR = os.path.join(_PROJECT_ROOT, "vendor")
if os.path.isdir(_VENDOR):  # 本地无虚拟环境时使用项目内依赖，-I 模式同样生效
    sys.path.insert(0, _VENDOR)
sys.path.insert(0, _PROJECT_ROOT)

from app.core.compare import compare_bundles, keys_for_web  # noqa: E402
from app.core.report import write_key_details_csv, write_summary_csv  # noqa: E402
from app.core.workbook import load_bundle  # noqa: E402

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="水务月报模板换位核对（CLI）")
    parser.add_argument("old_xlsx")
    parser.add_argument("new_xlsx")
    parser.add_argument("--old-orient", choices=["plant_rows", "metric_rows"], default=None)
    parser.add_argument("--new-orient", choices=["plant_rows", "metric_rows"], default=None)
    parser.add_argument("--out-dir", default=None)
    args = parser.parse_args(argv)

    old = load_bundle(args.old_xlsx, orientation=args.old_orient)
    new = load_bundle(args.new_xlsx, orientation=args.new_orient)
    print(f"旧版: 明细页={old.detail_sheet} 方向={old.orientation} "
          f"唯一键={len(old.index.key_to_id)} 空值格={old.index.blank_cells} "
          f"合计项={len(old.items)}")
    print(f"新版: 明细页={new.detail_sheet} 方向={new.orientation} "
          f"唯一键={len(new.index.key_to_id)} 空值格={new.index.blank_cells} "
          f"合计项={len(new.items)}")
    if old.index.duplicate_keys or new.index.duplicate_keys:
        print(f"重复键: 旧={len(old.index.duplicate_keys)} 新={len(new.index.duplicate_keys)}")

    report = compare_bundles(old, new)
    for warning in report.global_warnings:
        print("提示:", warning)
    print("-" * 72)
    for item in report.item_results:
        view = keys_for_web(item)
        print(f"[{item.status}] 编号 {item.number}: 引用格数 {item.old_count} -> {item.new_count}")
        for plant, month, metric in view["missing"]:
            print(f"    漏计: {plant} / {month} / {metric}")
        if item.missing_keys and view["missing_truncated"]:
            print(f"    ...漏计共 {len(item.missing_keys)} 条，详见 CSV")
        for plant, month, metric in view["extra"]:
            print(f"    多计: {plant} / {month} / {metric}")
        if item.extra_keys and view["extra_truncated"]:
            print(f"    ...多计共 {len(item.extra_keys)} 条，详见 CSV")
        for reason in item.review_reasons:
            print("    待复核:", reason)
    print("-" * 72)
    print("状态汇总:", report.summary)

    if args.out_dir:
        os.makedirs(args.out_dir, exist_ok=True)
        summary_path = os.path.join(args.out_dir, "核对概要.csv")
        keys_path = os.path.join(args.out_dir, "漏计多计明细键.csv")
        write_summary_csv(summary_path, report)
        write_key_details_csv(keys_path, report)
        print("CSV 已写出:", summary_path, "|", keys_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
