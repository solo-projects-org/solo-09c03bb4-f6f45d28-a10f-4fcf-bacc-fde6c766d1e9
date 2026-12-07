"""生成月报复算演示样例（本项目自带脚本，输出到 samples/generated/recalc/）。

产物：
* monthly_report_ok.xlsx         水厂在行(plant_rows)规范模板，6 个合计项，含空值键
* monthly_report_metric_rows.xlsx 行列换位(metric_rows)模板，键集合相同
* monthly_report_bad_formula.xlsx 含无法识别公式（编号 9，多参数 SUM）
* monthly_report_oob.xlsx         含引用越界（编号 8，矩形拉到 B99）
* monthly_report_dup_key.xlsx    含引用键不唯一（编号 7，重复水厂行被矩形覆盖）
* facts_clean.csv                 齐报无重键（含两个空值，其中单项全空 -> 合计 0）
* facts_issues.csv                缺报 + 重键 + 范围外键，用于看“相应项留空、其余出数”
"""

from __future__ import annotations

import csv
import os
import sys

from openpyxl import Workbook

PLANTS = ["W001", "W002"]
MONTHS = ["2026-01", "2026-02"]
METRICS = ["供水量", "售水量"]

# 规范明细值；None = 模板/事实中留空
DETAIL = {
    ("W001", "2026-01", "供水量"): 100,
    ("W001", "2026-01", "售水量"): 90,
    ("W001", "2026-02", "供水量"): 110,
    ("W001", "2026-02", "售水量"): 95,
    ("W002", "2026-01", "供水量"): None,
    ("W002", "2026-01", "售水量"): 40,
    ("W002", "2026-02", "供水量"): None,
    ("W002", "2026-02", "售水量"): 45,
}

# 6 个合计项（plant_rows 坐标：B=1月供水 C=1月售水 D=2月供水 E=2月售水；
# 第 3 行 W001，第 4 行 W002）
SUMMARY_ROWS = [
    ("1", "一月两厂供水量", "=SUM(明细!B3:B4)"),
    ("2", "W001全部四项", "=SUM(明细!B3:E3)"),
    ("3", "两厂两月供售水总量", "=SUM(明细!B3:E4)"),
    ("4", "W002二月售水量", "=SUM(明细!E4)"),
    ("5", "W002二月供水量(全空演示)", "=SUM(明细!D4)"),
    ("6", "W001一月售水量", "=SUM(明细!C3)"),
]


def build_plant_rows_detail(wb: Workbook, *, extra_plant_rows: list | None = None):
    ws = wb.active
    ws.title = "明细"
    ws.cell(1, 1, "水厂号")
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
    col = 2
    for month in MONTHS:
        start = col
        for metric in METRICS:
            ws.cell(2, col, metric)
            col += 1
        ws.cell(1, start, month)
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=col - 1)
    rows = list(PLANTS) + (extra_plant_rows or [])
    for r, plant in enumerate(rows, start=3):
        ws.cell(r, 1, plant)
        c = 2
        for month in MONTHS:
            for metric in METRICS:
                ws.cell(r, c, DETAIL.get((plant, month, metric)))
                c += 1
    return ws


def add_summary(wb: Workbook, rows: list[tuple[str, str, str | None]]):
    summary = wb.create_sheet("合计")
    summary.append(["编号", "合计项名称", "公式"])
    for number, name, formula in rows:
        summary.append([number, name, formula])
    return summary


def build_ok(path: str) -> None:
    wb = Workbook()
    build_plant_rows_detail(wb)
    add_summary(wb, SUMMARY_ROWS)
    wb.save(path)


def build_metric_rows(path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.cell(1, 1, "月份")
    ws.cell(1, 2, "指标")
    for c, plant in enumerate(PLANTS, start=3):
        ws.cell(1, c, plant)
    pos: dict[tuple[str, str], int] = {}
    r = 2
    for month in MONTHS:
        first = r
        for metric in METRICS:
            ws.cell(r, 1, month if metric == METRICS[0] else None)
            ws.cell(r, 2, metric)
            pos[(metric, month)] = r
            r += 1
        ws.merge_cells(start_row=first, start_column=1, end_row=r - 1, end_column=1)
    for c, plant in enumerate(PLANTS, start=3):
        for metric in METRICS:
            for month in MONTHS:
                ws.cell(pos[(metric, month)], c, DETAIL.get((plant, month, metric)))

    g1 = pos[("供水量", "2026-01")]
    s1 = pos[("售水量", "2026-01")]
    g2 = pos[("供水量", "2026-02")]
    s2 = pos[("售水量", "2026-02")]
    # 列 C=W001 D=W002；行位由上面的排列决定
    rows = [
        ("1", "一月两厂供水量", f"=SUM(明细!C{g1}:D{g1})"),
        ("2", "W001全部四项", f"=SUM(明细!C{g1}:C{s2})"),
        ("3", "两厂两月供售水总量", f"=SUM(明细!C{g1}:D{s2})"),
        ("4", "W002二月售水量", f"=SUM(明细!D{s2})"),
        ("5", "W002二月供水量(全空演示)", f"=SUM(明细!D{g2})"),
        ("6", "W001一月售水量", f"=SUM(明细!C{s1})"),
    ]
    add_summary(wb, rows)
    wb.save(path)


def build_bad_formula(path: str) -> None:
    wb = Workbook()
    build_plant_rows_detail(wb)
    rows = list(SUMMARY_ROWS)
    rows.append(("9", "多参数SUM(应拒绝)",
                 "=SUM(明细!B3:B4,明细!C3:C4)"))
    add_summary(wb, rows)
    wb.save(path)


def build_oob(path: str) -> None:
    wb = Workbook()
    build_plant_rows_detail(wb)
    rows = list(SUMMARY_ROWS)
    rows.append(("8", "矩形拉到表外(应拒绝)", "=SUM(明细!B3:B99)"))
    add_summary(wb, rows)
    wb.save(path)


def build_dup_key(path: str) -> None:
    wb = Workbook()
    # 追加一行重复的 W001（第 5 行），其 B5 与 B3 同键
    build_plant_rows_detail(wb, extra_plant_rows=["W001"])
    rows = list(SUMMARY_ROWS)
    rows.append(("7", "覆盖重复水厂行(键不唯一)", "=SUM(明细!B3:B5)"))
    add_summary(wb, rows)
    wb.save(path)


def write_facts_csv(path: str, *, mode: str) -> None:
    """mode=clean：8 个预期键齐报；mode=issues：缺 E4、重 C3、额外范围外键。"""
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(["plant", "month", "metric", "value"])
        for (plant, month, metric), value in DETAIL.items():
            if mode == "issues" and (plant, month, metric) == ("W002", "2026-02", "售水量"):
                continue  # 缺报键（编号 4、3 受影响）
            writer.writerow([plant, month, metric, "" if value is None else value])
        if mode == "issues":
            # 重键：W001 一月售水量出现第二行（编号 2/3/6 受影响）
            writer.writerow(["W001", "2026-01", "售水量", 10])
            # 范围外事实键，任何合计项都不应计入
            writer.writerow(["W999", "2026-01", "供水量", 9999])


def main() -> int:
    out_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "generated", "recalc")
    os.makedirs(out_dir, exist_ok=True)
    outputs = [
        ("monthly_report_ok.xlsx", build_ok),
        ("monthly_report_metric_rows.xlsx", build_metric_rows),
        ("monthly_report_bad_formula.xlsx", build_bad_formula),
        ("monthly_report_oob.xlsx", build_oob),
        ("monthly_report_dup_key.xlsx", build_dup_key),
    ]
    for name, builder in outputs:
        path = os.path.join(out_dir, name)
        builder(path)
        print("generated:", path)
    write_facts_csv(os.path.join(out_dir, "facts_clean.csv"), mode="clean")
    write_facts_csv(os.path.join(out_dir, "facts_issues.csv"), mode="issues")
    print("generated:", os.path.join(out_dir, "facts_clean.csv"))
    print("generated:", os.path.join(out_dir, "facts_issues.csv"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
