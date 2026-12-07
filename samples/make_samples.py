"""生成演示用样例 XLSX（本脚本由项目方编写，生成文件输出到独立目录）。

生成三份文件到 samples/generated/：
* old_report.xlsx      —— 旧版，水厂在行
* new_transposed_ok.xlsx —— 新版，行列正确换位
* new_transposed_missing.xlsx —— 新版，含漏计/多计/缺项/公式无法识别
"""

from __future__ import annotations

import os
import sys

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

PLANTS = ["W001", "W002"]
MONTHS = ["2026-01", "2026-02"]
METRICS = ["供水量", "售水量"]

# 旧版明细数据（行=水厂，列=月份合并表头+指标）；None 代表留空，空值也算被引用
OLD_DETAIL = {
    ("W001", "2026-01", "供水量"): 100,
    ("W001", "2026-01", "售水量"): 90,
    ("W001", "2026-02", "供水量"): 110,
    ("W001", "2026-02", "售水量"): 95,
    ("W002", "2026-01", "供水量"): None,   # 留空单元格
    ("W002", "2026-01", "售水量"): 40,
    ("W002", "2026-02", "供水量"): 60,
    ("W002", "2026-02", "售水量"): 45,
}


def build_old(path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    # 两行表头：月份横向合并
    ws.cell(1, 1, "水厂号")
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
    col = 2
    month_cols: dict[str, tuple[int, int]] = {}
    for month in MONTHS:
        start = col
        for metric in METRICS:
            ws.cell(2, col, metric)
            col += 1
        end = col - 1
        ws.cell(1, start, month)
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        month_cols[month] = (start, end)
    for r, plant in enumerate(PLANTS, start=3):
        ws.cell(r, 1, plant)
        c = 2
        for month in MONTHS:
            for metric in METRICS:
                ws.cell(r, c, OLD_DETAIL[(plant, month, metric)])
                c += 1

    summary = wb.create_sheet("合计")
    summary.append(["编号", "合计项名称", "公式"])
    # 旧版四个合计项均为规范的单参数 SUM 单矩形引用：
    # 明细列：B=1月供水量 C=1月售水量 D=2月供水量 E=2月售水量；行 3=W001 4=W002
    summary.append(["1", "一月两厂供水量", "=SUM(明细!B3:B4)"])
    summary.append(["2", "W001全部四项", "=SUM(明细!B3:E3)"])
    summary.append(["3", "两厂两月供售水总量", "=SUM(明细!B3:E4)"])
    summary.append(["4", "W002二月售水量", "=SUM(明细!E4)"])
    wb.save(path)


def _new_detail_sheet(wb: Workbook, detail: dict, title: str = "明细"):
    """新版明细（行列换位）：首行水厂号，首列月份（可纵向合并），次列指标，
    第 3 列起每个水厂一列数据。"""
    ws = wb.active
    ws.title = title
    ws.cell(1, 1, "月份")
    ws.cell(1, 2, "指标")
    for c, plant in enumerate(PLANTS, start=3):
        ws.cell(1, c, plant)
    r = 2
    row_pos: dict[tuple[str, str], int] = {}
    for month in MONTHS:
        first_row = r
        for metric in METRICS:
            ws.cell(r, 1, month if metric == METRICS[0] else None)
            ws.cell(r, 2, metric)
            row_pos[(metric, month)] = r
            r += 1
        # 月份纵向合并（横向月份合并换位后的形态）
        ws.merge_cells(start_row=first_row, start_column=1,
                       end_row=r - 1, end_column=1)
    for c, plant in enumerate(PLANTS, start=3):
        for metric in METRICS:
            for month in MONTHS:
                ws.cell(row_pos[(metric, month)], c,
                        detail.get((plant, month, metric)))
    return ws, row_pos


def build_new_ok(path: str) -> None:
    wb = Workbook()
    _, pos = _new_detail_sheet(wb, OLD_DETAIL)
    # 新版列：C=W001, D=W002；行：2=(供水量,1月) 3=(供水量,2月) 4=(售水量,1月) 5=(售水量,2月)
    summary = wb.create_sheet("合计")
    summary.append(["编号", "合计项名称", "公式"])
    summary.append(["1", "一月两厂供水量", f"=SUM(明细!C{pos[('供水量','2026-01')]}:D{pos[('供水量','2026-01')]})"])
    summary.append(["2", "W001全部四项",
                    f"=SUM(明细!C{pos[('供水量','2026-01')]}:C{pos[('售水量','2026-02')]})"])
    summary.append(["3", "两厂两月供售水总量",
                    f"=SUM(明细!C{pos[('供水量','2026-01')]}:D{pos[('售水量','2026-02')]})"])
    summary.append(["4", "W002二月售水量", f"=SUM(明细!D{pos[('售水量','2026-02')]})"])
    wb.save(path)


def build_new_missing(path: str) -> None:
    wb = Workbook()
    _, pos = _new_detail_sheet(wb, OLD_DETAIL)
    summary = wb.create_sheet("合计")
    summary.append(["编号", "合计项名称", "公式"])
    r_g1, r_g2 = pos[("供水量", "2026-01")], pos[("供水量", "2026-02")]
    r_s2 = pos[("售水量", "2026-02")]
    # 项1：只引 W001 一月供水量 -> 漏计 W002 一月供水量（且该格为空，验证空值也算引用）
    summary.append(["1", "一月两厂供水量（漏W002）", f"=SUM(明细!C{r_g1})"])
    # 项2：旧版是 W001 全部四项（C列4行），新版范围拉成两行两列 -> 漏 W001 售水2键、多 W002 供水2键
    summary.append(["2", "W001全部四项（范围错位）", f"=SUM(明细!C{r_g1}:D{r_g2})"])
    # 项3：多参数 SUM，无法识别 -> 待复核
    summary.append(["3", "两厂两月供售水总量（公式不规范）",
                    f"=SUM(明细!C{r_g1}:D{r_g2}),SUM(明细!C{pos[('售水量','2026-01')]}:D{r_s2})"])
    # 项4 整个缺失 -> 新版缺项
    wb.save(path)


def main() -> int:
    out_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "generated")
    os.makedirs(out_dir, exist_ok=True)
    build_old(os.path.join(out_dir, "old_report.xlsx"))
    build_new_ok(os.path.join(out_dir, "new_transposed_ok.xlsx"))
    build_new_missing(os.path.join(out_dir, "new_transposed_missing.xlsx"))
    for name in sorted(os.listdir(out_dir)):
        print("generated:", os.path.join(out_dir, name))
    return 0


if __name__ == "__main__":
    sys.exit(main())
