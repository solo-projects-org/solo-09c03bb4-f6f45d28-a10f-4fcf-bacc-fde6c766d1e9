"""测试用工作簿构造器：在临时目录生成两类版面的最小 XLSX。"""

from __future__ import annotations

from openpyxl import Workbook


def make_plant_rows_wb(path: str, *, detail: dict, plants, months, metrics,
                       summary_rows, detail_title="明细", summary_title="合计",
                       dup_extra=None, non_numeric_cell=None):
    """旧版：行=水厂；第1行月份横向合并，第2行指标。

    detail: {(plant, month, metric): value 或 None}
    summary_rows: [(编号, 公式 或 None), ...]
    dup_extra: 额外追加的重复水厂行（水厂号重复 -> 明细键不唯一）
    non_numeric_cell: (row, col, value) 直接写入一个文本数据格
    """
    wb = Workbook()
    ws = wb.active
    ws.title = detail_title
    ws.cell(1, 1, "水厂号")
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
    col = 2
    for month in months:
        start = col
        for metric in metrics:
            ws.cell(2, col, metric)
            col += 1
        ws.cell(1, start, month)
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=col - 1)
    rows = list(plants)
    if dup_extra:
        rows.extend(dup_extra)
    for r, plant in enumerate(rows, start=3):
        ws.cell(r, 1, plant)
        c = 2
        for month in months:
            for metric in metrics:
                ws.cell(r, c, detail.get((plant, month, metric)))
                c += 1
    if non_numeric_cell:
        r, c, value = non_numeric_cell
        ws.cell(r, c, value)

    summary = wb.create_sheet(summary_title)
    summary.append(["编号", "名称", "公式"])
    for row in summary_rows:
        # 兼容 (编号, 公式) 与 (编号, 名称, 公式) 两种写法
        if len(row) == 3:
            number, name, formula = row
        else:
            number, formula = row
            name = f"项{number}"
        summary.append([number, name, formula])
    wb.save(path)
    return wb


def make_metric_rows_wb(path: str, *, detail: dict, plants, months, metrics,
                        summary_rows, detail_title="明细", summary_title="合计",
                        non_numeric_cell=None):
    """新版：首行水厂号，首列月份（纵向合并），次列指标，第3列起数据。"""
    wb = Workbook()
    ws = wb.active
    ws.title = detail_title
    ws.cell(1, 1, "月份")
    ws.cell(1, 2, "指标")
    for c, plant in enumerate(plants, start=3):
        ws.cell(1, c, plant)
    pos = {}
    r = 2
    for month in months:
        first = r
        for metric in metrics:
            ws.cell(r, 1, month if metric == metrics[0] else None)
            ws.cell(r, 2, metric)
            pos[(metric, month)] = r
            r += 1
        ws.merge_cells(start_row=first, start_column=1, end_row=r - 1, end_column=1)
    for c, plant in enumerate(plants, start=3):
        for metric in metrics:
            for month in months:
                ws.cell(pos[(metric, month)], c, detail.get((plant, month, metric)))
    if non_numeric_cell:
        r, c, value = non_numeric_cell
        ws.cell(r, c, value)

    summary = wb.create_sheet(summary_title)
    summary.append(["编号", "名称", "公式"])
    for row in summary_rows:
        if len(row) == 3:
            number, name, formula = row
        else:
            number, formula = row
            name = f"项{number}"
        summary.append([number, name, formula])
    wb.save(path)
    return wb, pos
