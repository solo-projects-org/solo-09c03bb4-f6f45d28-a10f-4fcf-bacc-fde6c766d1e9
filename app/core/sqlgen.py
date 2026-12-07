"""把 :class:`~app.core.template.TemplatePlan` 编成可下载、可独立重跑的 SQLite 脚本。

脚本是**纯 SQL**（不含 sqlite3 点命令），因此三种方式都能运行同一份文件：

* 网页：Python ``sqlite3.Connection.executescript`` 直接执行脚本原文；
* 命令行：``sqlite3 -header -column facts.db < 月报复算.sql``；
* 辅助入口：``python tools/run_sql.py facts.db 月报复算.sql``。

脚本只依赖已存在（或由本脚本兜底建表）的 ``facts(plant, month, metric, value)``，
预期明细键以 ``expected_keys`` 表内嵌，派生结果写入 ``recalc_result`` 并在末尾
SELECT 打印。换一批 facts 后只需重新装载 CSV 再跑本脚本，不需要网页或 XLSX。

口径（与需求逐条对应）：

* 缺报键：预期键在 facts 中没有任何行（value 为空也算已报）；
* 重键：预期键在 facts 中出现多于一行；``duplicate_keys`` 按“被重的预期键个数”计，
  ``duplicate_rows`` 另计多出的行数；
* 任一合计项存在缺报或重键 -> 该项 ``total_value`` 为 NULL（页面显示留空），
  其余项照常出数；
* 齐报且无重键时 ``total_value = COALESCE(SUM(键值), 0)``，
  因而所有值为空时合计为 0。
"""

from __future__ import annotations

import datetime as _dt
import io
from typing import TextIO

from .template import TemplatePlan

INSERT_BATCH_ROWS = 500


def sql_quote(value) -> str:
    """把 Python 值转成 SQLite 字符串字面量（单引号翻倍转义）。"""
    text = "" if value is None else str(value)
    text = text.replace("\x00", "").replace("'", "''")
    return "'" + text + "'"


def _header_lines(plan: TemplatePlan, template_name: str, generated_at: str) -> list[str]:
    total_cells = plan.expected_key_rows
    return [
        "-- =====================================================================",
        "-- 水务数仓 · 月报口径复算脚本（由网页根据月报模板自动生成）",
        f"-- 模板文件: {template_name}",
        f"-- 明细页: {plan.detail_sheet}（版面 {plan.orientation}）；"
        f"合计页: {plan.summary_sheet}",
        f"-- 合计项数: {len(plan.items)}；内嵌预期明细键行: {total_cells}",
        f"-- 生成时间(UTC): {generated_at}",
        "--",
        "-- 依赖 facts 表（列名固定 plant, month, metric, value）。",
        "-- 换一批事实后重跑：",
        "--   python tools/load_facts.py 新一期事实.csv facts.db",
        "--   sqlite3 -header -column facts.db < 月报复算.sql",
        "-- 无 sqlite3 CLI 时：python tools/run_sql.py facts.db 月报复算.sql",
        "--",
        "-- 本脚本可重复执行：派生表每次重建；不会删除或修改 facts 数据。",
        "-- 口径：空值行也算已报；缺报/重键只使对应合计项合计值留空(NULL)；",
        "--       齐报无重键且值全空时合计为 0。",
        "-- =====================================================================",
        "",
    ]


def _write_item_meta(plan: TemplatePlan, fh: TextIO) -> None:
    fh.write("-- ---------- 1. 合计项元数据（编号沿用模板） ----------\n")
    fh.write("DROP TABLE IF EXISTS item_meta;\n")
    fh.write(
        "CREATE TABLE item_meta (\n"
        "    seq       INTEGER NOT NULL,\n"
        "    item_no   TEXT NOT NULL PRIMARY KEY,\n"
        "    item_name TEXT NOT NULL DEFAULT '',\n"
        "    formula   TEXT NOT NULL DEFAULT '',\n"
        "    ref_rect  TEXT NOT NULL DEFAULT ''\n"
        ");\n"
    )
    values = []
    for item in plan.items:
        values.append(
            "("
            f"{item.seq}, {sql_quote(item.number)}, {sql_quote(item.name)}, "
            f"{sql_quote(item.formula)}, {sql_quote(item.ref_rect)}"
            ")"
        )
    # 元数据行数通常很少，一条 INSERT 即可
    fh.write(
        "INSERT INTO item_meta (seq, item_no, item_name, formula, ref_rect) VALUES\n"
        + ",\n".join(values)
        + ";\n\n"
    )


def _write_expected_keys(plan: TemplatePlan, fh: TextIO) -> None:
    fh.write("-- ---------- 2. 模板预期明细键（单矩形 SUM 展开，项内已校验唯一） ----------\n")
    fh.write("DROP TABLE IF EXISTS expected_keys;\n")
    fh.write(
        "CREATE TABLE expected_keys (\n"
        "    item_no TEXT NOT NULL,\n"
        "    seq     INTEGER NOT NULL,\n"
        "    plant   TEXT NOT NULL,\n"
        "    month   TEXT NOT NULL,\n"
        "    metric  TEXT NOT NULL\n"
        ");\n"
    )

    buffer: list[str] = []
    statement_open = False

    def flush() -> None:
        nonlocal statement_open
        if not buffer:
            return
        fh.write(
            "INSERT INTO expected_keys (item_no, seq, plant, month, metric) VALUES\n"
            + ",\n".join(buffer)
            + ";\n"
        )
        buffer.clear()
        statement_open = False

    for item in plan.items:
        for seq_in_item, (plant, month, metric) in enumerate(item.keys):
            buffer.append(
                "("
                f"{sql_quote(item.number)}, {seq_in_item}, "
                f"{sql_quote(plant)}, {sql_quote(month)}, {sql_quote(metric)}"
                ")"
            )
            if len(buffer) >= INSERT_BATCH_ROWS:
                flush()
    flush()

    fh.write("CREATE INDEX idx_expected_keys_item ON expected_keys(item_no);\n")
    fh.write(
        "CREATE INDEX idx_expected_keys_key "
        "ON expected_keys(plant, month, metric);\n\n"
    )


def _write_facts_ddl(fh: TextIO) -> None:
    fh.write("-- ---------- 3. facts 兜底建表与键索引（已存在则原样使用） ----------\n")
    fh.write(
        "CREATE TABLE IF NOT EXISTS facts (\n"
        "    plant  TEXT NOT NULL DEFAULT '',\n"
        "    month  TEXT NOT NULL DEFAULT '',\n"
        "    metric TEXT NOT NULL DEFAULT '',\n"
        "    value  REAL\n"
        ");\n"
    )
    fh.write("CREATE INDEX IF NOT EXISTS idx_facts_key ON facts(plant, month, metric);\n\n")


def _write_counts_and_result(fh: TextIO) -> None:
    fh.write("-- ---------- 4. facts 按键聚合计数（识别缺报/重键） ----------\n")
    fh.write("DROP TABLE IF EXISTS fact_key_counts;\n")
    fh.write(
        "CREATE TABLE fact_key_counts AS\n"
        "SELECT plant,\n"
        "       month,\n"
        "       metric,\n"
        "       COUNT(*)              AS row_count,\n"
        "       SUM(CAST(value AS REAL)) AS value_sum\n"
        "FROM facts\n"
        "GROUP BY plant, month, metric;\n"
    )
    fh.write("CREATE INDEX idx_fact_key_counts_key "
             "ON fact_key_counts(plant, month, metric);\n\n")

    fh.write("-- ---------- 5. 逐项复算结果（网页与 CLI 都读这张表） ----------\n")
    fh.write("DROP TABLE IF EXISTS recalc_result;\n")
    fh.write(
        "CREATE TABLE recalc_result (\n"
        "    seq             INTEGER,\n"
        "    item_no         TEXT PRIMARY KEY,\n"
        "    item_name       TEXT,\n"
        "    expected_keys   INTEGER NOT NULL,\n"
        "    reported_keys   INTEGER NOT NULL,\n"
        "    missing_keys    INTEGER NOT NULL,\n"
        "    duplicate_keys  INTEGER NOT NULL,\n"
        "    duplicate_rows  INTEGER NOT NULL,\n"
        "    total_value     REAL,\n"
        "    status          TEXT NOT NULL\n"
        ");\n"
    )
    fh.write(
        "INSERT INTO recalc_result (\n"
        "    seq, item_no, item_name, expected_keys, reported_keys,\n"
        "    missing_keys, duplicate_keys, duplicate_rows, total_value, status)\n"
        "SELECT\n"
        "    m.seq,\n"
        "    m.item_no,\n"
        "    m.item_name,\n"
        "    COUNT(*) AS expected_keys,\n"
        "    SUM(CASE WHEN c.row_count IS NOT NULL THEN 1 ELSE 0 END) AS reported_keys,\n"
        "    SUM(CASE WHEN c.row_count IS NULL THEN 1 ELSE 0 END) AS missing_keys,\n"
        "    SUM(CASE WHEN c.row_count > 1 THEN 1 ELSE 0 END) AS duplicate_keys,\n"
        "    COALESCE(SUM(CASE WHEN c.row_count > 1 THEN c.row_count - 1 ELSE 0 END), 0) "
        "AS duplicate_rows,\n"
        "    CASE\n"
        "        WHEN SUM(CASE WHEN c.row_count IS NULL THEN 1 ELSE 0 END) = 0\n"
        "         AND SUM(CASE WHEN c.row_count > 1 THEN 1 ELSE 0 END) = 0\n"
        "        THEN COALESCE(SUM(c.value_sum), 0.0)\n"
        "        ELSE NULL\n"
        "    END AS total_value,\n"
        "    CASE\n"
        "        WHEN SUM(CASE WHEN c.row_count IS NULL THEN 1 ELSE 0 END) = 0\n"
        "         AND SUM(CASE WHEN c.row_count > 1 THEN 1 ELSE 0 END) = 0\n"
        "        THEN '可出数'\n"
        "        ELSE '留空'\n"
        "    END AS status\n"
        "FROM expected_keys e\n"
        "JOIN item_meta m ON m.item_no = e.item_no\n"
        "LEFT JOIN fact_key_counts c\n"
        "    ON c.plant = e.plant AND c.month = e.month AND c.metric = e.metric\n"
        "GROUP BY m.seq, m.item_no, m.item_name\n"
        "ORDER BY m.seq;\n\n"
    )

    fh.write("-- ---------- 6. 命令行直接运行时打印逐项结果 ----------\n")
    fh.write(
        "SELECT seq AS \"序\",\n"
        "       item_no AS \"合计编号\",\n"
        "       item_name AS \"合计项名称\",\n"
        "       expected_keys AS \"预期键数\",\n"
        "       reported_keys AS \"已报键数\",\n"
        "       missing_keys AS \"缺报键数\",\n"
        "       duplicate_keys AS \"重键数\",\n"
        "       duplicate_rows AS \"重键多出行数\",\n"
        "       total_value AS \"合计值\",\n"
        "       status AS \"状态\"\n"
        "FROM recalc_result\n"
        "ORDER BY seq;\n"
    )


def write_script(
    plan: TemplatePlan,
    fh: TextIO,
    *,
    template_name: str = "",
    generated_at: str | None = None,
) -> None:
    """把完整脚本写入文本流（调用方负责打开/关闭）。"""
    if not plan.ok:
        raise ValueError("模板存在校验问题，不能生成复算脚本")
    if not plan.items:
        raise ValueError("模板没有任何有效合计项，不能生成复算脚本")
    stamp = generated_at or _dt.datetime.now(_dt.timezone.utc).strftime(
        "%Y-%m-%d %H:%M UTC"
    )
    for line in _header_lines(plan, template_name or plan.path, stamp):
        fh.write(line + "\n")
    _write_item_meta(plan, fh)
    _write_expected_keys(plan, fh)
    _write_facts_ddl(fh)
    _write_counts_and_result(fh)


def render_script(plan: TemplatePlan, *, template_name: str = "") -> str:
    """返回脚本全文（测试与 JSON API 使用）。"""
    buffer = io.StringIO()
    write_script(plan, buffer, template_name=template_name)
    return buffer.getvalue()
