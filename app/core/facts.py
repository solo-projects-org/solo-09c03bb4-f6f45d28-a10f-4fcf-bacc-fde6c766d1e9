"""本期事实 CSV -> SQLite ``facts(plant, month, metric, value)``。

约定 CSV 首行表头包含列 ``plant, month, metric, value``（大小写/空白不敏感，
另兼容常见中文表头）；``value`` 为空表示“已报但值为空”，载入为 SQL NULL，
计数时按“行存在”判定已报，求和时由 SQL 侧 COALESCE 成 0。

同一 ``(plant, month, metric)`` 的多行原样保留——这正是“重键”的来源，
装载阶段绝不去重。
"""

from __future__ import annotations

import csv
import io
import os
import re
import sqlite3
from dataclasses import dataclass
from typing import Iterable

from .keys import canon_month, canon_text

REQUIRED_COLUMNS = ("plant", "month", "metric", "value")

# 表头别名（归一化后比较：去空白/下划线/括号并小写）
_HEADER_ALIASES: dict[str, set[str]] = {
    "plant": {"plant", "plantid", "plantcode", "waterplant", "水厂", "水厂号",
              "水厂编号", "工厂", "厂区", "站点"},
    "month": {"month", "months", "period", "ym", "月份", "月", "期次", "账期",
              "统计月份"},
    "metric": {"metric", "metricname", "indicator", "item", "指标", "指标名称",
               "项目", "指标项"},
    "value": {"value", "val", "amount", "num", "number", "数值", "值", "本期值",
              "数量", "金额", "读数"},
}

_HEADER_STRIP_RE = re.compile(r"[\s_\-（）()\[\]【】.:：]+")


class FactsError(ValueError):
    """CSV 结构或数值无法装载。"""


@dataclass
class FactsLoadStats:
    path: str
    db_path: str
    encoding: str
    header: list[str]
    data_rows: int          # 读到的非空数据行
    inserted: int           # 实际插入 facts 的行数
    empty_values: int       # value 为空（NULL）的行数
    unparseable_values: int = 0
    distinct_keys: int = 0  # facts 中不同键数
    duplicate_keys: int = 0  # facts 中出现 >1 行的键数（全表口径）
    duplicate_extra_rows: int = 0  # 重键多出的行数


def _norm_header(name: str) -> str:
    text = canon_text(name).lower()
    return _HEADER_STRIP_RE.sub("", text)


def _detect_decode(raw: bytes) -> tuple[str, str]:
    """返回 (文本, 编码名)。优先 BOM/UTF-8，再 GB18030（中文 Excel 导出常见）。"""
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig"), "utf-8-sig"
    try:
        return raw.decode("utf-8"), "utf-8"
    except UnicodeDecodeError:
        pass
    try:
        return raw.decode("gb18030"), "gb18030"
    except UnicodeDecodeError:
        return raw.decode("latin-1"), "latin-1"


def parse_value(raw: str | None, lineno: int) -> float | None:
    """空串 -> None（空值也算已报）；其余必须是数值。"""
    if raw is None:
        return None
    text = raw.strip()
    if text == "":
        return None
    # 兼容千分位与全角数字（NFKC 已在调用前处理不了这里，单独做一次）
    text = text.replace(",", "").replace("，", "")
    try:
        return float(text)
    except ValueError as exc:
        raise FactsError(f"第 {lineno} 行 value 不是数值：{raw!r}") from exc


def map_columns(header: Iterable[str]) -> dict[str, int]:
    """把表头映射到四个标准列，返回 {标准列: 列下标}；缺列抛 FactsError。"""
    headers = list(header)
    normalized = [_norm_header(h) for h in headers]
    mapping: dict[str, int] = {}
    for std, aliases in _HEADER_ALIASES.items():
        alias_norm = {_HEADER_STRIP_RE.sub("", a.lower()) for a in aliases}
        for idx, norm in enumerate(normalized):
            if norm in alias_norm and std not in mapping:
                mapping[std] = idx
                break
    missing = [c for c in REQUIRED_COLUMNS if c not in mapping]
    if missing:
        raise FactsError(
            "事实 CSV 表头缺少必需列 "
            + "、".join(missing)
            + f"；实际表头为 {headers!r}（要求包含 plant, month, metric, value）"
        )
    return mapping


def load_facts_csv(
    csv_path: str,
    db_path: str,
    *,
    replace: bool = True,
    batch_size: int = 2000,
) -> FactsLoadStats:
    """把 CSV 装入 ``db_path`` 的 facts 表。

    ``replace=True``（默认，换一批 facts 的标准用法）会先 DROP 旧 facts；
    脚本生成的 ``recalc.sql`` 只 ``CREATE TABLE IF NOT EXISTS``，不会清数据。
    """
    with open(csv_path, "rb") as fh:
        raw = fh.read()
    text, encoding = _detect_decode(raw)

    reader = csv.reader(io.StringIO(text))
    try:
        header = next(reader)
    except StopIteration as exc:
        raise FactsError("事实 CSV 为空，没有表头") from exc

    mapping = map_columns(header)
    indices = [mapping[c] for c in REQUIRED_COLUMNS]

    os.makedirs(os.path.dirname(os.path.abspath(db_path)), exist_ok=True)
    conn = sqlite3.connect(db_path)
    try:
        if replace:
            conn.execute("DROP TABLE IF EXISTS facts")
        conn.execute(
            "CREATE TABLE IF NOT EXISTS facts ("
            "plant TEXT NOT NULL, month TEXT NOT NULL, "
            "metric TEXT NOT NULL, value REAL)"
        )
        conn.execute("DROP INDEX IF EXISTS idx_facts_key")
        conn.execute(
            "CREATE INDEX idx_facts_key ON facts(plant, month, metric)"
        )

        rows: list[tuple] = []
        data_rows = 0
        inserted = 0
        empty_values = 0
        lineno = 1  # 表头是第 1 行
        for record in reader:
            lineno += 1
            if not record or all(not str(cell).strip() for cell in record):
                continue  # 跳过整行空白
            data_rows += 1

            def cell(std: str) -> str:
                idx = mapping[std]
                return record[idx] if idx < len(record) else ""

            plant = canon_text(cell("plant"))
            month = canon_month(cell("month"))
            metric = canon_text(cell("metric"))
            value = parse_value(cell("value"), lineno)
            if value is None:
                empty_values += 1
            rows.append((plant, month, metric, value))
            inserted += 1

            if len(rows) >= batch_size:
                conn.executemany(
                    "INSERT INTO facts(plant, month, metric, value) "
                    "VALUES (?, ?, ?, ?)",
                    rows,
                )
                conn.commit()
                rows.clear()

        if rows:
            conn.executemany(
                "INSERT INTO facts(plant, month, metric, value) "
                "VALUES (?, ?, ?, ?)",
                rows,
            )
        conn.commit()

        distinct_keys = conn.execute(
            "SELECT COUNT(*) FROM (SELECT 1 FROM facts "
            "GROUP BY plant, month, metric)"
        ).fetchone()[0]
        duplicate_keys = conn.execute(
            "SELECT COUNT(*) FROM (SELECT plant, month, metric FROM facts "
            "GROUP BY plant, month, metric HAVING COUNT(*) > 1)"
        ).fetchone()[0]
        total_rows = conn.execute("SELECT COUNT(*) FROM facts").fetchone()[0]
        duplicate_extra = total_rows - distinct_keys

    finally:
        conn.close()

    return FactsLoadStats(
        path=csv_path,
        db_path=db_path,
        encoding=encoding,
        header=[str(h).strip() for h in header],
        data_rows=data_rows,
        inserted=inserted,
        empty_values=empty_values,
        distinct_keys=distinct_keys,
        duplicate_keys=duplicate_keys,
        duplicate_extra_rows=duplicate_extra,
    )
