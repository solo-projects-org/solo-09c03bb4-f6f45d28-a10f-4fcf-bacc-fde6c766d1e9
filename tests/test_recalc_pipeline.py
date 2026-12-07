"""新复算管线测试：模板展开/三项停发校验、SQL 口径、独立重跑。"""

from __future__ import annotations

import csv
import os
import subprocess
import sys
from pathlib import Path

import pytest

from app.core.facts import load_facts_csv
from app.core.pipeline import TemplateValidationError, run_recalc
from app.core.recalc import execute_script_file, execute_script_text
from app.core.sqlgen import render_script
from app.core.template import parse_template
from tests.builders import make_metric_rows_wb, make_plant_rows_wb

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def write_facts(path, rows, header=("plant", "month", "metric", "value")):
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(header)
        writer.writerows(rows)
    return str(path)


def simple_plant_template(path, summary_rows, *, plants=("W1", "W2"),
                           months=("2026-01",), metrics=("供水量", "售水量"),
                           detail=None, dup_extra=None):
    detail = detail or {}
    return make_plant_rows_wb(
        str(path), detail=detail, plants=list(plants), months=list(months),
        metrics=list(metrics), summary_rows=summary_rows, dup_extra=dup_extra,
    )


def result_map(job):
    return {row["item_no"]: row for row in job.results}


# ---------------------------------------------------------------------------
# 模板解析与校验
# ---------------------------------------------------------------------------

def test_template_expands_plant_rows_keys(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    simple_plant_template(
        xlsx,
        [("1", "=SUM(明细!B3:B4)"), ("2", "=SUM(明细!C4)")],
    )
    plan = parse_template(str(xlsx))
    assert plan.ok
    assert plan.orientation == "plant_rows"
    assert [i.number for i in plan.items] == ["1", "2"]
    assert plan.items[0].keys == [
        ("W1", "2026-01", "供水量"), ("W2", "2026-01", "供水量"),
    ]
    assert plan.items[1].keys == [("W2", "2026-01", "售水量")]
    assert plan.expected_key_rows == 3


def test_template_auto_detects_metric_rows(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    detail = {
        ("W1", "2026-01", "供水量"): 1,
        ("W2", "2026-01", "供水量"): 2,
    }
    make_metric_rows_wb(
        str(xlsx), detail=detail, plants=["W1", "W2"],
        months=["2026-01"], metrics=["供水量", "售水量"],
        summary_rows=[("1", "=SUM(明细!C2:D2)")],
    )
    plan = parse_template(str(xlsx))
    assert plan.ok and plan.orientation == "metric_rows"
    assert plan.items[0].keys == [
        ("W1", "2026-01", "供水量"), ("W2", "2026-01", "供水量"),
    ]


def test_bad_formula_names_number_and_blocks(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    simple_plant_template(xlsx, [
        ("1", "=SUM(明细!B3:B4)"),
        ("2", "=SUM(明细!B3:B4,明细!C3:C4)"),  # 多参数
        ("3", "=AVERAGE(明细!B3:B4)"),          # 非 SUM
    ])
    plan = parse_template(str(xlsx))
    assert not plan.ok
    kinds = {(i.number, i.kind) for i in plan.issues}
    assert ("2", "formula") in kinds
    assert ("3", "formula") in kinds
    # 好项仍被解析，但只要有一个问题就不能出脚本
    assert [i.number for i in plan.items] == ["1"]


def test_out_of_bounds_names_number(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    simple_plant_template(xlsx, [("1", "=SUM(明细!B3:B99)")])
    plan = parse_template(str(xlsx))
    assert len(plan.issues) == 1
    issue = plan.issues[0]
    assert issue.number == "1" and issue.kind == "out_of_bounds"
    assert "B5" in issue.reason or "95" in issue.reason


def test_duplicate_referenced_key_names_number(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    # plants 只有 W1，dup_extra 再追加一行 W1 -> 第 3、4 行同键
    simple_plant_template(
        xlsx, [("1", "=SUM(明细!B3:B4)")],
        plants=("W1",), metrics=("供水量",), dup_extra=["W1"],
    )
    plan = parse_template(str(xlsx))
    assert len(plan.issues) == 1
    assert plan.issues[0].number == "1"
    assert plan.issues[0].kind == "duplicate_key"
    assert "W1" in plan.issues[0].reason


def test_duplicate_summary_number_blocked(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    simple_plant_template(xlsx, [
        ("1", "=SUM(明细!B3:B3)"),
        ("1", "=SUM(明细!B4:B4)"),
    ])
    plan = parse_template(str(xlsx))
    assert any(i.kind == "duplicate_number" and i.number == "1" for i in plan.issues)


# ---------------------------------------------------------------------------
# 端到端口径
# ---------------------------------------------------------------------------

def test_happy_path_values_empty_and_zero(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    simple_plant_template(xlsx, [
        ("1", "=SUM(明细!B3:B4)"),   # W1 供水=10, W2 供水=空
        ("2", "=SUM(明细!C4)"),       # W2 售水=5
        ("3", "=SUM(明细!B4)"),       # W2 供水，值全空 -> 0
    ])
    csv_path = write_facts(tmp_path / "facts.csv", [
        ("W1", "2026-01", "供水量", 10),
        ("W2", "2026-01", "供水量", ""),
        ("W2", "2026-01", "售水量", 5),
    ])
    job = run_recalc(
        template_path=str(xlsx), facts_path=csv_path,
        job_dir=str(tmp_path / "job"), template_name="t.xlsx",
    )
    results = result_map(job)
    assert results["1"]["total_value"] == 10.0
    assert results["1"]["missing_keys"] == 0 and results["1"]["duplicate_keys"] == 0
    assert results["1"]["status"] == "可出数"
    assert results["2"]["total_value"] == 5.0
    assert results["3"]["total_value"] == 0.0  # 齐报、无重键、值全空
    assert results["3"]["status"] == "可出数"
    assert (tmp_path / "job" / "recalc.sql").is_file()


def test_missing_blank_only_affected_item(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    simple_plant_template(xlsx, [
        ("1", "=SUM(明细!B3)"),  # W1 供水
        ("2", "=SUM(明细!C3)"),  # W1 售水
    ])
    csv_path = write_facts(tmp_path / "facts.csv", [
        ("W1", "2026-01", "供水量", 7),
    ])
    job = run_recalc(
        template_path=str(xlsx), facts_path=csv_path, job_dir=str(tmp_path / "job")
    )
    results = result_map(job)
    assert results["1"]["total_value"] == 7.0
    assert results["1"]["missing_keys"] == 0
    assert results["2"]["total_value"] is None
    assert results["2"]["missing_keys"] == 1
    assert results["2"]["status"] == "留空"


def test_duplicate_facts_blank_and_count(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    simple_plant_template(xlsx, [("1", "=SUM(明细!B3)")], plants=("W1",),
                          metrics=("供水量",))
    csv_path = write_facts(tmp_path / "facts.csv", [
        ("W1", "2026-01", "供水量", 1),
        ("W1", "2026-01", "供水量", 2),
    ])
    job = run_recalc(
        template_path=str(xlsx), facts_path=csv_path, job_dir=str(tmp_path / "job")
    )
    row = job.results[0]
    assert row["duplicate_keys"] == 1
    assert row["duplicate_rows"] == 1
    assert row["missing_keys"] == 0
    assert row["total_value"] is None and row["status"] == "留空"


def test_template_failure_writes_no_script(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    simple_plant_template(xlsx, [("2", "=SUM(明细!B3:B99)")])
    csv_path = write_facts(tmp_path / "facts.csv", [])
    with pytest.raises(TemplateValidationError) as excinfo:
        run_recalc(
            template_path=str(xlsx), facts_path=csv_path,
            job_dir=str(tmp_path / "job"),
        )
    assert excinfo.value.issues[0].number == "2"
    assert not (tmp_path / "job" / "recalc.sql").exists()


def test_script_is_idempotent_and_standalone_rerunnable(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    simple_plant_template(xlsx, [
        ("1", "=SUM(明细!B3:B4)"),
        ("2", "=SUM(明细!C3:C4)"),
    ])
    facts_v1 = write_facts(tmp_path / "f1.csv", [
        ("W1", "2026-01", "供水量", 10),
        ("W2", "2026-01", "供水量", 20),
        ("W1", "2026-01", "售水量", 30),
        ("W2", "2026-01", "售水量", 40),
    ])
    job = run_recalc(
        template_path=str(xlsx), facts_path=facts_v1, job_dir=str(tmp_path / "job1")
    )
    script = Path(job.script_path)

    # 脚本是纯 SQL：不含 sqlite 点命令
    text = script.read_text(encoding="utf-8")
    assert not any(line.strip().startswith(".") for line in text.splitlines())
    assert "expected_keys" in text and "recalc_result" in text

    # 同库重复执行结果一致（可重复运行）
    again = execute_script_text(job.db_path, text)
    assert {r["item_no"]: r["total_value"] for r in again} == {"1": 30.0, "2": 70.0}

    # 换一批 facts 到全新 db，只靠脚本重跑（不接触 xlsx / 网页）
    standalone_dir = tmp_path / "standalone"
    standalone_dir.mkdir()
    new_db = standalone_dir / "facts.db"
    facts_v2 = write_facts(standalone_dir / "f2.csv", [
        ("W1", "2026-01", "供水量", 100),
        # W2 供水缺报
        ("W1", "2026-01", "售水量", 30),
        ("W2", "2026-01", "售水量", 40),
        ("W2", "2026-01", "售水量", 5),   # 重键
    ])
    stats = load_facts_csv(str(facts_v2), str(new_db))
    assert stats.duplicate_keys == 1
    copied_script = standalone_dir / "recalc.sql"
    copied_script.write_text(text, encoding="utf-8")
    rows = execute_script_file(str(new_db), str(copied_script))
    by_no = {r["item_no"]: r for r in rows}
    assert by_no["1"]["total_value"] is None
    assert by_no["1"]["missing_keys"] == 1
    assert by_no["2"]["total_value"] is None
    assert by_no["2"]["duplicate_keys"] == 1

    # 通过 tools/run_sql.py 子进程执行脚本文件（无 sqlite3 CLI 的等价路径）
    proc = subprocess.run(
        [sys.executable, os.path.join(ROOT, "tools", "run_sql.py"),
         str(new_db), str(copied_script)],
        capture_output=True, text=True, timeout=120,
    )
    assert proc.returncode == 0, proc.stderr
    assert "缺报键数" in proc.stdout and "重键数" in proc.stdout


def test_render_script_escapes_quotes(tmp_path):
    xlsx = tmp_path / "t.xlsx"
    # 指标名含单引号时 SQL 字面量必须正确转义
    make_plant_rows_wb(
        str(xlsx), detail={}, plants=["W1"], months=["2026-01"],
        metrics=["供水量", "售水'量"], summary_rows=[("1", "=SUM(明细!C3)")],
    )
    plan = parse_template(str(xlsx))
    assert plan.ok
    assert plan.items[0].keys[0][2] == "售水'量"
    sql = render_script(plan)
    assert "售水''量" in sql
