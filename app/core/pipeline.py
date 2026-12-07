"""复算管线：模板解析 -> 生成 SQL -> 装载 facts -> 运行同一份脚本 -> 导出结果。

网页路由与 ``cli_recalc.py`` 都只调用 :func:`run_recalc`，保证两条入口口径一致。
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field

from .facts import FactsLoadStats, load_facts_csv
from .recalc import (
    execute_script_file,
    fetch_key_details,
    write_key_details_csv,
    write_result_csv,
)
from .sqlgen import write_script
from .template import TemplateIssue, TemplatePlan, parse_template


class TemplateValidationError(ValueError):
    """模板存在停发脚本级问题；``issues`` 每项都带合计编号。"""

    def __init__(self, issues: list[TemplateIssue]):
        self.issues = issues
        numbers = "、".join(sorted({i.number for i in issues if i.number})) or "?"
        super().__init__(f"模板校验未通过（合计编号：{numbers}），已停止生成脚本")


@dataclass
class RecalcJob:
    job_dir: str
    job_id: str
    template_name: str
    facts_name: str
    plan: TemplatePlan
    results: list[dict]
    facts_stats: FactsLoadStats
    script_path: str
    db_path: str
    result_csv_path: str
    keys_csv_path: str
    key_details: dict = field(default_factory=dict)

    @property
    def script_name(self) -> str:
        return "月报复算脚本.sql"


def run_recalc(
    *,
    template_path: str,
    facts_path: str,
    job_dir: str,
    job_id: str = "",
    orientation: str | None = None,
    template_name: str = "",
    facts_name: str = "",
) -> RecalcJob:
    """执行完整复算，产物全部落在 ``job_dir``。

    模板校验失败抛 :class:`TemplateValidationError`（此时不写脚本）；
    CSV 装载失败抛 :class:`FactsError`。
    """
    os.makedirs(job_dir, exist_ok=True)

    # 1) 解析模板并做三项停发校验
    plan = parse_template(template_path, orientation=orientation)
    if not plan.ok:
        raise TemplateValidationError(plan.issues)

    # 2) 生成可下载 SQL 脚本（先落盘；网页随后直接运行这个文件）
    script_path = os.path.join(job_dir, "recalc.sql")
    with open(script_path, "w", encoding="utf-8") as fh:
        write_script(plan, fh, template_name=template_name or os.path.basename(template_path))

    # 3) CSV 装入 SQLite facts 表（换批数据默认重建 facts）
    db_path = os.path.join(job_dir, "facts.db")
    facts_stats = load_facts_csv(facts_path, db_path, replace=True)

    # 4) 网页直接运行这份脚本原文，结果从 recalc_result 读回
    results = execute_script_file(db_path, script_path)

    # 5) 明细键清单与结果 CSV
    key_details = fetch_key_details(db_path)
    result_csv_path = os.path.join(job_dir, "复算结果.csv")
    keys_csv_path = os.path.join(job_dir, "明细键清单.csv")
    write_result_csv(result_csv_path, results)
    write_key_details_csv(keys_csv_path, key_details)

    return RecalcJob(
        job_dir=job_dir,
        job_id=job_id,
        template_name=template_name or os.path.basename(template_path),
        facts_name=facts_name or os.path.basename(facts_path),
        plan=plan,
        results=results,
        facts_stats=facts_stats,
        script_path=script_path,
        db_path=db_path,
        result_csv_path=result_csv_path,
        keys_csv_path=keys_csv_path,
        key_details=key_details,
    )
