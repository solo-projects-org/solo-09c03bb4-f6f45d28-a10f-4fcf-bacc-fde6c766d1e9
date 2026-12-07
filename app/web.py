"""Flask 网页：上传月报 XLSX 与本期事实 CSV，生成 SQL 脚本并直接运行。

路由：
* ``GET  /``                上传页；
* ``POST /recalc``          表单提交，成功渲染结果页，模板校验失败在同页列出编号；
* ``POST /api/recalc``      同样流程的 JSON 接口（便于脚本化/自动核对）；
* ``GET  /jobs/<id>/script``     下载生成的复算 SQL（与网页执行的是同一文件）；
* ``GET  /jobs/<id>/result.csv`` 下载逐项结果 CSV；
* ``GET  /jobs/<id>/keys.csv``   下载缺报/重键明细键 CSV。
"""

from __future__ import annotations

import os
import re
import time
import uuid

from flask import (
    Flask,
    abort,
    jsonify,
    render_template,
    request,
    send_file,
)

from .core.facts import FactsError
from .core.pipeline import TemplateValidationError, run_recalc
from .core.template import TemplateLoadError

ALLOWED_XLSX_EXT = ".xlsx"
ALLOWED_CSV_EXT = ".csv"
MAX_CONTENT_LENGTH = 200 * 1024 * 1024  # 与旧工具一致，覆盖数十万格工作簿 + 大 CSV
JOB_ID_RE = re.compile(r"^[0-9a-f]{32}$")
JOB_TTL_SECONDS = 24 * 3600

# 兼容不同表单字段命名
TEMPLATE_FIELD_NAMES = ("template_file", "xlsx_file", "template", "report_file")
FACTS_FIELD_NAMES = ("facts_file", "csv_file", "facts", "fact_csv")


class FormError(ValueError):
    """上传表单本身的问题（缺文件、扩展名不对等）。"""


def _project_root() -> str:
    # app/web.py -> app/ -> 项目根
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _cleanup_old_jobs(jobs_dir: str) -> None:
    if not os.path.isdir(jobs_dir):
        return
    now = time.time()
    for name in os.listdir(jobs_dir):
        path = os.path.join(jobs_dir, name)
        try:
            if os.path.isdir(path) and now - os.path.getmtime(path) > JOB_TTL_SECONDS:
                for root, dirs, files in os.walk(path):
                    for fname in files:
                        os.remove(os.path.join(root, fname))
                os.rmdir(path)
        except OSError:
            pass


def fmt_number(value) -> str:
    """页面数字格式化：整数不带小数点，浮点最多保留 6 位并去尾零。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return f"{value:,}"
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    if number == int(number):
        return f"{int(number):,}"
    text = f"{number:,.6f}".rstrip("0").rstrip(".")
    return text


def create_app() -> Flask:
    instance_dir = os.environ.get(
        "APP_INSTANCE_DIR", os.path.join(_project_root(), "instance")
    )
    app = Flask(__name__, instance_path=instance_dir)
    app.secret_key = os.environ.get(
        "APP_SECRET_KEY", "dev-monthly-recalc-secret-key"
    )
    app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH

    jobs_dir = os.path.join(app.instance_path, "jobs")
    os.makedirs(jobs_dir, exist_ok=True)
    app.config["JOBS_DIR"] = jobs_dir
    _cleanup_old_jobs(jobs_dir)

    app.jinja_env.filters["fmt_num"] = fmt_number

    def _pick_file(field_names: tuple[str, ...]):
        for name in field_names:
            storage = request.files.get(name)
            if storage is not None and storage.filename:
                return storage
        return None

    def _process_upload():
        """保存上传文件并执行完整管线，返回 RecalcJob。"""
        template_file = _pick_file(TEMPLATE_FIELD_NAMES)
        facts_file = _pick_file(FACTS_FIELD_NAMES)
        if template_file is None or facts_file is None:
            raise FormError("请同时选择月报模板 XLSX 和本期事实 CSV。")
        if not template_file.filename.lower().endswith(ALLOWED_XLSX_EXT):
            raise FormError("月报模板仅支持 .xlsx 格式。")
        if not facts_file.filename.lower().endswith(ALLOWED_CSV_EXT):
            raise FormError("本期事实仅支持 .csv 格式（列名 plant, month, metric, value）。")

        orientation = request.form.get("orientation", "auto")
        if orientation not in ("plant_rows", "metric_rows"):
            orientation = None  # auto

        job_id = uuid.uuid4().hex
        job_dir = os.path.join(app.config["JOBS_DIR"], job_id)
        os.makedirs(job_dir, exist_ok=True)
        template_path = os.path.join(job_dir, "template.xlsx")
        facts_path = os.path.join(job_dir, "facts.csv")
        template_file.save(template_path)
        facts_file.save(facts_path)

        return run_recalc(
            template_path=template_path,
            facts_path=facts_path,
            job_dir=job_dir,
            job_id=job_id,
            orientation=orientation,
            template_name=template_file.filename,
            facts_name=facts_file.filename,
        )

    def _result_context(job) -> dict:
        result_by_no = {row["item_no"]: row for row in job.results}
        rows = []
        for item in job.plan.items:
            result = result_by_no.get(item.number, {})
            detail = job.key_details.get(
                item.number, {"missing": [], "duplicate": []}
            )
            missing = detail.get("missing", [])
            duplicate = detail.get("duplicate", [])
            rows.append({
                "item": item,
                "result": result,
                "missing_sample": missing[:100],
                "missing_total": result.get("missing_keys", len(missing)),
                "missing_truncated": len(missing) > 100,
                "duplicate_sample": duplicate[:100],
                "duplicate_total": result.get("duplicate_keys", len(duplicate)),
                "duplicate_truncated": len(duplicate) > 100,
            })
        ok_count = sum(1 for r in job.results if r.get("status") == "可出数")
        blank_count = len(job.results) - ok_count
        return {
            "job": job,
            "job_id": job.job_id,
            "rows": rows,
            "ok_count": ok_count,
            "blank_count": blank_count,
            "script_url": f"/jobs/{job.job_id}/script",
            "result_csv_url": f"/jobs/{job.job_id}/result.csv",
            "keys_csv_url": f"/jobs/{job.job_id}/keys.csv",
        }

    @app.get("/")
    def index():
        return render_template("index.html", errors=None)

    @app.post("/recalc")
    def recalc_html():
        try:
            job = _process_upload()
        except TemplateValidationError as exc:
            # 模板三类问题：逐条指出合计编号，不生成/不下发脚本
            return render_template(
                "index.html",
                errors=[issue.to_dict() for issue in exc.issues],
            )
        except FormError as exc:
            return render_template(
                "index.html",
                errors=[{"number": "", "kind": "upload", "reason": str(exc)}],
            )
        except (TemplateLoadError, FactsError) as exc:
            return render_template(
                "index.html",
                errors=[{"number": "", "kind": "error", "reason": f"处理失败：{exc}"}],
            )
        except Exception as exc:  # 兜底：把原因展示给用户，而不是 500 白页
            app.logger.exception("recalc failed")
            return render_template(
                "index.html",
                errors=[{"number": "", "kind": "error",
                         "reason": f"处理失败：{type(exc).__name__}: {exc}"}],
            )
        return render_template("result.html", **_result_context(job))

    @app.post("/api/recalc")
    def recalc_api():
        try:
            job = _process_upload()
        except TemplateValidationError as exc:
            return jsonify({
                "ok": False,
                "stage": "template",
                "errors": [issue.to_dict() for issue in exc.issues],
            }), 422
        except FormError as exc:
            return jsonify({"ok": False, "stage": "upload", "error": str(exc)}), 400
        except (TemplateLoadError, FactsError) as exc:
            return jsonify({"ok": False, "stage": "load", "error": str(exc)}), 400
        except Exception as exc:
            app.logger.exception("api recalc failed")
            return jsonify({
                "ok": False, "stage": "internal",
                "error": f"{type(exc).__name__}: {exc}",
            }), 500

        result_by_no = {row["item_no"]: row for row in job.results}
        items = []
        for item in job.plan.items:
            row = result_by_no[item.number]
            items.append({
                "item_no": item.number,
                "item_name": item.name,
                "summary_row": item.row,
                "formula": item.formula,
                "ref_rect": item.ref_rect,
                "expected_keys": row["expected_keys"],
                "reported_keys": row["reported_keys"],
                "missing_keys": row["missing_keys"],
                "duplicate_keys": row["duplicate_keys"],
                "duplicate_rows": row["duplicate_rows"],
                "total_value": row["total_value"],
                "status": row["status"],
            })
        with open(job.script_path, "r", encoding="utf-8") as fh:
            script_text = fh.read()
        return jsonify({
            "ok": True,
            "job_id": job.job_id,
            "template_name": job.template_name,
            "facts_name": job.facts_name,
            "detail_sheet": job.plan.detail_sheet,
            "summary_sheet": job.plan.summary_sheet,
            "orientation": job.plan.orientation,
            "template_data_cells": job.plan.data_cell_count,
            "expected_key_rows": job.plan.expected_key_rows,
            "facts": {
                "rows": job.facts_stats.inserted,
                "distinct_keys": job.facts_stats.distinct_keys,
                "empty_values": job.facts_stats.empty_values,
                "duplicate_keys": job.facts_stats.duplicate_keys,
                "duplicate_extra_rows": job.facts_stats.duplicate_extra_rows,
                "encoding": job.facts_stats.encoding,
            },
            "items": items,
            "script_url": f"/jobs/{job.job_id}/script",
            "result_csv_url": f"/jobs/{job.job_id}/result.csv",
            "keys_csv_url": f"/jobs/{job.job_id}/keys.csv",
            "script": script_text,
        })

    def _job_path(job_id: str, filename: str) -> str:
        if not JOB_ID_RE.fullmatch(job_id or ""):
            abort(404)
        directory = os.path.join(app.config["JOBS_DIR"], job_id)
        path = os.path.join(directory, filename)
        if not os.path.isfile(path):
            abort(404)
        return path

    @app.get("/jobs/<job_id>/script")
    def download_script(job_id: str):
        path = _job_path(job_id, "recalc.sql")
        return send_file(
            path,
            as_attachment=True,
            download_name="月报复算脚本.sql",
            mimetype="text/plain; charset=utf-8",
        )

    @app.get("/jobs/<job_id>/result.csv")
    def download_result_csv(job_id: str):
        path = _job_path(job_id, "复算结果.csv")
        return send_file(
            path,
            as_attachment=True,
            download_name="月报复算结果.csv",
            mimetype="text/csv; charset=utf-8",
        )

    @app.get("/jobs/<job_id>/keys.csv")
    def download_keys_csv(job_id: str):
        path = _job_path(job_id, "明细键清单.csv")
        return send_file(
            path,
            as_attachment=True,
            download_name="缺报重键明细.csv",
            mimetype="text/csv; charset=utf-8",
        )

    @app.get("/healthz")
    def healthz():
        return jsonify({"ok": True})

    return app
