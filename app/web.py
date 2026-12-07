"""Flask 路由：上传新旧 XLSX、执行核对、展示结果、下载 CSV。"""

from __future__ import annotations

import os
import time
import uuid

from flask import (
    Flask,
    abort,
    flash,
    redirect,
    render_template,
    request,
    send_from_directory,
    url_for,
)
from werkzeug.utils import secure_filename

from .core.compare import compare_bundles, keys_for_web
from .core.layout import METRIC_ROWS, ORIENTATIONS, PLANT_ROWS
from .core.report import write_key_details_csv, write_summary_csv
from .core.workbook import load_bundle

ALLOWED_EXT = ".xlsx"
MAX_CONTENT_LENGTH = 200 * 1024 * 1024  # 单请求 200MB，覆盖数十万格工作簿
REPORT_TTL_SECONDS = 24 * 3600


def _cleanup_old(directory: str) -> None:
    if not os.path.isdir(directory):
        return
    now = time.time()
    for name in os.listdir(directory):
        path = os.path.join(directory, name)
        try:
            if os.path.isdir(path) and now - os.path.getmtime(path) > REPORT_TTL_SECONDS:
                for inner in os.listdir(path):
                    os.remove(os.path.join(path, inner))
                os.rmdir(path)
        except OSError:
            pass


def create_app() -> Flask:
    app = Flask(__name__)
    # flash 消息需要会话签名；容器场景可用环境变量覆盖
    app.secret_key = os.environ.get("APP_SECRET_KEY", "dev-water-warehouse-check-secret")
    app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH
    instance = app.instance_path
    upload_dir = os.path.join(instance, "uploads")
    report_dir = os.path.join(instance, "reports")
    os.makedirs(upload_dir, exist_ok=True)
    os.makedirs(report_dir, exist_ok=True)
    app.config["UPLOAD_DIR"] = upload_dir
    app.config["REPORT_DIR"] = report_dir
    _cleanup_old(report_dir)
    _cleanup_old(upload_dir)

    @app.get("/")
    def index():
        return render_template(
            "index.html",
            orientations=ORIENTATIONS,
            plant_rows=PLANT_ROWS,
            metric_rows=METRIC_ROWS,
        )

    @app.post("/compare")
    def compare():
        old_file = request.files.get("old_file")
        new_file = request.files.get("new_file")
        if not old_file or not new_file or not old_file.filename or not new_file.filename:
            flash("请同时选择旧版和新版 XLSX 文件。", "error")
            return redirect(url_for("index"))
        if not (old_file.filename.lower().endswith(ALLOWED_EXT)
                and new_file.filename.lower().endswith(ALLOWED_EXT)):
            flash("仅支持 .xlsx 格式文件。", "error")
            return redirect(url_for("index"))

        job_id = uuid.uuid4().hex
        job_dir = os.path.join(upload_dir, job_id)
        os.makedirs(job_dir, exist_ok=True)
        old_path = os.path.join(job_dir, f"old_{secure_filename(old_file.filename)}")
        new_path = os.path.join(job_dir, f"new_{secure_filename(new_file.filename)}")
        old_file.save(old_path)
        new_file.save(new_path)

        def orientation_of(prefix: str):
            value = request.form.get(f"{prefix}_orientation", "auto")
            return value if value in ORIENTATIONS else None

        try:
            old_bundle = load_bundle(old_path, orientation=orientation_of("old"))
            new_bundle = load_bundle(new_path, orientation=orientation_of("new"))
            report = compare_bundles(old_bundle, new_bundle)
        except Exception as exc:  # 解析失败直接回到上传页说明原因
            flash(f"核对失败：{exc}", "error")
            return redirect(url_for("index"))

        out_dir = os.path.join(report_dir, job_id)
        os.makedirs(out_dir, exist_ok=True)
        summary_csv = os.path.join(out_dir, "核对概要.csv")
        keys_csv = os.path.join(out_dir, "漏计多计明细键.csv")
        write_summary_csv(summary_csv, report)
        write_key_details_csv(keys_csv, report)

        web_items = [
            {"item": item, **keys_for_web(item)}
            for item in report.item_results
        ]

        return render_template(
            "result.html",
            report=report,
            web_items=web_items,
            job_id=job_id,
            old_name=old_file.filename,
            new_name=new_file.filename,
        )

    @app.get("/reports/<job_id>/<filename>")
    def download(job_id: str, filename: str):
        if filename not in ("核对概要.csv", "漏计多计明细键.csv"):
            abort(404)
        directory = os.path.join(app.config["REPORT_DIR"], secure_filename(job_id))
        if not os.path.isfile(os.path.join(directory, filename)):
            abort(404)
        return send_from_directory(directory, filename, as_attachment=True)

    return app
