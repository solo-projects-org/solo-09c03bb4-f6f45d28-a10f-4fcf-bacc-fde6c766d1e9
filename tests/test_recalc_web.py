"""网页层测试：上传表单、结果页、脚本下载、JSON API、模板错误停发。"""

from __future__ import annotations

import csv
import io
import re

import pytest

from app.web import create_app
from tests.builders import make_plant_rows_wb


PLANTS = ["W1", "W2"]
MONTHS = ["2026-01"]
METRICS = ["供水量", "售水量"]


def _build_inputs(tmp_path, *, summary_rows=None, facts_rows=None,
                   template_name="monthly.xlsx", facts_name="facts.csv"):
    xlsx_path = tmp_path / template_name
    if summary_rows is None:
        summary_rows = [
            ("1", "一月两厂供水", "=SUM(明细!B3:B4)"),
            ("2", "W1售水", "=SUM(明细!C3)"),
        ]
    make_plant_rows_wb(
        str(xlsx_path), detail={}, plants=PLANTS, months=MONTHS,
        metrics=METRICS, summary_rows=summary_rows,
    )
    csv_path = tmp_path / facts_name
    if facts_rows is None:
        facts_rows = [
            ("W1", "2026-01", "供水量", 100),
            ("W2", "2026-01", "供水量", 50),
            ("W1", "2026-01", "售水量", 30),
        ]
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(["plant", "month", "metric", "value"])
        writer.writerows(facts_rows)
    return xlsx_path, csv_path


@pytest.fixture()
def client(tmp_path, monkeypatch):
    monkeypatch.setenv("APP_INSTANCE_DIR", str(tmp_path / "instance"))
    app = create_app()
    app.config["TESTING"] = True
    return app.test_client()


def _post_recalc(client, xlsx_path, csv_path, url="/recalc"):
    with open(xlsx_path, "rb") as xf, open(csv_path, "rb") as cf:
        return client.post(
            url,
            data={
                "template_file": (xf, xlsx_path.name),
                "facts_file": (cf, csv_path.name),
                "orientation": "auto",
            },
            content_type="multipart/form-data",
        )


def test_index_and_health(client):
    page = client.get("/").get_data(as_text=True)
    assert "月报口径复算" in page
    assert 'name="template_file"' in page
    assert 'name="facts_file"' in page
    assert "plant,month,metric,value" in page
    health = client.get("/healthz")
    assert health.status_code == 200
    assert health.get_json() == {"ok": True}


def test_html_upload_renders_results_and_script_link(client, tmp_path):
    xlsx, csv_path = _build_inputs(tmp_path)
    resp = _post_recalc(client, xlsx, csv_path)
    assert resp.status_code == 200
    page = resp.get_data(as_text=True)
    assert "复算完成" in page
    assert "一月两厂供水" in page
    # 编号 1：100+50=150；编号 2：30
    assert "150" in page and "30" in page
    assert "缺报键数" in page and "重键数" in page
    match = re.search(r'href="(/jobs/([0-9a-f]{32})/script)"', page)
    assert match, "结果页必须提供 SQL 脚本下载链接"
    script_url, job_id = match.group(1), match.group(2)

    script_resp = client.get(script_url)
    assert script_resp.status_code == 200
    assert "attachment" in script_resp.headers.get("Content-Disposition", "")
    sql = script_resp.get_data(as_text=True)
    assert "CREATE TABLE expected_keys" in sql
    assert "'W1'" in sql and "'2026-01'" in sql and "供水量" in sql
    assert "recalc_result" in sql

    result_csv = client.get(f"/jobs/{job_id}/result.csv")
    assert result_csv.status_code == 200
    text = result_csv.get_data(as_text=True)
    assert "合计编号" in text and "150" in text

    keys_csv = client.get(f"/jobs/{job_id}/keys.csv")
    assert keys_csv.status_code == 200


def test_download_unknown_job_404(client):
    assert client.get("/jobs/deadbeef/script").status_code == 404
    assert client.get("/jobs/" + "a" * 32 + "/script").status_code == 404


def test_missing_files_shows_form_error(client):
    resp = client.post("/recalc", data={}, content_type="multipart/form-data")
    assert resp.status_code == 200
    assert "请同时选择" in resp.get_data(as_text=True)


def test_bad_extension_rejected(client, tmp_path):
    bad_xlsx = tmp_path / "hello.txt"
    bad_xlsx.write_bytes(b"not xlsx")
    csv_path = tmp_path / "f.csv"
    csv_path.write_text("plant,month,metric,value\n", encoding="utf-8")
    with open(bad_xlsx, "rb") as xf, open(csv_path, "rb") as cf:
        resp = client.post(
            "/recalc",
            data={"template_file": (xf, "hello.txt"),
                  "facts_file": (cf, "f.csv")},
            content_type="multipart/form-data",
        )
    assert "仅支持 .xlsx" in resp.get_data(as_text=True)


def test_template_formula_error_shows_number_and_no_script(client, tmp_path):
    xlsx, csv_path = _build_inputs(
        tmp_path,
        summary_rows=[
            ("1", "好项", "=SUM(明细!B3:B4)"),
            ("9", "坏公式", "=SUM(明细!B3:B4,明细!C3:C4)"),
        ],
    )
    resp = _post_recalc(client, xlsx, csv_path)
    assert resp.status_code == 200
    page = resp.get_data(as_text=True)
    assert "已停止生成 SQL 脚本" in page
    assert "9" in page and "公式无法识别" in page
    assert "/jobs/" not in page  # 校验失败不产生任务脚本链接


def test_template_oob_error_via_api(client, tmp_path):
    xlsx, csv_path = _build_inputs(
        tmp_path,
        summary_rows=[("8", "越界项", "=SUM(明细!B3:B99)")],
    )
    resp = _post_recalc(client, xlsx, csv_path, url="/api/recalc")
    assert resp.status_code == 422
    payload = resp.get_json()
    assert payload["ok"] is False
    assert payload["stage"] == "template"
    assert payload["errors"][0]["number"] == "8"
    assert payload["errors"][0]["kind"] == "out_of_bounds"


def test_api_success_returns_items_and_script(client, tmp_path):
    xlsx, csv_path = _build_inputs(
        tmp_path,
        facts_rows=[
            ("W1", "2026-01", "供水量", 100),
            ("W2", "2026-01", "供水量", ""),   # 空值已报
            ("W1", "2026-01", "售水量", 30),
            ("W1", "2026-01", "售水量", 5),   # 重键
        ],
    )
    resp = _post_recalc(client, xlsx, csv_path, url="/api/recalc")
    assert resp.status_code == 200, resp.get_data(as_text=True)
    payload = resp.get_json()
    assert payload["ok"] is True
    by_no = {item["item_no"]: item for item in payload["items"]}
    # 编号1：W1=100 + W2 空值 -> 100，齐报无重键
    assert by_no["1"]["total_value"] == 100.0
    assert by_no["1"]["missing_keys"] == 0
    assert by_no["1"]["duplicate_keys"] == 0
    # 编号2 只引 C3=W1 售水，该键有两行 -> 留空、重键 1
    assert by_no["2"]["total_value"] is None
    assert by_no["2"]["duplicate_keys"] == 1
    assert by_no["2"]["status"] == "留空"
    assert "CREATE TABLE expected_keys" in payload["script"]
    script_resp = client.get(payload["script_url"])
    assert script_resp.status_code == 200
    assert "CREATE TABLE expected_keys" in script_resp.get_data(as_text=True)


def test_csv_missing_required_column_api_error(client, tmp_path):
    xlsx, _ = _build_inputs(tmp_path)
    bad_csv = tmp_path / "bad.csv"
    bad_csv.write_text("a,b,c,d\n1,2,3,4\n", encoding="utf-8")
    resp = _post_recalc(client, xlsx, bad_csv, url="/api/recalc")
    assert resp.status_code == 400
    assert "plant" in resp.get_json()["error"]
