"""Flask 端到端测试：上传页、核对提交、结果页与 CSV 下载。"""

import io

from app.web import create_app
from tests.builders import make_metric_rows_wb, make_plant_rows_wb

PLANTS = ["W1", "W2"]
MONTHS = ["2026-01", "2026-02"]
METRICS = ["供水量", "售水量"]
DETAIL = {
    ("W1", "2026-01", "供水量"): 10,
    ("W1", "2026-01", "售水量"): 9,
    ("W1", "2026-02", "供水量"): 11,
    ("W1", "2026-02", "售水量"): 8,
    ("W2", "2026-01", "供水量"): None,
    ("W2", "2026-01", "售水量"): 7,
    ("W2", "2026-02", "供水量"): 6,
    ("W2", "2026-02", "售水量"): 5,
}


def _files(tmp_path):
    old_path = tmp_path / "old.xlsx"
    new_path = tmp_path / "new.xlsx"
    make_plant_rows_wb(str(old_path), detail=DETAIL, plants=PLANTS,
                       months=MONTHS, metrics=METRICS,
                       summary_rows=[("1", "=SUM(明细!B3:B4)")])
    # 新版行2=(供水量,1月)，列 C=W1 D=W2；只引 W1 -> 漏 W2（空值格）
    make_metric_rows_wb(str(new_path), detail=DETAIL, plants=PLANTS,
                        months=MONTHS, metrics=METRICS,
                        summary_rows=[("1", "=SUM(明细!C2)")])
    return old_path, new_path


def _client(tmp_path):
    app = create_app()
    app.config["TESTING"] = True
    return app.test_client()


def test_index_renders(tmp_path):
    html = _client(tmp_path).get("/").get_data(as_text=True)
    assert "月报模板" in html and "开始核对" in html


def test_upload_compare_and_download(tmp_path):
    old_path, new_path = _files(tmp_path)
    client = _client(tmp_path)
    with open(old_path, "rb") as old_fh, open(new_path, "rb") as new_fh:
        resp = client.post(
            "/compare",
            data={
                "old_file": (old_fh, "old.xlsx"),
                "new_file": (new_fh, "new.xlsx"),
                "old_orientation": "auto",
                "new_orientation": "auto",
            },
            content_type="multipart/form-data",
        )
    assert resp.status_code == 200
    page = resp.get_data(as_text=True)
    assert "漏计" in page and "W2 / 2026-01 / 供水量" in page  # 空值格漏计被展示

    # 结果页里的下载链接（中文文件名在 href 中为百分号编码）
    import re
    from urllib.parse import quote
    match = re.search(r"/reports/([a-f0-9]+)/" + quote("核对概要.csv"), page)
    assert match
    job_id = match.group(1)
    csv_resp = client.get(f"/reports/{job_id}/核对概要.csv")
    assert csv_resp.status_code == 200
    assert "漏计".encode() in csv_resp.data
    keys_resp = client.get(f"/reports/{job_id}/漏计多计明细键.csv")
    assert keys_resp.status_code == 200
    assert "W2,2026-01,供水量".encode() in keys_resp.data


def test_rejects_non_xlsx(tmp_path):
    client = _client(tmp_path)
    resp = client.post(
        "/compare",
        data={
            "old_file": (io.BytesIO(b"hello"), "old.txt"),
            "new_file": (io.BytesIO(b"hello"), "new.txt"),
        },
        content_type="multipart/form-data",
        follow_redirects=True,
    )
    assert ".xlsx" in resp.get_data(as_text=True)


def test_missing_file_redirects(tmp_path):
    resp = _client(tmp_path).post("/compare", data={}, follow_redirects=True)
    assert "同时选择" in resp.get_data(as_text=True)


def test_download_unknown_job_404(tmp_path):
    resp = _client(tmp_path).get("/reports/deadbeef/核对概要.csv")
    assert resp.status_code == 404
