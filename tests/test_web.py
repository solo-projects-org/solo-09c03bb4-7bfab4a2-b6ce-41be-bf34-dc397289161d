"""Flask 端到端测试：上传 → 分析 → 改重量重算 → 导出；以及三类退回。"""

import io
import os

import openpyxl
import pytest

from app import web

SAMPLES = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "samples", "generated")
NORMAL = os.path.join(SAMPLES, "sample_fabric_rolls.xlsx")
CIRCULAR = os.path.join(SAMPLES, "sample_circular.xlsx")
BROKEN = os.path.join(SAMPLES, "sample_broken_link.xlsx")
UNSUPPORTED = os.path.join(SAMPLES, "sample_unsupported.xlsx")


@pytest.fixture()
def client(tmp_path, monkeypatch):
    for name in ("JOB_DIR", "UPLOAD_DIR", "EXPORT_DIR"):
        target = str(tmp_path / name.lower())
        os.makedirs(target, exist_ok=True)
        monkeypatch.setattr(web, name, target)
    web.app.config["TESTING"] = True
    return web.app.test_client()


def _upload(client, path):
    with open(path, "rb") as fh:
        return client.post(
            "/upload",
            data={"file": (fh, os.path.basename(path))},
            content_type="multipart/form-data")


def _job_id():
    return [n for n in os.listdir(web.UPLOAD_DIR)][0].split("_")[0]


def test_full_flow_upload_recalc_export(client):
    r = _upload(client, NORMAL)
    assert r.status_code == 200
    assert "布卷验收汇总".encode() in r.data
    job_id = _job_id()

    r = client.post(f"/analyze/{job_id}", data={
        "summary_sheet": "布卷验收汇总",
        "weight_cells": "明细!C2\n明细!C3\n明细!C4",
    }, follow_redirects=True)
    assert r.status_code == 200
    assert "校验通过".encode() in r.data
    assert "布卷验收汇总!E2".encode() in r.data  # 联动公式展示

    # AJAX 重算：毛重 25.6 → 27.6
    r = client.post(f"/jobs/{job_id}/recalc",
                    data={"w_明细!C2": "27.6", "w_明细!C3": "30.4",
                          "w_明细!C4": "18.9"},
                    headers={"X-Requested-With": "XMLHttpRequest"})
    assert r.status_code == 200
    payload = r.get_json()
    net = 27.6 - 1.2
    assert payload["results"]["布卷验收汇总!E2"] == pytest.approx(
        net * 1000 * 1.085 / 100)

    # 导出
    r = client.post(f"/jobs/{job_id}/export",
                    data={"w_明细!C2": "27.6", "w_明细!C3": "30.4",
                          "w_明细!C4": "18.9"})
    assert r.status_code == 200
    assert ".xlsx" in r.headers["Content-Disposition"]
    wb = openpyxl.load_workbook(io.BytesIO(r.data))
    assert wb.sheetnames == ["布卷验收汇总", "明细"]
    assert wb["明细"]["C2"].value == 27.6
    assert wb.calculation.fullCalcOnLoad is True


@pytest.mark.parametrize("path,marker", [
    (CIRCULAR, "循环引用".encode()),
    (BROKEN, "断链".encode()),
    (UNSUPPORTED, "不支持".encode()),
])
def test_blocking_jobs_list_problems_and_refuse_export(client, path, marker):
    _upload(client, path)
    job_id = _job_id()
    r = client.post(f"/analyze/{job_id}", data={
        "summary_sheet": "布卷验收汇总",
        "weight_cells": "明细!C2",
    }, follow_redirects=True)
    assert marker in r.data
    assert "退回".encode() in r.data
    r = client.post(f"/jobs/{job_id}/export", data={"w_明细!C2": "99"},
                    follow_redirects=True)
    # 没有产生导出文件
    assert os.listdir(web.EXPORT_DIR) == []


def test_rejects_non_xlsx(client):
    r = client.post("/upload", data={"file": (io.BytesIO(b"abc"), "a.txt")},
                    content_type="multipart/form-data", follow_redirects=True)
    assert "仅支持 .xlsx".encode() in r.data


def test_bad_weight_coord_redirects(client):
    _upload(client, NORMAL)
    job_id = _job_id()
    r = client.post(f"/analyze/{job_id}", data={
        "summary_sheet": "布卷验收汇总",
        "weight_cells": "明细!not_a_coord",
    }, follow_redirects=True)
    assert "坐标有误".encode() in r.data
