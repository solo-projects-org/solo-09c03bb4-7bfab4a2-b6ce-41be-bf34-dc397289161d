"""新旧模板克重核对：规格校验、精确逐档核对、记录持久化、旧任务页展示、
试算换模板提示的触发条件，以及重新分析后的失效/恢复。"""

import json
import os
import re

import openpyxl
import pytest

from app import verify as V
from app import web

SAMPLES = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "samples", "generated")
OLD_PAIR = os.path.join(SAMPLES, "sample_template_old.xlsx")
NEW_PAIR = os.path.join(SAMPLES, "sample_template_new.xlsx")

OLD_SUMMARY = "旧模板汇总"
NEW_SUMMARY = "新模板汇总"
OLD_WEIGHTS = "旧模板明细!C2\n旧模板明细!C3\n旧模板明细!C4"
NEW_WEIGHTS = "新模板记录!B2\n新模板记录!B3\n新模板记录!B4"
OLD_W = "旧模板明细!C2"
OLD_F = "旧模板汇总!E2"
NEW_W = "新模板记录!B2"
NEW_F = "新模板汇总!C2"

SPEC = {"lower_g": "20000", "upper_g": "30000", "step_g": "1000"}

_JOB_RE = re.compile(rb"/analyze/([0-9a-f]{12})")


@pytest.fixture()
def client(tmp_path, monkeypatch):
    for name in ("JOB_DIR", "UPLOAD_DIR", "EXPORT_DIR", "VERIFY_DIR"):
        target = str(tmp_path / name.lower())
        os.makedirs(target, exist_ok=True)
        monkeypatch.setattr(web, name, target)
    monkeypatch.setattr(web, "VERIFY_FILE",
                         os.path.join(tmp_path / "verify_dir", "latest.json"))
    web.app.config["TESTING"] = True
    return web.app.test_client()


def _upload(client, path):
    with open(path, "rb") as fh:
        resp = client.post(
            "/upload",
            data={"file": (fh, os.path.basename(path))},
            content_type="multipart/form-data")
    m = _JOB_RE.search(resp.data)
    assert m, resp.data[:300]
    return m.group(1).decode()


def _setup_pair(client):
    old_id = _upload(client, OLD_PAIR)
    r = client.post(f"/analyze/{old_id}", data={
        "summary_sheet": OLD_SUMMARY, "weight_cells": OLD_WEIGHTS,
        "original_filename": "sample_template_old.xlsx"},
        follow_redirects=True)
    assert r.status_code == 200 and "校验通过".encode() in r.data

    new_id = _upload(client, NEW_PAIR)
    r = client.post(f"/analyze/{new_id}", data={
        "summary_sheet": NEW_SUMMARY, "weight_cells": NEW_WEIGHTS,
        "original_filename": "sample_template_new.xlsx"},
        follow_redirects=True)
    assert r.status_code == 200 and "校验通过".encode() in r.data
    return old_id, new_id


def _run_verify(client, old_id, new_id, **over):
    data = {
        "old_job": old_id, "new_job": new_id,
        "old_weight": OLD_W, "old_formula": OLD_F,
        "new_weight": NEW_W, "new_formula": NEW_F,
        **SPEC,
    }
    data.update(over)
    return client.post("/verify/run", data=data)


def _latest_record():
    with open(web.VERIFY_FILE, encoding="utf-8") as fh:
        return json.load(fh)


# ---------- 规格与精确运算单元 ----------

@pytest.mark.parametrize("lo,hi,step", [
    ("-1", "100", "10"), ("0", "100001", "10"), ("0", "100", "0"),
    ("0", "100", "-5"), ("100", "10", "10"), ("1.5", "100", "10"),
    ("0", "100.0", "10"), ("", "100", "10"), ("0", "100", "abc"),
])
def test_spec_validation_rejects_bad_input(lo, hi, step):
    with pytest.raises(V.SpecError):
        V.parse_spec(lo, hi, step)


def test_spec_tiers_enumeration():
    spec = V.parse_spec(0, 100000, 1)
    assert spec.tiers() == list(range(0, 100001))
    spec2 = V.parse_spec(20000, 30000, 1000)
    assert spec2.tiers() == list(range(20000, 30001, 1000))
    # 分度大于区间时只取下限一档
    assert V.parse_spec(24000, 24000, 1000).tiers() == [24000]


def test_match_tier_exact_kg_conversion():
    spec = V.parse_spec(20000, 30000, 1000)
    assert V.match_tier("25", spec) == 25000
    assert V.match_tier("25.00", spec) == 25000
    assert V.match_tier("20", spec) == 20000
    assert V.match_tier("30", spec) == 30000
    assert V.match_tier("25.6", spec) is None       # 源簿值不在秤档
    assert V.match_tier("25.5", spec) is None       # 非整克档
    assert V.match_tier("19", spec) is None
    assert V.match_tier("31", spec) is None
    # 非整分度倍数
    spec3 = V.parse_spec(0, 10000, 300)
    assert V.match_tier("3", spec3) == 3000
    assert V.match_tier("3.1", spec3) is None


def test_decimal_exactness_beats_float():
    """两个写法不同但数学等价的十进制公式，Decimal 核对应通过，float 会不等。"""
    assert (24.0 * 0.3) != (24.0 * 0.1 + 24.0 * 0.2)  # 前置事实：float 确有误差

    def wb_with(formula):
        wb = openpyxl.Workbook()
        s = wb.active
        s.title = "S"
        s["B2"] = 24.0
        s["A2"] = formula
        path = os.path.join(web.UPLOAD_DIR, f"x_{os.getpid()}_{abs(hash(formula))}.xlsx")
        wb.save(path)
        from app.analyze import analyze
        return analyze(path, "S", [("S", "B2")])

    ra = wb_with("=B2*0.3")
    rb = wb_with("=B2*0.1+B2*0.2")
    sa = V.SideRef("a", "a.xlsx", "S", ("S", "B2"), ("S", "A2"))
    sb = V.SideRef("b", "b.xlsx", "S", ("S", "B2"), ("S", "A2"))
    rep = V.run_check(ra, rb, sa, sb, V.parse_spec(24000, 24000, 1))
    assert rep["passed"] is True


# ---------- Web 全流程：对照样表 ----------

def test_verify_page_lists_eligible_pair(client):
    old_id, new_id = _setup_pair(client)
    r = client.get("/verify")
    assert r.status_code == 200
    assert "新旧模板克重核对".encode() in r.data
    assert old_id.encode() in r.data and new_id.encode() in r.data
    assert "sample_template_old.xlsx".encode() in r.data
    assert "sample_template_new.xlsx".encode() in r.data
    assert OLD_F.encode() in r.data and NEW_F.encode() in r.data


def test_pair_verify_passes_and_record_shown_on_old_job(client):
    old_id, new_id = _setup_pair(client)
    r = _run_verify(client, old_id, new_id)
    assert r.status_code == 200
    body = r.data.decode("utf-8")
    assert "通过".encode() in r.data
    assert "11" in body and "25000" in body  # 档位网格含 25000 g

    rec = _latest_record()
    assert rec["passed"] is True
    assert rec["tiers_total"] == 11
    assert rec["old"]["job_id"] == old_id
    assert rec["new"]["job_id"] == new_id
    assert rec["fingerprints"][old_id] and rec["fingerprints"][new_id]

    # 旧任务页展示最近核对记录
    r = client.get(f"/jobs/{old_id}")
    assert r.status_code == 200
    assert "最近一次完整核对".encode() in r.data
    assert "核对通过".encode() in r.data
    assert OLD_F.encode() in r.data
    assert f"/jobs/{new_id}".encode() in r.data

    # 明细页
    r = client.get("/verify/latest")
    assert r.status_code == 200
    assert "逐档核对明细".encode() in r.data


def test_invalid_input_keeps_previous_record(client):
    old_id, new_id = _setup_pair(client)
    r = _run_verify(client, old_id, new_id)
    assert r.status_code == 200
    first = _latest_record()
    first_id = first["id"]

    # 分度为 0 / 越界 / 小数 / 缺格：都应被退回且旧记录不动
    for over in (
        {"step_g": "0"},
        {"lower_g": "100001"},
        {"upper_g": "-1"},
        {"step_g": "1.5"},
        {"old_formula": ""},
        {"old_job": ""},
    ):
        r = _run_verify(client, old_id, new_id, **over)
        assert r.status_code == 302
        r2 = client.get("/verify")
        assert "上次完整核对记录已保留".encode() in r2.data
        cur = _latest_record()
        assert cur["id"] == first_id
        assert cur["params"] == {"lower_g": 20000, "upper_g": 30000, "step_g": 1000}


def test_same_job_rejected(client):
    old_id, _ = _setup_pair(client)
    r = _run_verify(client, old_id, old_id)
    assert r.status_code == 302
    r = client.get("/verify")
    assert "两个不同的复称任务".encode() in r.data
    assert not os.path.exists(web.VERIFY_FILE)


def test_bad_selection_rejected_and_record_kept(client):
    old_id, new_id = _setup_pair(client)
    _run_verify(client, old_id, new_id)
    first_id = _latest_record()["id"]
    r = _run_verify(client, old_id, new_id, old_weight="旧模板明细!C9")
    assert r.status_code == 302
    assert _latest_record()["id"] == first_id
    r = _run_verify(client, old_id, new_id, old_formula="旧模板明细!D2")  # 非汇总页
    assert r.status_code == 302
    assert _latest_record()["id"] == first_id


def test_interrupted_check_keeps_last_record(client, monkeypatch):
    old_id, new_id = _setup_pair(client)
    _run_verify(client, old_id, new_id)
    first_id = _latest_record()["id"]

    def boom(*a, **k):
        raise RuntimeError("simulated interruption")

    monkeypatch.setattr(V, "run_check", boom)
    r = _run_verify(client, old_id, new_id)
    assert r.status_code == 302
    r = client.get("/verify")
    assert "核对中断".encode() in r.data
    assert _latest_record()["id"] == first_id  # 未被覆盖


# ---------- 异常报告：最小异常读数 + 两边克重/出错格址 ----------

def _upload_workbook(client, path, summary, weights):
    jid = _upload(client, path)
    r = client.post(f"/analyze/{jid}", data={
        "summary_sheet": summary, "weight_cells": weights},
        follow_redirects=True)
    assert r.status_code == 200
    return jid


def test_mismatch_reports_minimum_bad_tier_and_both_values(client, tmp_path):
    # 旧侧把重量当毛重直接算；新侧减去皮重：第 0 档即分歧（最小异常读数）
    p_old = tmp_path / "mismatch_old.xlsx"
    wb = openpyxl.Workbook(); s = wb.active; s.title = "汇总"; d = wb.create_sheet("明细")
    d["A2"] = 25.6; d["B2"] = 1.2; d["C2"] = 100
    s["A2"] = "=明细!A2*1000*(1+0.085)/明细!C2"
    wb.save(p_old)

    p_new = tmp_path / "mismatch_new.xlsx"
    wb = openpyxl.Workbook(); s = wb.active; s.title = "汇总"; d = wb.create_sheet("明细")
    d["A2"] = 25.6; d["B2"] = 1.2; d["C2"] = 100
    s["A2"] = "=(明细!A2-明细!B2)*1000*(1+0.085)/明细!C2"
    wb.save(p_new)

    old_id = _upload_workbook(client, str(p_old), "汇总", "明细!A2")
    new_id = _upload_workbook(client, str(p_new), "汇总", "明细!A2")
    r = client.post("/verify/run", data={
        "old_job": old_id, "new_job": new_id,
        "old_weight": "明细!A2", "old_formula": "汇总!A2",
        "new_weight": "明细!A2", "new_formula": "汇总!A2",
        "lower_g": "0", "upper_g": "10000", "step_g": "1000"})
    assert r.status_code == 200
    body = r.data.decode()
    assert "未通过".encode() in r.data
    assert "0 g" in body and "最小异常读数" in body
    # 第 0 档：旧侧 0；新侧 (0-1.2)*1000*1.085/100 = -13.02
    assert "0" in body and "-13.02" in body

    rec = _latest_record()
    assert rec["passed"] is False
    assert rec["first_bad_tier_g"] == 0
    assert rec["old"]["value"] == "0"
    assert rec["new"]["value"] == "-13.02"
    # 失败的完整核对也展示在旧任务页
    r = client.get(f"/jobs/{old_id}")
    assert "核对未通过（最小异常 0 g）".encode() in r.data


def test_error_cell_address_reported(client, tmp_path):
    # 源簿值可正常计算（毛重 25.6 - 皮重 0.5），分析不阻断；
    # 但秤档扫到 500 g（注入 0.5 kg）时净重格为 0，克重公式除零，
    # 应在最小异常档 500 g 报告出错格址 汇总!A2。
    p = tmp_path / "divzero_tier.xlsx"
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "汇总"
    d = wb.create_sheet("明细")
    d["A2"] = 25.6   # 可改重量格（kg）
    d["B2"] = 0.5    # 皮重（kg）
    d["C2"] = "=A2-B2"
    s["A2"] = "=1000/明细!C2"
    wb.save(p)
    old_id = _upload_workbook(client, str(p), "汇总", "明细!A2")
    new_id = _upload_workbook(client, str(p), "汇总", "明细!A2")

    r = client.post("/verify/run", data={
        "old_job": old_id, "new_job": new_id,
        "old_weight": "明细!A2", "old_formula": "汇总!A2",
        "new_weight": "明细!A2", "new_formula": "汇总!A2",
        "lower_g": "0", "upper_g": "1000", "step_g": "500"})
    assert r.status_code == 200
    body = r.data.decode()
    assert "计算出错" in body
    assert "500 g" in body and "汇总!A2" in body and "除数为零" in body
    rec = _latest_record()
    assert rec["passed"] is False and rec["reason"] == "error"
    assert rec["first_bad_tier_g"] == 500
    assert rec["old"]["cell"] == "汇总!A2"
    assert rec["new"]["cell"] == "汇总!A2"


# ---------- 旧任务试算：换模板提示条件 ----------

def _recalc(client, old_id, c2, c3="30.4", c4="18.9", ajax=True):
    data = {"w_旧模板明细!C2": c2,
            "w_旧模板明细!C3": c3,
            "w_旧模板明细!C4": c4}
    headers = {"X-Requested-With": "XMLHttpRequest"} if ajax else {}
    return client.post(f"/jobs/{old_id}/recalc", data=data, headers=headers)


def test_hint_shown_on_passing_tier_with_other_weights_source(client):
    old_id, new_id = _setup_pair(client)
    _run_verify(client, old_id, new_id)  # 20000..30000 step 1000

    r = _recalc(client, old_id, "25")  # 25 kg = 25000 g，在秤档上
    assert r.status_code == 200
    hint = r.get_json()["hint"]
    assert hint is not None
    assert hint["tier_g"] == 25000
    assert new_id in hint["message"]
    assert NEW_F in hint["message"] and "sample_template_new.xlsx" in hint["message"]

    # 非 AJAX 备用页也显示提示
    r = _recalc(client, old_id, "25", ajax=False)
    assert r.status_code == 200
    assert "可换用该份新模板".encode() in r.data


def test_hint_absent_off_tier_or_other_weight_changed(client):
    old_id, new_id = _setup_pair(client)
    _run_verify(client, old_id, new_id)

    # 源簿值 25.6 kg 不在 20..30/1 档上
    assert _recalc(client, old_id, "25.6").get_json()["hint"] is None
    # 24 kg 是档位
    assert _recalc(client, old_id, "24").get_json()["hint"]["tier_g"] == 24000
    # 所核重量在档，但另一个重量格被改 → 不提示
    assert _recalc(client, old_id, "25", c3="31").get_json()["hint"] is None
    assert _recalc(client, old_id, "25", c4="20").get_json()["hint"] is None
    # 其它重量改回源值后恢复
    assert _recalc(client, old_id, "25").get_json()["hint"] is not None


def test_hint_only_when_record_passed(client):
    old_id, new_id = _setup_pair(client)
    # 未核对时无记录
    assert _recalc(client, old_id, "25").get_json()["hint"] is None

    # 先跑一次通过记录，再把记录篡改为未通过 → 提示关闭
    _run_verify(client, old_id, new_id)
    rec = _latest_record()
    rec["passed"] = False
    with open(web.VERIFY_FILE, "w", encoding="utf-8") as fh:
        json.dump(rec, fh, ensure_ascii=False)
    assert _recalc(client, old_id, "25").get_json()["hint"] is None


def test_reanalysis_invalidates_then_rerun_restores_hint(client):
    old_id, new_id = _setup_pair(client)
    _run_verify(client, old_id, new_id)
    assert _recalc(client, old_id, "25").get_json()["hint"] is not None

    # 旧任务重新分析（同一 job_id 覆盖 JSON）→ 记录指纹失效
    r = client.post(f"/analyze/{old_id}", data={
        "summary_sheet": OLD_SUMMARY, "weight_cells": OLD_WEIGHTS},
        follow_redirects=True)
    assert r.status_code == 200
    page = client.get(f"/jobs/{old_id}")
    assert "记录已失效".encode() in page.data
    assert "提示已关闭".encode() in page.data
    assert _recalc(client, old_id, "25").get_json()["hint"] is None

    # 新任务重新分析同样使记录失效
    _run_verify(client, old_id, new_id)  # 重新核对通过，恢复
    assert _recalc(client, old_id, "25").get_json()["hint"] is not None
    client.post(f"/analyze/{new_id}", data={
        "summary_sheet": NEW_SUMMARY, "weight_cells": NEW_WEIGHTS},
        follow_redirects=True)
    page = client.get(f"/jobs/{old_id}")
    assert "记录已失效".encode() in page.data
    assert _recalc(client, old_id, "25").get_json()["hint"] is None

    # 再次重新核对通过 → 提示恢复
    _run_verify(client, old_id, new_id)
    assert _recalc(client, old_id, "25").get_json()["hint"] is not None


def test_home_page_links_verify_and_pair_samples(client):
    _setup_pair(client)
    r = client.get("/")
    assert r.status_code == 200
    assert "/verify".encode() in r.data
    assert "sample_template_old.xlsx".encode() in r.data
    assert "sample_template_new.xlsx".encode() in r.data
    # 样表下载路由可用
    r = client.get("/samples/sample_template_old.xlsx")
    assert r.status_code == 200 and r.data[:2] == b"PK"
