"""pytest 测试：公式解析、分析定位、重算、导出结构。"""

import os

import openpyxl
import pytest

from app import formula as F
from app.analyze import analyze, loc, recalc
from app.exporter import export
SAMPLES = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "samples", "generated")
NORMAL = os.path.join(SAMPLES, "sample_fabric_rolls.xlsx")
CIRCULAR = os.path.join(SAMPLES, "sample_circular.xlsx")
BROKEN = os.path.join(SAMPLES, "sample_broken_link.xlsx")
UNSUPPORTED = os.path.join(SAMPLES, "sample_unsupported.xlsx")

WEIGHTS = [("明细", "C2"), ("明细", "C3"), ("明细", "C4")]


# ---------- 公式解析 ----------

@pytest.mark.parametrize("text,ref_count", [
    ("=A1+B2", 2),
    ("=明细!D2*1000*(1+参数!B1)/明细!E2", 3),
    ("='我的 表'!$C$3 - -2.5e1", 1),
    ("=((1+2)*3)-4/2", 0),
    ("=A1- -B2", 2),
])
def test_formula_accepted(text, ref_count):
    ast, refs = F.parse_formula(text, "汇总")
    assert len(refs) == ref_count


@pytest.mark.parametrize("text", [
    "=SUM(A1:A3)", "=A1^2", "=A1%", '=A1&"x"', "=A1=B1",
    "=A1*[2]Sheet!B1", "=#REF!+1", "=AVERAGE(A1,A2)",
    "=A1>", "={1,2}", "=Sheet1!", "=A1..B2",
])
def test_formula_rejected(text):
    with pytest.raises(F.FormulaError):
        F.parse_formula(text, "汇总")


def test_broken_external_and_ref_are_broken():
    with pytest.raises(F.BrokenLink):
        F.parse_formula("=[1]Sheet!A1", "汇总")
    with pytest.raises(F.BrokenLink):
        F.parse_formula("=#REF!", "汇总")


def test_render_quote_sheet():
    assert F.quote_sheet("明细") == "明细"
    assert F.quote_sheet("我的 表") == "'我的 表'"
    ast, _ = F.parse_formula("='我的 表'!A1+1", "汇总")
    assert F.render(ast, "其他页") == "'我的 表'!A1+1"
    ast, _ = F.parse_formula("=汇总!A1+1", "汇总")
    assert F.render(ast, "汇总") == "A1+1"


# ---------- 正常样表分析 ----------

def test_analyze_normal_no_blocking():
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    assert not r.has_blocking()
    assert r.problems == []
    # 重量格与沿链公式都 live
    live_locs = {loc(k) for k in r.live}
    assert "明细!C2" in live_locs
    assert "明细!D2" in live_locs
    assert "布卷验收汇总!C2" in live_locs
    assert "布卷验收汇总!E2" in live_locs
    # 参数页回潮率不随重量变化 → 非 live
    assert ("参数", "B1") not in r.live
    # 初始重算值与手算一致：净重 24.4，克重 = 24.4*1000*1.085/100
    assert r.values[("明细", "D2")] == pytest.approx(24.4)
    assert r.values[("布卷验收汇总", "E2")] == pytest.approx(
        24.4 * 1000 * 1.085 / 100)


def test_recalc_after_weight_change():
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    # R-001 毛重 25.6 → 27.6，皮重 1.2，长度 100
    new = {("明细", "C2"): 27.6, ("明细", "C3"): 30.4, ("明细", "C4"): 18.9}
    out = recalc(r, new)
    net = 27.6 - 1.2
    assert out[("明细", "D2")] == pytest.approx(net)
    assert out[("布卷验收汇总", "C2")] == pytest.approx(net)
    assert out[("布卷验收汇总", "E2")] == pytest.approx(
        net * 1000 * 1.085 / 100)
    # 其他卷不受影响
    assert out[("布卷验收汇总", "E3")] == pytest.approx(
        (30.4 - 1.0) * 1000 * 1.085 / 120)


# ---------- 阻断问题定位 ----------

def test_circular_detected_and_blocked():
    r = analyze(CIRCULAR, "布卷验收汇总", [("明细", "C2")])
    kinds = {p.kind for p in r.problems}
    assert "circular" in kinds
    cyc = next(p for p in r.problems if p.kind == "circular")
    assert cyc.location and len(cyc.cycle) >= 3
    # 循环场景只报循环本身，不产生“依赖尚未求值”之类的噪音数据问题
    assert all(p.kind == "circular" for p in r.problems)
    assert r.has_blocking()


def test_broken_link_detected_and_blocked():
    r = analyze(BROKEN, "布卷验收汇总", [("明细", "C2")])
    broken = [p for p in r.problems if p.kind == "broken"]
    assert broken
    assert any("旧版明细" in p.message for p in broken)
    locs = {p.location for p in broken}
    assert "布卷验收汇总!C2" in locs
    assert r.has_blocking()


def test_unsupported_formula_detected_and_blocked():
    r = analyze(UNSUPPORTED, "布卷验收汇总", [("明细", "C2")])
    bad = [p for p in r.problems if p.kind == "unsupported"]
    assert any(p.location == "布卷验收汇总!C5" for p in bad)
    assert r.has_blocking()


def test_export_refused_when_blocking(tmp_path):
    r = analyze(CIRCULAR, "布卷验收汇总", [("明细", "C2")])
    with pytest.raises(ValueError):
        export(r, {}, str(tmp_path / "x.xlsx"))


def test_weight_cell_validation(tmp_path):
    r = analyze(NORMAL, "布卷验收汇总", [
        ("明细", "D2"),   # 公式格
        ("参数", "A1"),   # 文本格
        ("明细", "Z99"),  # 空格
    ])
    msgs = {p.location: p for p in r.problems}
    assert msgs["明细!D2"].kind == "unsupported"
    assert msgs["参数!A1"].kind == "data"
    assert msgs["明细!Z99"].kind == "data"
    assert r.weight_keys == []  # 没有合法重量格
    assert r.has_blocking()


# ---------- 导出结构 ----------

def test_export_structure_and_live_chain(tmp_path):
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    new = {("明细", "C2"): 27.6, ("明细", "C3"): 30.4, ("明细", "C4"): 18.9}
    out_path = str(tmp_path / "out.xlsx")
    export(r, new, out_path)

    wb = openpyxl.load_workbook(out_path, data_only=False)
    # 只保留汇总页 + 重算所需的明细页；参数页非 live，被剔除
    assert wb.sheetnames == ["布卷验收汇总", "明细"]

    s = wb["布卷验收汇总"]
    # live 公式保留，且参数页引用已折成数值常量（折叠值带括号，优先级不变）
    e2 = s["E2"].value
    assert e2.startswith("=")
    assert "参数" not in e2                        # 参数页整页剔除
    assert "明细!D2" in e2                         # 净重 live 引用保留
    assert "明细!E2" not in e2 and "100" in e2     # 长度非 live，折成常量
    assert "0.085" in e2 and "1000" in e2          # 回潮率已折成数值
    # 用引擎重新解析该公式，结果应与手算一致
    ast, _ = F.parse_formula(e2, "布卷验收汇总")
    env = {("明细", "D2"): 27.6 - 1.2}
    assert F.evaluate(ast, lambda sh, co: env[(sh, co)]) == pytest.approx(
        (27.6 - 1.2) * 1000 * 1.085 / 100)
    # 回潮率格原是公式 =参数!B1，参数页剔除后折成带括号常量公式
    assert s["D2"].value == "=(0.085)"
    # 汇总页同页公式保留（非 live 也保留公式，仅折非 live 引用）
    assert s["C5"].value == "=C2+C3+C4"   # 全 live 引用，公式原样
    assert s["B5"].value.startswith("=")  # 非 live 引用折常量，仍是公式
    assert "100" in s["B5"].value and "B" not in s["B5"].value
    # 非公式内容保留
    assert s["F2"].value == "待复称"

    d = wb["明细"]
    # 支撑页只写 live 格：C2..C4 重量、D2..D4 净重；皮重/长度/卷号均不 live
    written = {c.coordinate for row in d.iter_rows() for c in row if c.value is not None}
    assert written == {"C2", "C3", "C4", "D2", "D3", "D4"}
    assert d["C2"].value == 27.6                 # 新重量
    # B2 非 live，已折成带括号常量 1.2
    assert d["D2"].value == "=C2-(1.2)"
    assert d["D3"].value == "=C3-(1)"
    # 重解析确认支撑页公式语义
    ast2, _ = F.parse_formula(d["D2"].value, "明细")
    assert F.evaluate(ast2, lambda sh, co: {("明细", "C2"): 27.6}[(sh, co)]) == pytest.approx(26.4)

    # 打开时全量重算
    assert wb.calculation.fullCalcOnLoad is True


def test_export_roundtrip_recalc_engine(tmp_path):
    """导出公式链在引擎侧按新重量重新求值，验证联动数值正确。"""
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    new = {("明细", "C2"): 27.6, ("明细", "C3"): 33.0, ("明细", "C4"): 20.0}
    out_path = str(tmp_path / "out.xlsx")
    export(r, new, out_path)

    # 以导出簿为新的输入再分析一次，确认公式可被解析、无问题
    r2 = analyze(out_path, "布卷验收汇总", WEIGHTS)
    assert not r2.has_blocking()
    vals = recalc(r2, new)
    # 克重 = 净重*1000*(1+0.085)/长度/1
    assert vals[("布卷验收汇总", "E2")] == pytest.approx(
        (27.6 - 1.2) * 1000 * 1.085 / 100 / 1)
    assert vals[("布卷验收汇总", "E3")] == pytest.approx(
        (33.0 - 1.0) * 1000 * 1.085 / 120 / 1)
