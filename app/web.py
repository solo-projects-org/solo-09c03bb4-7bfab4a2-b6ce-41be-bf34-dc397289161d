"""Flask Web 入口：上传 → 选汇总页/重量格 → 改重量重算 → 导出；
以及新旧复称任务的克重逐档核对（/verify）与换模板提示。"""

from __future__ import annotations

import hashlib
import json
import os
import uuid
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

from flask import (Flask, abort, flash, jsonify, redirect, render_template,
                   request, send_file, send_from_directory, url_for)
from werkzeug.utils import secure_filename

from . import formula as F
from . import verify as V
from .analyze import AnalysisResult, Key, analyze, loc, recalc
from .exporter import export

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUNTIME_DIR = os.environ.get("APP_RUNTIME", os.path.join(BASE_DIR, "..", "runtime"))
UPLOAD_DIR = os.path.join(RUNTIME_DIR, "uploads")
JOB_DIR = os.path.join(RUNTIME_DIR, "jobs")
EXPORT_DIR = os.path.join(RUNTIME_DIR, "exports")
VERIFY_DIR = os.path.join(RUNTIME_DIR, "verify")
VERIFY_FILE = os.path.join(VERIFY_DIR, "latest.json")
SAMPLE_DIR = os.path.join(BASE_DIR, "..", "samples", "generated")
MAX_MB = 20

for d in (UPLOAD_DIR, JOB_DIR, EXPORT_DIR, VERIFY_DIR):
    os.makedirs(d, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("APP_SECRET", "dev-secret-change-me")
app.config["MAX_CONTENT_LENGTH"] = MAX_MB * 1024 * 1024

KIND_LABEL = {
    "unsupported": "不支持的公式",
    "broken": "断链引用",
    "circular": "循环引用",
    "data": "数据问题",
}


def _job_path(job_id: str) -> str:
    return os.path.join(JOB_DIR, f"{job_id}.json")


def save_job(job_id: str, result: AnalysisResult,
             original_filename: Optional[str] = None) -> None:
    payload = {"id": job_id, "result": result.to_dict()}
    if original_filename:
        payload["filename"] = original_filename
    with open(_job_path(job_id), "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=1)


def load_job_data(job_id: str) -> Dict[str, Any]:
    path = _job_path(job_id)
    if not os.path.exists(path):
        abort(404, description="任务不存在或已过期")
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def load_job(job_id: str) -> AnalysisResult:
    return AnalysisResult.from_dict(load_job_data(job_id)["result"])


def job_display_filename(job_id: str, data: Optional[Dict[str, Any]] = None) -> str:
    """任务对应的源簿文件名：优先记录上传时原名，否则从落盘文件名还原。"""
    if data is None:
        try:
            data = load_job_data(job_id)
        except Exception:  # noqa: BLE001
            data = {}
    name = data.get("filename") if isinstance(data, dict) else None
    if name:
        return str(name)
    source = (data or {}).get("result", {}).get("source_path", "")
    base = os.path.basename(source)
    prefix = job_id + "_"
    return base[len(prefix):] if base.startswith(prefix) else base or job_id


def job_file_hash(job_id: str) -> Optional[str]:
    path = _job_path(job_id)
    if not os.path.exists(path):
        return None
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def load_latest_record() -> Optional[Dict[str, Any]]:
    if not os.path.exists(VERIFY_FILE):
        return None
    try:
        with open(VERIFY_FILE, "r", encoding="utf-8") as fh:
            rec = json.load(fh)
        if not isinstance(rec, dict) or "old" not in rec or "new" not in rec:
            return None
        return rec
    except (json.JSONDecodeError, OSError):
        # 记录损坏时不影响页面其余功能；视为没有上次记录
        return None


def save_latest_record(rec: Dict[str, Any]) -> None:
    """原子写入最近一次完整核对；写入失败时旧记录保持不变。"""
    os.makedirs(os.path.dirname(VERIFY_FILE), exist_ok=True)
    tmp = VERIFY_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(rec, fh, ensure_ascii=False, indent=1)
    os.replace(tmp, VERIFY_FILE)


def record_is_fresh(rec: Optional[Dict[str, Any]]) -> bool:
    """记录中两个任务的 JSON 自核对后未被重新分析改写。"""
    if not rec:
        return False
    fps = rec.get("fingerprints") or {}
    for job_id in (rec["old"]["job_id"], rec["new"]["job_id"]):
        if job_file_hash(job_id) != fps.get(job_id):
            return False
    return True


def parse_key_loc(text: str) -> Key:
    """解析 'Sheet!A1'（也接受默认页写法由调用方补默认页）为 (sheet, coord)。"""
    text = text.strip()
    if "!" in text:
        sheet, coord = text.rsplit("!", 1)
        sheet = sheet.strip().strip("'")
    else:
        raise ValueError(f"{text!r} 缺少工作表前缀（应为 工作表!坐标）")
    return sheet, parse_coord(coord)


def parse_coord(text: str) -> str:
    text = text.strip().upper().replace("$", "")
    if not text:
        raise ValueError("坐标为空")
    m = F._CELL_RE.match(text)
    if not m:
        raise ValueError(f"{text!r} 不是合法的 A1 坐标（如 B2、C10）")
    coord = f"{m.group(1)}{m.group(2)}"
    if F.col_to_index(m.group(1)) > F.MAX_COL or int(m.group(2)) > F.MAX_ROW:
        raise ValueError(f"{text} 超出工作表范围")
    return coord


def parse_weight_input(text: str, default_sheet: str) -> List[Key]:
    keys: List[Key] = []
    for line in text.replace("，", ",").replace("；", "\n").replace(";", "\n").splitlines():
        line = line.strip()
        if not line:
            continue
        if "!" in line:
            sheet, coord = line.rsplit("!", 1)
            sheet = sheet.strip().strip("'")
        else:
            sheet, coord = default_sheet, line
        keys.append((sheet, parse_coord(coord)))
    # 去重保序
    seen = set()
    uniq = []
    for k in keys:
        if k not in seen:
            seen.add(k)
            uniq.append(k)
    return uniq


@app.get("/")
def index():
    jobs = []
    for name in sorted(os.listdir(JOB_DIR), reverse=True)[:10]:
        if name.endswith(".json"):
            try:
                with open(os.path.join(JOB_DIR, name), encoding="utf-8") as fh:
                    d = json.load(fh)
                r = d["result"]
                jobs.append({
                    "id": d["id"],
                    "summary": r["summary_sheet"],
                    "blocked": any(p["kind"] in ("unsupported", "broken",
                                                 "circular", "data")
                                   for p in r["problems"]),
                    "problems": len(r["problems"]),
                })
            except (json.JSONDecodeError, KeyError):
                continue
    samples = []
    if os.path.isdir(SAMPLE_DIR):
        samples = sorted(f for f in os.listdir(SAMPLE_DIR) if f.endswith(".xlsx"))
    return render_template("index.html", jobs=jobs, samples=samples)


@app.post("/upload")
def upload():
    f = request.files.get("file")
    if not f or not f.filename:
        flash("请先选择一个 .xlsx 文件", "error")
        return redirect(url_for("index"))
    if not f.filename.lower().endswith(".xlsx"):
        flash("仅支持 .xlsx 格式（请在 Excel 中另存为 xlsx 后上传）", "error")
        return redirect(url_for("index"))
    job_id = uuid.uuid4().hex[:12]
    safe = secure_filename(f.filename) or "workbook.xlsx"
    path = os.path.join(UPLOAD_DIR, f"{job_id}_{safe}")
    f.save(path)
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
    except Exception as exc:  # noqa: BLE001
        os.remove(path)
        flash(f"无法读取该 xlsx 文件：{exc}", "error")
        return redirect(url_for("index"))
    return render_template("setup.html", job_id=job_id,
                           filename=f.filename, sheets=names)


@app.post("/analyze/<job_id>")
def do_analyze(job_id):
    summary = request.form.get("summary_sheet", "").strip()
    weight_text = request.form.get("weight_cells", "")
    original_filename = request.form.get("original_filename", "").strip()
    uploads = [n for n in os.listdir(UPLOAD_DIR) if n.startswith(job_id + "_")]
    if not uploads:
        abort(404, description="上传文件已不存在")
    source_path = os.path.join(UPLOAD_DIR, uploads[0])
    try:
        weight_keys = parse_weight_input(weight_text, summary)
    except ValueError as exc:
        flash(f"重量格坐标有误：{exc}", "error")
        return redirect(url_for("index"))
    if not weight_keys:
        flash("请至少指定一个可改的重量格", "error")
        return redirect(url_for("index"))
    result = analyze(source_path, summary, weight_keys)
    save_job(job_id, result, original_filename=original_filename or None)
    return redirect(url_for("job_view", job_id=job_id))


@app.get("/jobs/<job_id>/reanalyze")
def reanalyze_form(job_id):
    """重新分析已有任务：预填上次的汇总页与重量格，提交后覆盖同一任务。"""
    data = load_job_data(job_id)
    result = AnalysisResult.from_dict(data["result"])
    weight_text = "\n".join(loc(k) for k in result.weight_keys)
    filename = job_display_filename(job_id, data)
    return render_template(
        "setup.html", job_id=job_id, filename=filename,
        sheets=result.sheet_names,
        original_filename=data.get("filename") or filename,
        prefill_summary=result.summary_sheet,
        prefill_weights=weight_text)


@app.get("/jobs/<job_id>")
def job_view(job_id):
    result = load_job(job_id)
    blocked = result.has_blocking()
    weights = []
    for k in result.weight_keys:
        info = result.cells.get(k)
        weights.append({
            "key": loc(k), "coord": k[1], "sheet": k[0],
            "current": result.values.get(k, info.value if info else None),
        })
    affected = []
    for k in result.affected:
        info = result.cells[k]
        affected.append({
            "key": loc(k), "coord": k[1], "sheet": k[0],
            "formula": info.formula,
            "current": result.values.get(k),
        })

    # 最近一次完整核对：仅当本任务是记录中的“旧任务”时在本页展示
    rec = load_latest_record()
    verify_rec = rec if rec and rec.get("old", {}).get("job_id") == job_id else None
    verify_fresh = record_is_fresh(verify_rec) if verify_rec else False
    hint = None
    checked_key = None
    if verify_rec:
        checked_key = verify_rec["old"]["formula_label"]
        if verify_fresh and verify_rec.get("passed"):
            raw_weights = {
                loc(k): str(result.values.get(k, result.cells[k].value
                                                 if k in result.cells else ""))
                for k in result.weight_keys
            }
            fresh_rec = dict(verify_rec)
            fresh_rec["_fresh"] = True
            try:
                hint = V.compute_switch_hint(fresh_rec, result, raw_weights)
            except (ValueError, F.EvalError):
                hint = None

    return render_template(
        "job.html",
        job_id=job_id,
        r=result,
        blocked=blocked,
        kind_label=KIND_LABEL,
        weights=weights,
        affected=affected,
        initial=json.dumps({loc(k): result.values.get(k) for k in result.weight_keys},
                           ensure_ascii=False),
        verify_rec=verify_rec,
        verify_fresh=verify_fresh,
        verify_hint=hint,
        checked_key=checked_key,
    )


def _read_new_weights(result: AnalysisResult) -> Dict[Key, float]:
    new: Dict[Key, float] = {}
    for k in result.weight_keys:
        raw = request.form.get("w_" + loc(k), "").strip()
        if raw == "":
            new[k] = float(result.values.get(k, 0) or 0)
            continue
        try:
            val = float(raw)
        except ValueError:
            raise ValueError(f"{loc(k)} 的新重量 {raw!r} 不是数字")
        if val < 0:
            raise ValueError(f"{loc(k)} 的新重量不能为负数")
        new[k] = val
    return new


@app.post("/jobs/<job_id>/recalc")
def do_recalc(job_id):
    result = load_job(job_id)
    if result.has_blocking():
        flash("该任务存在阻断性问题，请先处理后再重算", "error")
        return redirect(url_for("job_view", job_id=job_id))
    try:
        new_weights = _read_new_weights(result)
        values = recalc(result, new_weights)
    except (ValueError, F.EvalError) as exc:
        flash(f"重算失败：{exc}", "error")
        return redirect(url_for("job_view", job_id=job_id))

    # 换模板提示：仅当本任务是最近一次通过核对的“旧任务”、记录仍新鲜，
    # 且本次提交的所核重量恰在通过秤档、其余重量仍是源簿值时给出。
    hint = None
    rec = load_latest_record()
    if rec and rec.get("old", {}).get("job_id") == job_id and record_is_fresh(rec):
        raw_weights = {
            loc(k): request.form.get("w_" + loc(k), "") for k in result.weight_keys
        }
        fresh_rec = dict(rec)
        fresh_rec["_fresh"] = True
        try:
            hint = V.compute_switch_hint(fresh_rec, result, raw_weights)
        except (ValueError, F.EvalError):
            hint = None

    payload = {
        "weights": {loc(k): v for k, v in new_weights.items()},
        "results": {loc(k): v for k, v in values.items()},
        "hint": hint,
    }
    if request.headers.get("X-Requested-With") == "XMLHttpRequest":
        return jsonify(payload)
    return render_template("recalc.html", job_id=job_id, payload=payload, hint=hint)


@app.post("/jobs/<job_id>/export")
def do_export(job_id):
    result = load_job(job_id)
    if result.has_blocking():
        flash("存在循环、断链或不支持的公式，本次导出已退回（详见问题清单）", "error")
        return redirect(url_for("job_view", job_id=job_id))
    try:
        new_weights = _read_new_weights(result)
    except ValueError as exc:
        flash(str(exc), "error")
        return redirect(url_for("job_view", job_id=job_id))
    out_name = f"复称导出_{job_id}.xlsx"
    out_path = os.path.join(EXPORT_DIR, out_name)
    try:
        export(result, new_weights, out_path)
    except (ValueError, F.EvalError) as exc:
        flash(f"导出失败：{exc}", "error")
        return redirect(url_for("job_view", job_id=job_id))
    return send_file(out_path, as_attachment=True, download_name=out_name)


@app.get("/samples/<path:filename>")
def sample_file(filename):
    return send_from_directory(os.path.abspath(SAMPLE_DIR), filename,
                               as_attachment=True)


# ---------------------------------------------------------------------------
# 新旧模板克重核对
# ---------------------------------------------------------------------------

def _gram_columns(result: AnalysisResult) -> set:
    """汇总页第 1 行表头中含“克重”的列字母集合。"""
    cols = set()
    for (sheet, coord), info in result.cells.items():
        if sheet != result.summary_sheet or not isinstance(info.value, str):
            continue
        m = F._CELL_RE.match(coord)
        if not m or int(m.group(2)) != 1:
            continue
        if "克重" in info.value:
            cols.add(m.group(1).upper())
    return cols


def build_verify_jobs() -> List[Dict[str, Any]]:
    """列出可参与核对的任务（无阻断问题、有合法重量格、汇总页有公式格）。"""
    jobs: List[Dict[str, Any]] = []
    if not os.path.isdir(JOB_DIR):
        return jobs
    names = [n for n in os.listdir(JOB_DIR) if n.endswith(".json")]
    names.sort(key=lambda n: os.path.getmtime(os.path.join(JOB_DIR, n)), reverse=True)
    for name in names:
        job_id = name[:-5]
        try:
            data = load_job_data(job_id)
            result = AnalysisResult.from_dict(data["result"])
        except (json.JSONDecodeError, KeyError, ValueError):
            continue
        if result.has_blocking() or not result.weight_keys:
            continue
        gram_cols = _gram_columns(result)
        formulas = []
        for key, info in result.cells.items():
            if key[0] != result.summary_sheet:
                continue
            if info.data_type != "f" or info.ast is None:
                continue
            col = "".join(ch for ch in key[1] if ch.isalpha())
            formulas.append({
                "key": loc(key),
                "formula": info.formula or "",
                "current": result.values.get(key),
                "gram": col.upper() in gram_cols,
            })
        if not formulas:
            continue
        weights = [{
            "key": loc(k),
            "current": result.values.get(k),
        } for k in result.weight_keys]
        jobs.append({
            "id": job_id,
            "filename": job_display_filename(job_id, data),
            "summary": result.summary_sheet,
            "weights": weights,
            "formulas": formulas,
        })
    return jobs


@app.get("/verify")
def verify_page():
    jobs = build_verify_jobs()
    jobs_json = json.dumps(jobs, ensure_ascii=False).replace("<", "\\u003c") \
        .replace(">", "\\u003e")
    rec = load_latest_record()
    return render_template(
        "verify.html",
        jobs=jobs,
        jobs_json=jobs_json,
        rec=rec,
        rec_fresh=record_is_fresh(rec) if rec else False,
        preselect_old=request.args.get("old_job", ""),
        preselect_new=request.args.get("new_job", ""),
        default_spec={"lower_g": 20000, "upper_g": 30000, "step_g": 1000},
    )


@app.get("/verify/latest")
def verify_latest():
    rec = load_latest_record()
    if rec is None:
        flash("还没有完整核对记录，请先选择新旧任务发起核对", "error")
        return redirect(url_for("verify_page"))
    return render_template("verify_result.html", rec=rec,
                            fresh=record_is_fresh(rec))


@app.post("/verify/run")
def verify_run():
    rec: Optional[Dict[str, Any]] = None
    try:
        old_jid = request.form.get("old_job", "").strip()
        new_jid = request.form.get("new_job", "").strip()
        old_w_loc = request.form.get("old_weight", "").strip()
        old_f_loc = request.form.get("old_formula", "").strip()
        new_w_loc = request.form.get("new_weight", "").strip()
        new_f_loc = request.form.get("new_formula", "").strip()
        spec = V.parse_spec(request.form.get("lower_g"),
                            request.form.get("upper_g"),
                            request.form.get("step_g"))
        if not all([old_jid, new_jid, old_w_loc, old_f_loc,
                   new_w_loc, new_f_loc]):
            raise ValueError("请为旧、新两个任务各选择一个可改重量格和一个汇总克重公式格")
        if old_jid == new_jid:
            raise ValueError("旧任务与新任务必须是两个不同的复称任务")

        r_old = load_job(old_jid)
        r_new = load_job(new_jid)
        if r_old.has_blocking() or r_new.has_blocking():
            raise ValueError("所选任务存在循环/断链/不支持公式等阻断问题，不能参与核对")

        old_w = parse_key_loc(old_w_loc)
        new_w = parse_key_loc(new_w_loc)
        old_f = parse_key_loc(old_f_loc)
        new_f = parse_key_loc(new_f_loc)

        if old_w not in r_old.weight_keys:
            raise ValueError(f"旧任务重量格 {old_w_loc} 不在该任务分析选定的可改重量格中")
        if new_w not in r_new.weight_keys:
            raise ValueError(f"新任务重量格 {new_w_loc} 不在该任务分析选定的可改重量格中")

        def _check_formula(result: AnalysisResult, key: Key, role: str) -> None:
            info = result.cells.get(key)
            if info is None:
                raise ValueError(f"{role}汇总克重格 {loc(key)} 在源簿中不存在")
            if key[0] != result.summary_sheet:
                raise ValueError(f"{role}克重公式格必须位于汇总页 {result.summary_sheet!r}")
            if info.data_type != "f" or info.ast is None:
                raise ValueError(f"{role}克重格 {loc(key)} 不是可计算的受限公式格")

        _check_formula(r_old, old_f, "旧任务")
        _check_formula(r_new, new_f, "新任务")

        old_side = V.SideRef(
            job_id=old_jid, filename=job_display_filename(old_jid),
            summary_sheet=r_old.summary_sheet, weight=old_w, formula=old_f)
        new_side = V.SideRef(
            job_id=new_jid, filename=job_display_filename(new_jid),
            summary_sheet=r_new.summary_sheet, weight=new_w, formula=new_f)

        # run_check 内部已逐档捕获求值错误并形成“完整核对结果”；
        # 只有流程本身抛异常才属于“核对中断”，此时不覆盖旧记录。
        report = V.run_check(r_old, r_new, old_side, new_side, spec)
        old_entry = {**old_side.to_dict(), **report["old"]}
        new_entry = {**new_side.to_dict(), **report["new"]}
        rec = {
            "id": "chk_" + uuid.uuid4().hex[:10],
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "params": spec.to_dict(),
            "tiers": spec.tiers(),
            "old": old_entry,
            "new": new_entry,
            "passed": report["passed"],
            "tiers_total": report["tiers_total"],
            "tiers_checked": report["tiers_checked"],
            "first_bad_tier_g": report["first_bad_tier_g"],
            "tier_kg": report.get("tier_kg"),
            "reason": report["reason"],
            "fingerprints": {
                old_jid: job_file_hash(old_jid),
                new_jid: job_file_hash(new_jid),
            },
        }
        save_latest_record(rec)
    except (ValueError, F.FormulaError) as exc:
        flash(f"核对录入有误或未能完成：{exc}。上次完整核对记录已保留。", "error")
        return redirect(url_for("verify_page"))
    except Exception as exc:  # noqa: BLE001 - 核对中断必须保留上次记录
        app.logger.exception("verify run interrupted")
        flash(f"核对中断：{exc}。上次完整核对记录已保留。", "error")
        return redirect(url_for("verify_page"))

    return render_template("verify_result.html", rec=rec, fresh=True)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "8000")))
