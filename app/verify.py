"""新旧复称模板的克重核对。

规则（对应需求）：
- 新旧两个复称任务各选一个“可改重量格”（单位 kg）和一个“汇总克重公式格”。
- 秤量参数为整数克：下限/上限都在 [0, 100000]，分度为正整数。
- 秤档 = 下限, 下限+分度, …，直到下一档超过上限（含不超过上限的最后一档）。
- 每档把“克 → 千克”的精确十进制值注入各自选定的重量格，其余输入沿用源簿。
- 公式仍只允许 app.formula 的受限语法；公式里的十进制字面量与数值格里的
  十进制数一律按 Decimal 精确值运算（不经过二进制 float）。
- 每档两边都能算出且克重相等才通过；遇到第一个异常档（最小异常读数）即停止，
  报告该档读数以及两边的克重值或出错格址。
"""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, getcontext
from typing import Any, Dict, List, Optional, Tuple

from . import formula as F
from .analyze import AnalysisResult, Key, loc

# Decimal 运算精度（有效数字）。样表中的十进制结果均为有限小数；
# 对除不尽的有理数保留足够多位，避免 float 级误差造成误判。
getcontext().prec = 60

MAX_GRAM = 100000


class SpecError(ValueError):
    """秤量上下限/分度录入有误。"""


class CellCalcError(F.EvalError):
    """某个公式格（或其引用的数值格）在精确求值时失败。"""

    def __init__(self, cell: Key, message: str):
        self.cell = cell
        super().__init__(f"{loc(cell)}：{message}")


@dataclass(frozen=True)
class ScaleSpec:
    lower_g: int
    upper_g: int
    step_g: int

    def tiers(self) -> List[int]:
        """从下限起每隔一个分度取一档，直到下一档超过上限。"""
        return list(range(self.lower_g, self.upper_g + 1, self.step_g))

    def tier_set(self) -> frozenset[int]:
        return frozenset(self.tiers())

    def to_dict(self) -> Dict[str, int]:
        return {"lower_g": self.lower_g, "upper_g": self.upper_g,
                "step_g": self.step_g}


def _parse_int_gram(text: Any, name: str) -> int:
    """严格解析“整数克”输入：不接受小数、科学计数法或空白以外的字符。"""
    if isinstance(text, int) and not isinstance(text, bool):
        value = text
    else:
        s = str(text).strip()
        if not s:
            raise SpecError(f"请填写{name}")
        # 只允许可选前导 + 与纯数字，拒绝 1.0 / 1e3 / 0x10 等
        if not all(ch.isdigit() for ch in s.lstrip("+")) or s.startswith("-"):
            raise SpecError(f"{name}必须是整数克（收到 {s!r}）")
        try:
            value = int(s)
        except ValueError as exc:  # pragma: no cover
            raise SpecError(f"{name}必须是整数克（收到 {s!r}）") from exc
    if value < 0 or value > MAX_GRAM:
        raise SpecError(f"{name}必须在 0 到 {MAX_GRAM} 克之间（收到 {value}）")
    return value


def parse_spec(lower: Any, upper: Any, step: Any) -> ScaleSpec:
    lower_g = _parse_int_gram(lower, "秤量下限")
    upper_g = _parse_int_gram(upper, "秤量上限")
    step_g = _parse_int_gram(step, "秤分度")
    if step_g <= 0:  # _parse_int_gram 已限制 >=0，这里额外保证“大于零”
        raise SpecError("秤分度必须大于零")
    if lower_g > upper_g:
        raise SpecError("秤量下限不能大于上限")
    return ScaleSpec(lower_g=lower_g, upper_g=upper_g, step_g=step_g)


# ---- 精确十进制求值 -------------------------------------------------------

def decimal_from_number_node(node: F.Num) -> Decimal:
    if node.text:
        try:
            return Decimal(node.text)
        except InvalidOperation:
            pass
    return Decimal(repr(node.value))


def decimal_from_source(value: Any) -> Decimal:
    """把源簿数值格/缓存值转成精确 Decimal。

    openpyxl 读出的十进制常量是 float（如 0.085），用其最短十进制表示
    （str）还原录入的十进制数；int 直接转换；None 按 0（Excel 空单元格行为）。
    """
    if value is None:
        return Decimal(0)
    if isinstance(value, bool):
        raise F.EvalError("引用了布尔值，无法参与算术运算")
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(str(value))
    if isinstance(value, Decimal):
        return value
    s = str(value).strip()
    try:
        return Decimal(s)
    except InvalidOperation as exc:
        raise F.EvalError(f"引用了非数值内容 {s[:30]!r}") from exc


def evaluate_decimal(node: object, resolver) -> Decimal:
    if isinstance(node, F.Num):
        return decimal_from_number_node(node)
    if isinstance(node, F.Ref):
        if node.sheet is None:  # pragma: no cover - 分析层总会补全
            raise F.EvalError("未补全工作表的引用")
        return resolver(node.sheet, node.coord)
    if isinstance(node, F.Neg):
        return -evaluate_decimal(node.operand, resolver)
    if isinstance(node, F.BinOp):
        left = evaluate_decimal(node.left, resolver)
        right = evaluate_decimal(node.right, resolver)
        if node.op == "+":
            return left + right
        if node.op == "-":
            return left - right
        if node.op == "*":
            return left * right
        if right == 0:
            raise F.EvalError("除数为零")
        return left / right
    raise F.EvalError("未知的公式节点")  # pragma: no cover


def eval_target_exact(result: AnalysisResult, target: Key,
                      overrides: Dict[Key, Decimal]) -> Decimal:
    """只求值 target 格的依赖闭包（带每档缓存），全部使用 Decimal。"""
    cache: Dict[Key, Decimal] = {}

    def const_value(k: Key) -> Decimal:
        info = result.cells.get(k)
        if info is None:
            return Decimal(0)  # 空单元格按 0 参与运算，与 Excel 一致
        if info.data_type == "f":
            # 公式格理论上走 formula 分支；到这里说明 AST 缺失
            cached = result.values.get(k)
            if isinstance(cached, (int, float)) and not isinstance(cached, bool):
                return Decimal(str(cached))
            raise CellCalcError(k, "公式无法在受限语法内精确求值")
        raw = info.value if info.value is not None else result.values.get(k)
        try:
            return decimal_from_source(raw)
        except F.EvalError as exc:
            raise CellCalcError(k, str(exc)) from exc

    def eval_key(k: Key) -> Decimal:
        if k in overrides:
            return overrides[k]
        if k in cache:
            return cache[k]
        info = result.cells.get(k)
        if info is None:
            return Decimal(0)
        if info.data_type != "f" or info.ast is None:
            val = const_value(k)
            cache[k] = val
            return val

        def resolver(sheet: str, coord: str) -> Decimal:
            return eval_key((sheet, coord))

        try:
            val = evaluate_decimal(info.ast, resolver)
        except CellCalcError:
            raise
        except F.EvalError as exc:
            raise CellCalcError(k, str(exc)) from exc
        cache[k] = val
        return val

    return eval_key(target)


def format_decimal(value: Decimal) -> str:
    """把 Decimal 渲染为不带指数、去掉多余尾零的可读十进制串。"""
    s = format(value, "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s or "0"


# ---- 核对流程 -------------------------------------------------------------

@dataclass
class SideRef:
    job_id: str
    filename: str
    summary_sheet: str
    weight: Key
    formula: Key

    def to_dict(self) -> Dict[str, Any]:
        return {
            "job_id": self.job_id,
            "filename": self.filename,
            "summary_sheet": self.summary_sheet,
            "weight": [self.weight[0], self.weight[1]],
            "formula": [self.formula[0], self.formula[1]],
            "weight_label": loc(self.weight),
            "formula_label": loc(self.formula),
        }


def _side_at_tier(result: AnalysisResult, side: SideRef,
                  tier_g: int) -> Dict[str, Any]:
    kg = Decimal(tier_g) / Decimal(1000)
    overrides = {side.weight: kg}
    try:
        value = eval_target_exact(result, side.formula, overrides)
    except CellCalcError as exc:
        return {"state": "error", "cell": loc(exc.cell), "message": str(exc)}
    except F.EvalError as exc:  # 兜底
        return {"state": "error", "cell": loc(side.formula),
                "message": str(exc)}
    return {"state": "ok", "value": format_decimal(value),
            "decimal": value}


def run_check(old_result: AnalysisResult, new_result: AnalysisResult,
              old_side: SideRef, new_side: SideRef,
              spec: ScaleSpec) -> Dict[str, Any]:
    """逐档核对，返回可 JSON 序列化的完整核对结果（不含记录元数据）。"""
    tiers = spec.tiers()
    checked = 0
    for tier_g in tiers:
        old_report = _side_at_tier(old_result, old_side, tier_g)
        new_report = _side_at_tier(new_result, new_side, tier_g)
        checked += 1

        old_bad = old_report["state"] == "error"
        new_bad = new_report["state"] == "error"
        mismatch = False
        if not old_bad and not new_bad:
            # 两侧都算出：按精确 Decimal 数值比较
            mismatch = Decimal(old_report["value"]) != Decimal(new_report["value"])

        if old_bad or new_bad or mismatch:
            return {
                "passed": False,
                "tiers_total": len(tiers),
                "tiers_checked": checked,
                "first_bad_tier_g": tier_g,
                "tier_kg": format_decimal(Decimal(tier_g) / Decimal(1000)),
                "old": {k: v for k, v in old_report.items() if k != "decimal"},
                "new": {k: v for k, v in new_report.items() if k != "decimal"},
                "reason": ("error" if (old_bad or new_bad) else "mismatch"),
            }

    return {
        "passed": True,
        "tiers_total": len(tiers),
        "tiers_checked": checked,
        "first_bad_tier_g": None,
        "old": {"state": "ok"},
        "new": {"state": "ok"},
        "reason": None,
    }


# ---- 旧任务试算时的换模板提示判定 ----------------------------------------

def match_tier(weight_text: Any, spec: ScaleSpec) -> Optional[int]:
    """把试算输入的千克重量精确映射到秤档克数；不在秤档上返回 None。"""
    if weight_text is None:
        return None
    if isinstance(weight_text, Decimal):
        d = weight_text
    else:
        s = str(weight_text).strip()
        if not s:
            return None
        try:
            d = Decimal(s)
        except InvalidOperation:
            return None
    grams = d * Decimal(1000)
    if grams != grams.to_integral_value():
        return None
    tier = int(grams)
    if tier < spec.lower_g or tier > spec.upper_g:
        return None
    if (tier - spec.lower_g) % spec.step_g != 0:
        return None
    return tier


def source_weight_decimal(result: AnalysisResult, key: Key) -> Decimal:
    info = result.cells.get(key)
    if info is not None and info.data_type == "n":
        return decimal_from_source(info.value)
    return decimal_from_source(result.values.get(key))


def compute_switch_hint(record: Dict[str, Any], old_result: AnalysisResult,
                        raw_weights: Dict[str, str]) -> Optional[Dict[str, Any]]:
    """判定旧任务试算后是否应提示“可换用新模板”。

    条件（全部满足）：
    1. 最近一次完整核对通过；
    2. 记录中的旧任务正是当前任务，且记录未因任一任务重新分析而失效
       （新鲜度由 Web 层校验后把 record["_fresh"] 置真，或直接传入）；
    3. 所核对的旧重量格本次新重量恰为某一通过秤档（kg↔g 精确换算）；
    4. 旧任务其余重量格仍全部是源簿值。
    """
    if not record.get("passed") or not record.get("_fresh"):
        return None
    spec = parse_spec(record["params"]["lower_g"],
                      record["params"]["upper_g"],
                      record["params"]["step_g"])
    old_sel = record["old"]
    sel_key: Key = (old_sel["weight"][0], old_sel["weight"][1])
    sel_loc = old_sel["weight_label"]

    raw_sel = raw_weights.get(sel_loc, "")
    if raw_sel is None or str(raw_sel).strip() == "":
        raw_sel = format_decimal(source_weight_decimal(old_result, sel_key))
    tier = match_tier(raw_sel, spec)
    if tier is None:
        return None

    for key in old_result.weight_keys:
        if key == sel_key:
            continue
        k_loc = loc(key)
        raw = raw_weights.get(k_loc, "")
        src = source_weight_decimal(old_result, key)
        if raw is None or str(raw).strip() == "":
            cur = src
        else:
            try:
                cur = Decimal(str(raw).strip())
            except InvalidOperation:
                return None
        if cur != src:
            return None

    return {
        "tier_g": tier,
        "weight_kg": format_decimal(Decimal(tier) / Decimal(1000)),
        "old_formula_label": old_sel["formula_label"],
        "new_job_id": record["new"]["job_id"],
        "new_filename": record["new"]["filename"],
        "new_formula_label": record["new"]["formula_label"],
        "new_weight_label": record["new"]["weight_label"],
        "message": (
            f"当前重量 {format_decimal(Decimal(tier) / Decimal(1000))} kg 正落在"
            f"核对通过的秤档 {tier} g 上，且其余重量均为源簿值；"
            f"同一卷布在新模板任务 {record['new']['job_id']}"
            f"（{record['new']['filename']}）的 {record['new']['formula_label']} "
            f"克重项核对一致，可换用该份新模板。"
        ),
    }
