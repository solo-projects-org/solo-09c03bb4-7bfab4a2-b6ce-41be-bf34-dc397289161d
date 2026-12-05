"""工作簿分析：依赖闭包、问题定位、受重量影响集合与重算求值。"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

import openpyxl

from . import formula as F

Key = Tuple[str, str]

# openpyxl 单元格 data_type 取值：
# n 数值 / f 公式 / s 文本 / b 布尔 / e 错误 / 空
TYPE_LABEL = {
    "n": "数值",
    "f": "公式",
    "s": "文本",
    "b": "布尔",
    "e": "错误值",
}


@dataclass
class Problem:
    kind: str  # unsupported | broken | circular | data
    location: str  # 工作表名!坐标
    message: str
    cycle: List[str] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {"kind": self.kind, "location": self.location,
                "message": self.message, "cycle": self.cycle}


@dataclass
class CellInfo:
    key: Key
    data_type: str
    formula: Optional[str]
    value: Any  # 数值/文本（公式格为缓存值，可能为 None）
    ast: Any = None
    deps: List[Key] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "sheet": self.key[0],
            "coord": self.key[1],
            "data_type": self.data_type,
            "formula": self.formula,
            "value": self.value if _json_safe(self.value) else str(self.value),
            "deps": [f"{s}!{c}" for s, c in self.deps],
        }


def _json_safe(v: Any) -> bool:
    return isinstance(v, (int, float, str, bool)) or v is None


def loc(key: Key) -> str:
    return f"{key[0]}!{key[1]}"


@dataclass
class AnalysisResult:
    source_path: str
    sheet_names: List[str]
    summary_sheet: str
    weight_keys: List[Key]
    cells: Dict[Key, CellInfo]
    required: Set[Key]
    live: Set[Key]
    problems: List[Problem]
    order: List[Key]  # 拓扑求值顺序
    values: Dict[Key, Any]  # 源簿当前缓存/常量值
    affected: List[Key]  # 受重量影响的公式格（供页面展示）

    def has_blocking(self) -> bool:
        return any(p.kind in ("unsupported", "broken", "circular", "data")
                   for p in self.problems)

    def to_dict(self) -> dict:
        return {
            "source_path": self.source_path,
            "sheet_names": self.sheet_names,
            "summary_sheet": self.summary_sheet,
            "weight_keys": [[s, c] for s, c in self.weight_keys],
            "cells": {loc(k): v.to_dict() for k, v in self.cells.items()},
            "required": sorted(loc(k) for k in self.required),
            "live": sorted(loc(k) for k in self.live),
            "problems": [p.to_dict() for p in self.problems],
            "order": [loc(k) for k in self.order],
            "values": {loc(k): v for k, v in self.values.items() if _json_safe(v)},
            "affected": [loc(k) for k in self.affected],
        }

    @classmethod
    def from_dict(cls, d: dict) -> "AnalysisResult":
        def key(s: str) -> Key:
            sheet, coord = s.split("!", 1)
            return sheet, coord
        cells: Dict[Key, CellInfo] = {}
        for sk, cd in d["cells"].items():
            info = CellInfo(key=key(sk), data_type=cd["data_type"],
                            formula=cd["formula"], value=cd["value"],
                            deps=[key(x) for x in cd["deps"]])
            # 只重解析受限语法内的公式；不支持/断链公式的问题已在 problems 中
            if info.formula and info.formula != "__array__":
                try:
                    info.ast, _ = F.parse_formula(info.formula, info.key[0])
                except F.FormulaError:
                    info.ast = None
            cells[info.key] = info
        return cls(
            source_path=d["source_path"],
            sheet_names=d["sheet_names"],
            summary_sheet=d["summary_sheet"],
            weight_keys=[tuple(x) for x in d["weight_keys"]],
            cells=cells,
            required={key(x) for x in d["required"]},
            live={key(x) for x in d["live"]},
            problems=[Problem(**p) for p in d["problems"]],
            order=[key(x) for x in d["order"]],
            values={key(k): v for k, v in d["values"].items()},
            affected=[key(x) for x in d["affected"]],
        )


def _iter_cells(ws) -> Dict[str, CellInfo]:
    """读取单个工作表的非空格。"""
    out: Dict[str, CellInfo] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            formula = None
            data_type = cell.data_type
            if data_type == "f":
                # openpyxl 对数组/共享公式返回 ArrayFormula 等对象
                raw = cell.value
                if isinstance(raw, str):
                    formula = raw
                else:
                    formula = getattr(raw, "text", None)
                    if formula is None:
                        data_type = "f"
                        out[cell.coordinate] = CellInfo(
                            key=(ws.title, cell.coordinate),
                            data_type="f", formula="__array__",
                            value=None)
                        continue
            out[cell.coordinate] = CellInfo(
                key=(ws.title, cell.coordinate),
                data_type=data_type, formula=formula, value=cell.value)
    return out


def analyze(source_path: str, summary_sheet: str,
            weight_keys: Sequence[Key]) -> AnalysisResult:
    wb_f = openpyxl.load_workbook(source_path, data_only=False)
    wb_v = openpyxl.load_workbook(source_path, data_only=True)
    if summary_sheet not in wb_f.sheetnames:
        raise ValueError(f"工作簿中不存在汇总页 {summary_sheet!r}")
    sheet_set = set(wb_f.sheetnames)

    cells: Dict[Key, CellInfo] = {}
    for ws in wb_f.worksheets:
        for coord, info in _iter_cells(ws).items():
            cells[info.key] = info
    values: Dict[Key, Any] = {}
    for ws in wb_v.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    values[(ws.title, cell.coordinate)] = cell.value

    # 汇总页全部非空格都是“所需单元格”
    required: Set[Key] = {
        key for key in cells
        if key[0] == summary_sheet
    }

    problems: List[Problem] = []

    # 校验重量格
    norm_weights: List[Key] = []
    for key_ in weight_keys:
        if key_[0] not in sheet_set:
            problems.append(Problem("broken", loc(key_),
                                    f"重量格所在工作表 {key_[0]!r} 不存在"))
            continue
        info = cells.get(key_)
        if info is None:
            problems.append(Problem("data", loc(key_), "重量格为空，无法复称修改"))
            continue
        if info.data_type == "f":
            problems.append(Problem("unsupported", loc(key_),
                                    "重量格不能是公式格，只能是数值格"))
        elif info.data_type != "n":
            problems.append(Problem(
                "data", loc(key_),
                f"重量格必须是数值，当前为{TYPE_LABEL.get(info.data_type, info.data_type)}格"))
        else:
            norm_weights.append(key_)
            required.add(key_)

    # 解析所需集合中所有公式，做 DFS 闭包
    parsed: Set[Key] = set()

    def ensure_parsed(k: Key) -> Optional[CellInfo]:
        info = cells.get(k)
        if info is None:
            return None
        if info.ast is not None or info.formula is None or k in parsed:
            return info
        parsed.add(k)
        if info.formula == "__array__":
            problems.append(Problem("unsupported", loc(k),
                                    "数组/共享公式不受支持（仅允许 A1 单格引用、数值与四则运算）"))
            return info
        try:
            ast, refs = F.parse_formula(info.formula, info.key[0])
        except F.BrokenLink as exc:
            problems.append(Problem("broken", loc(k), str(exc)))
            return info
        except F.FormulaError as exc:
            problems.append(Problem("unsupported", loc(k), str(exc)))
            return info
        info.ast = ast
        for sheet, coord in refs:
            if sheet is None:  # 同页引用
                sheet = k[0]
            if sheet not in sheet_set:
                problems.append(Problem(
                    "broken", loc(k),
                    f"引用了不存在的工作表 {sheet!r}（{sheet}!{coord}）"))
                continue
            dep = (sheet, coord)
            info.deps.append(dep)
        return info

    color: Dict[Key, int] = {}  # 0=访问中 1=完成
    order: List[Key] = []
    cycle_seen: Set[frozenset] = set()

    def dfs(start: Key, stack: List[Key]) -> None:
        color[start] = 0
        stack.append(start)
        required.add(start)
        info = ensure_parsed(start)
        if info is not None and info.deps:
            for dep in info.deps:
                state = color.get(dep)
                if state == 0:
                    idx = stack.index(dep)
                    cyc_nodes = tuple(stack[idx:])
                    identity = frozenset(cyc_nodes)
                    if identity not in cycle_seen:
                        cycle_seen.add(identity)
                        problems.append(Problem(
                            "circular", loc(dep),
                            "存在循环引用，无法确定重算顺序",
                            cycle=[loc(x) for x in (*cyc_nodes, dep)]))
                    continue
                if state == 1:
                    continue
                dfs(dep, stack)
        color[start] = 1
        stack.pop()
        order.append(start)

    for seed in list(required):
        if color.get(seed) is None:
            dfs(seed, [])

    # 受重量影响集合：重量格反向可达的公式格
    reverse: Dict[Key, List[Key]] = {}
    for k in required:
        info = cells.get(k)
        if info and info.deps:
            for dep in info.deps:
                reverse.setdefault(dep, []).append(k)
    live: Set[Key] = set(norm_weights)
    stack = list(norm_weights)
    while stack:
        cur = stack.pop()
        for parent in reverse.get(cur, []):
            if parent not in live:
                live.add(parent)
                stack.append(parent)
    # 只有公式格需要保留公式，数据格只是取值
    live = {k for k in live if cells.get(k) and cells[k].data_type == "f"}
    live.update(norm_weights)

    # 求值（当前重量值），定位文本参与算术等数据问题
    data_problem_seen: Set[Key] = set()
    # 参与循环的格不求值（循环问题已单独报告，避免噪音）
    cyclic: Set[Key] = set()
    for p in problems:
        if p.kind == "circular":
            for sk in p.cycle:
                sheet, coord = sk.split("!", 1)
                cyclic.add((sheet, coord))

    def resolver(sheet: str, coord: str) -> float:
        k = (sheet, coord)
        info = cells.get(k)
        if info is None:
            return 0.0  # 空单元格按 0 参与运算，Excel 行为一致
        if info.data_type == "f":
            if k in eval_cache:
                return eval_cache[k]
            raise F.EvalError("依赖尚未求值")
        raw = values.get(k, info.value)
        if isinstance(raw, bool) or info.data_type == "b":
            raise F.EvalError("引用了布尔值，无法参与算术运算")
        if isinstance(raw, (int, float)):
            return float(raw)
        if raw is None:
            return 0.0
        raise F.EvalError(f"引用了文本值 {str(raw)[:30]!r}，无法参与算术运算")

    eval_cache: Dict[Key, float] = {}
    for k in order:
        info = cells.get(k)
        if info is None or info.data_type != "f" or info.ast is None:
            continue
        if k in cyclic:
            continue
        if any(dep in cyclic for dep in info.deps):
            continue  # 依赖循环链的格同样无法求值，不重复报数据问题
        try:
            eval_cache[k] = F.evaluate(info.ast, resolver)
        except F.EvalError as exc:
            if k not in data_problem_seen:
                data_problem_seen.add(k)
                problems.append(Problem("data", loc(k), f"无法计算：{exc}"))

    # openpyxl 写出的簿或未在 Excel 中保存过的簿没有公式缓存值，
    # 用引擎自身的求值结果补齐，供导出时“折数值”使用。
    for k, val in eval_cache.items():
        if values.get(k) is None:
            values[k] = val

    problems.sort(key=lambda p: (p.kind, p.location))

    affected = [k for k in order if k in live and cells.get(k)
                and cells[k].data_type == "f"]

    return AnalysisResult(
        source_path=source_path,
        sheet_names=wb_f.sheetnames,
        summary_sheet=summary_sheet,
        weight_keys=norm_weights,
        cells=cells,
        required=required,
        live=live,
        problems=problems,
        order=order,
        values=values,
        affected=affected,
    )


def recalc(result: AnalysisResult, new_weights: Dict[Key, float]) -> Dict[Key, float]:
    """给定新重量值，按拓扑顺序重算受影响公式，返回全部 live 公式格的新值。"""
    cache: Dict[Key, float] = {}

    def resolver(sheet: str, coord: str) -> float:
        k = (sheet, coord)
        if k in new_weights:
            return float(new_weights[k])
        info = result.cells.get(k)
        if info is None:
            return 0.0
        if info.data_type == "f":
            if k in cache:
                return cache[k]
            if k in result.values and isinstance(result.values[k], (int, float)):
                return float(result.values[k])
            raise F.EvalError(f"{loc(k)} 缺少缓存值，无法重算")
        raw = new_weights.get(k, result.values.get(k, info.value))
        if isinstance(raw, bool) or info.data_type == "b":
            raise F.EvalError("引用了布尔值")
        if isinstance(raw, (int, float)):
            return float(raw)
        if raw is None:
            return 0.0
        raise F.EvalError(f"引用了文本值 {str(raw)[:30]!r}")

    out: Dict[Key, float] = {}
    for k in result.order:
        info = result.cells.get(k)
        if info is None or info.data_type != "f" or info.ast is None:
            continue
        try:
            val = F.evaluate(info.ast, resolver)
        except F.EvalError as exc:
            raise F.EvalError(f"{loc(k)} 重算失败：{exc}") from exc
        cache[k] = val
        if k in result.live:
            out[k] = val
    return out
