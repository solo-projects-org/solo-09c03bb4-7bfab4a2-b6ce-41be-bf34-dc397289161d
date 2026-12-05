"""导出精简工作簿。

规则：
- 汇总页完整保留（值/公式、基础格式、列宽、合并格、冻结窗格）。
- 其余页只保留“随重量变化（live）”的公式格与重量格。
- 所有公式保留公式形态：live 引用保持单元格引用并继续联动；
  非 live 引用折成源簿已算好的数值（渲染为带括号常量，保持运算优先级）。
- 输出簿设置 fullCalcOnLoad，Excel/WPS 打开即重算。
"""

from __future__ import annotations

from copy import copy
from typing import Dict, Tuple

import openpyxl

from . import formula as F
from .analyze import AnalysisResult, loc

KeyT = Tuple[str, str]


class _FoldedNum(F.Num):
    """由非 live 引用折成的数值，渲染时必须带括号以保持运算优先级。"""


def _rewrite(node, result: AnalysisResult):
    if isinstance(node, F.Num):
        return node
    if isinstance(node, F.Ref):
        sheet = node.sheet  # 解析阶段已补全
        key = (sheet, node.coord)
        if key in result.live:
            return F.Ref(sheet, node.coord)
        val = result.values.get(key)
        if not isinstance(val, (int, float)) or isinstance(val, bool):
            raise F.EvalError(
                f"{loc(key)} 无法折成数值（不是数字），请检查源簿问题列表")
        return _FoldedNum(float(val))
    if isinstance(node, F.Neg):
        return F.Neg(_rewrite(node.operand, result))
    if isinstance(node, F.BinOp):
        return F.BinOp(node.op,
                       _rewrite(node.left, result),
                       _rewrite(node.right, result))
    raise F.EvalError("未知公式节点")  # pragma: no cover


class _ParenRenderer:
    """渲染 AST；折叠常量始终带括号，确保替换引用后优先级不变。"""

    def render(self, node, current_sheet: str) -> str:
        if isinstance(node, _FoldedNum):
            return "(" + F.number_text(node.value) + ")"
        if isinstance(node, F.Num):
            return F.number_text(node.value)
        if isinstance(node, F.Ref):
            if node.sheet is None or node.sheet == current_sheet:
                return node.coord
            return f"{F.quote_sheet(node.sheet)}!{node.coord}"
        if isinstance(node, F.Neg):
            inner = self.render(node.operand, current_sheet)
            if isinstance(node.operand, (F.BinOp, F.Neg)):
                inner = "(" + inner + ")"
            return "-" + inner
        if isinstance(node, F.BinOp):
            left = self.render(node.left, current_sheet)
            right = self.render(node.right, current_sheet)
            if F._prec(node.left) < F._prec(node):
                left = "(" + left + ")"
            if F._prec(node.right) < F._prec(node) or (
                    node.op == "-" and isinstance(node.right, F.BinOp)
                    and node.right.op in ("+", "-")):
                right = "(" + right + ")"
            return f"{left}{node.op}{right}"
        raise F.EvalError("未知公式节点")  # pragma: no cover


_RENDERER = _ParenRenderer()


def _formula_text(info, result: AnalysisResult, current_sheet: str) -> str:
    ast = _rewrite(info.ast, result)
    return "=" + _RENDERER.render(ast, current_sheet)


def _copy_style(src, dst) -> None:
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)


def export(result: AnalysisResult, new_weights: Dict[KeyT, float], out_path: str) -> str:
    if result.has_blocking():
        raise ValueError("分析结果存在阻断性问题，不能导出")

    src = openpyxl.load_workbook(result.source_path, data_only=False)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    summary = result.summary_sheet
    src_ws = src[summary]
    out_ws = wb.create_sheet(summary)

    # ---- 汇总页：全部非空格；公式一律保留公式形态 ----
    for row in src_ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            key = (summary, cell.coordinate)
            dst = out_ws[cell.coordinate]
            info = result.cells.get(key)
            if info is not None and info.data_type == "f" and info.ast is not None:
                dst.value = _formula_text(info, result, summary)
            else:
                dst.value = new_weights.get(key, cell.value)
            _copy_style(cell, dst)

    # 列宽 / 行高 / 合并格 / 冻结
    for letter, dim in src_ws.column_dimensions.items():
        if dim.width is not None:
            out_ws.column_dimensions[letter].width = dim.width
    for idx, dim in src_ws.row_dimensions.items():
        if dim.height is not None:
            out_ws.row_dimensions[idx].height = dim.height
    for rng in src_ws.merged_cells.ranges:
        out_ws.merge_cells(str(rng))
    out_ws.freeze_panes = src_ws.freeze_panes

    # ---- 支撑页：仅 live 格（重量格 + live 公式格） ----
    support_sheets = sorted({s for (s, _c) in result.live if s != summary})
    for sheet in support_sheets:
        sws = wb.create_sheet(sheet)
        src_sws = src[sheet]
        keys = sorted(
            (k for k in result.live if k[0] == sheet),
            key=lambda k: (
                F.col_to_index(F._CELL_RE.match(k[1]).group(1)),
                int(F._CELL_RE.match(k[1]).group(2))))
        for key in keys:
            coord = key[1]
            info = result.cells[key]
            dst = sws[coord]
            src_cell = src_sws[coord]
            if info.data_type == "f" and info.ast is not None:
                dst.value = _formula_text(info, result, sheet)
            else:
                dst.value = float(new_weights.get(key, result.values.get(key)))
            _copy_style(src_cell, dst)
        for letter, dim in src_sws.column_dimensions.items():
            if dim.width is not None:
                sws.column_dimensions[letter].width = dim.width

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(out_path)
    return out_path
