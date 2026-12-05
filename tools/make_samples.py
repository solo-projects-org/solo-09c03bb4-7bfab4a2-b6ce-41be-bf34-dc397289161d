"""生成可操作样表（正常 1 个 + 循环/断链/不支持公式各 1 个）。

运行：python3 tools/make_samples.py
输出：samples/generated/*.xlsx
"""

from __future__ import annotations

import os

import openpyxl
from openpyxl.styles import Font, PatternFill

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "samples", "generated")

HEADER_FILL = PatternFill("solid", fgColor="DCE6F1")
BOLD = Font(bold=True)


def _header(ws, row, values):
    for i, v in enumerate(values, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.font = BOLD
        c.fill = HEADER_FILL
    ws.column_dimensions[openpyxl.utils.get_column_letter(1)].width = 10
    for i in range(2, len(values) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 14


def build_normal(path: str) -> None:
    """汇总项共用跨页公式；重量在明细页，参数页是不随重量变化的跨页引用。"""
    wb = openpyxl.Workbook()
    summary = wb.active
    summary.title = "布卷验收汇总"
    _header(summary, 1, ["卷号", "长度(米)", "总重量(kg)", "回潮率", "克重(g/m²)", "备注"])
    detail = wb.create_sheet("明细")
    _header(detail, 1, ["卷号", "皮重(kg)", "毛重(kg)", "净重(kg)", "长度(米)"])
    param = wb.create_sheet("参数")
    param["A1"] = "回潮率"
    param["B1"] = 0.085
    param["A2"] = "折幅系数"
    param["B2"] = 1.0

    rolls = [
        ("R-001", 1.2, 25.6, 100),
        ("R-002", 1.0, 30.4, 120),
        ("R-003", 1.1, 18.9, 75),
    ]
    for i, (name, tare, gross, length) in enumerate(rolls, start=2):
        detail.cell(row=i, column=1, value=name)
        detail.cell(row=i, column=2, value=tare)
        detail.cell(row=i, column=3, value=gross)          # 毛重＝可改重量格
        detail.cell(row=i, column=4, value=f"=C{i}-B{i}")  # 净重
        detail.cell(row=i, column=5, value=length)

        summary.cell(row=i, column=1, value=name)
        summary.cell(row=i, column=2, value=f"=明细!E{i}")          # 长度：live 跨页
        summary.cell(row=i, column=3, value=f"=明细!D{i}")          # 总重：live 跨页
        summary.cell(row=i, column=4, value="=参数!B1")             # 回潮率：非 live，导出折数值
        # 克重 = 净重*1000*(1+回潮率)/长度/折幅系数
        summary.cell(
            row=i, column=5,
            value=f"=明细!D{i}*1000*(1+参数!B1)/明细!E{i}/参数!B2")
        summary.cell(row=i, column=6, value="待复称")

    # 合计行：同页四则运算
    summary["A5"] = "合计"
    summary["A5"].font = BOLD
    summary["B5"] = "=B2+B3+B4"
    summary["C5"] = "=C2+C3+C4"
    wb.save(path)


def build_circular(path: str) -> None:
    """明细!F2 与 汇总!E2 通过跨页公式互相依赖，构成循环。"""
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "布卷验收汇总"
    _header(s, 1, ["卷号", "长度(米)", "总重量(kg)", "克重(g/m²)"])
    d = wb.create_sheet("明细")
    _header(d, 1, ["卷号", "皮重(kg)", "毛重(kg)", "净重(kg)", "长度(米)", "循环格"])
    d["A2"] = "R-001"
    d["B2"] = 1.2
    d["C2"] = 25.6            # 可改重量
    d["D2"] = "=C2-B2"
    d["E2"] = 100
    d["F2"] = "=布卷验收汇总!E2+1"   # 反过来引用汇总页
    s["A2"] = "R-001"
    s["B2"] = "=明细!E2"
    s["C2"] = "=明细!D2"
    s["D2"] = "=明细!F2*1000/明细!E2"  # 依赖明细!F2 → 循环
    s["E2"] = "=D2*1"                  # D2→...→F2→E2
    wb.save(path)


def build_broken(path: str) -> None:
    """引用一个工作簿里不存在的工作表，构成断链。"""
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "布卷验收汇总"
    _header(s, 1, ["卷号", "总重量(kg)", "克重(g/m²)"])
    d = wb.create_sheet("明细")
    _header(d, 1, ["卷号", "皮重(kg)", "毛重(kg)", "净重(kg)"])
    d["A2"] = "R-001"
    d["B2"] = 1.2
    d["C2"] = 25.6
    d["D2"] = "=C2-B2"
    s["A2"] = "R-001"
    s["B2"] = "=明细!D2"
    s["C2"] = "=旧版明细!D2*1000/100"  # “旧版明细”页不存在
    wb.save(path)


def build_unsupported(path: str) -> None:
    """使用 SUM 函数（受限语法之外），应被定位退回。"""
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "布卷验收汇总"
    _header(s, 1, ["卷号", "长度(米)", "总重量(kg)", "克重(g/m²)"])
    d = wb.create_sheet("明细")
    _header(d, 1, ["卷号", "皮重(kg)", "毛重(kg)", "净重(kg)"])
    for i, (name, tare, gross) in enumerate(
            [("R-001", 1.2, 25.6), ("R-002", 1.0, 30.4), ("R-003", 1.1, 18.9)], start=2):
        d.cell(row=i, column=1, value=name)
        d.cell(row=i, column=2, value=tare)
        d.cell(row=i, column=3, value=gross)
        d.cell(row=i, column=4, value=f"=C{i}-B{i}")
        s.cell(row=i, column=1, value=name)
        s.cell(row=i, column=3, value=f"=明细!D{i}")
    s["B2"] = 100
    s["B3"] = 120
    s["B4"] = 75
    s["C5"] = "=SUM(C2:C4)"          # 区域 + 函数：不支持
    s["D2"] = "=C2*1000/B2"
    s["D3"] = "=C3*1000/B3"
    s["D4"] = "=C4*1000/B4"
    wb.save(path)


def main() -> None:
    os.makedirs(OUT_DIR, exist_ok=True)
    builders = {
        "sample_fabric_rolls.xlsx": build_normal,
        "sample_circular.xlsx": build_circular,
        "sample_broken_link.xlsx": build_broken,
        "sample_unsupported.xlsx": build_unsupported,
    }
    for name, fn in builders.items():
        path = os.path.join(OUT_DIR, name)
        fn(path)
        print(f"written: {path}")


if __name__ == "__main__":
    main()
