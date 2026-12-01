"""T02 假设表 v2.7：新增 F16 课程时间轴换算说明。只加说明，不改任何数字。"""
import copy
from pathlib import Path

from docx import Document
from docx.table import _Row

ROOT = Path(__file__).resolve().parents[2]
F = ROOT / "T02_项目假设表.docx"
doc = Document(str(F))


def set_cell(cell, text):
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    p = cell.paragraphs[0]
    for r in p.runs[:-1]:
        r._r.getparent().remove(r._r)
    p.runs[-1].text = text


def clone_after(row, values):
    tr = copy.deepcopy(row._tr)
    row._tr.addnext(tr)
    new = _Row(tr, row._parent)
    for cell, v in zip(new.cells, values):
        set_cell(cell, v)


tab = doc.tables[1]
assert not any(r.cells[0].text == "F16" for r in tab.rows)
f15 = next(r for r in tab.rows if r.cells[0].text == "F15")
clone_after(f15, [
    "F16",
    "课程时间轴换算",
    "课程设定“计划 12 个月、已过 5 个月”按已过比例换算到本项目 6 个月基准，不改时间轴",
    "课程作业通用设定为 12 个月计划、已过 5 个月，已过比例 5 ÷ 12 = 41.7%。本项目阶段一已定 6 个月（2026-12-01 至 2027-05-31，119 个工作日，B2、B4），保留该时间轴，只按比例换算：119 × 41.7% ≈ 49.6，即第 50 个工作日（2027-02-17，周三）。状态日期取同一周最后一个工作日 2027-02-19（第 52 个工作日，F1），已过 43.7%，与课程比例相差 2 个工作日（约 2 个百分点），便于按周报告进度。“挣值完成 80%”“预算超支 15%”是比例设定，直接用于 F4、F5，不受换算影响。",
    "跟踪甘特图、挣值分析、项目管理计划",
])
ver = doc.tables[0]
clone_after(ver.rows[-1], ["v2.7", "2026-12-01", "新增 F16 课程时间轴换算：说明课程“12 个月已过 5 个月”与本项目 6 个月基准的比例对应关系（第 50 个工作日，状态日期取同周周五第 52 个工作日）；所有数字不变。项目经理确认", "项目经理"])
doc.save(str(F))
print("ok")
