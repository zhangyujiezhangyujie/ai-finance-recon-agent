"""按项目经理指示，为 T35 两份附件补测试工程师（吴梓民）签字，并各加一行版本记录。"""
import copy
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[2]
P2 = ROOT / "docs" / "阶段二"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def set_cell(cell, text):
    p = cell.paragraphs[0]
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    runs = p.runs
    for r in runs[:-1]:
        r._r.getparent().remove(r._r)
    p.runs[-1].text = text


def add_row(table, values):
    tr = copy.deepcopy(table.rows[-1]._tr)
    table._tbl.append(tr)
    for cell, v in zip(table.rows[-1].cells, values):
        set_cell(cell, v)


def replace_in_runs(par, old, new):
    for r in par.runs:
        if old in r.text:
            r.text = r.text.replace(old, new)
            return True
    return False


# 1. 执行事项确认单：第七章测试工程师签字栏
f1 = P2 / "T35附_执行事项确认单.docx"
d1 = Document(str(f1))
sign = d1.tables[6]
assert sign.rows[4].cells[0].text == "测试工程师"
set_cell(sign.rows[4].cells[1], "确认第五章用例分批　签名 吴梓民　日期 2026-11-24（模拟生效 2027-02-22）")
add_row(d1.tables[0], ["v1.2", "2026-12-01", "第七章补测试工程师签字（吴梓民，确认 28/19/7 分批），正文未改。", "项目经理"])
assert replace_in_runs(d1.paragraphs[2], "v1.1", "v1.2")
assert replace_in_runs(d1.paragraphs[2], "2026-11-24", "2026-12-01")
d1.save(str(f1))

# 2. 第三批回归容量与证据复用核验：第八章增加测试岗位签核表
f2 = P2 / "T35附_第三批回归容量与证据复用核验.docx"
d2 = Document(str(f2))
ver = d2.tables[-1]
anchor = next(p for p in d2.paragraphs if p.text.startswith("D已完成"))
note = copy.deepcopy(anchor._p)
anchor._p.addnext(note)
from docx.text.paragraph import Paragraph
note_par = Paragraph(note, anchor._parent)
for r in note_par.runs[1:]:
    r._r.getparent().remove(r._r)
note_par.runs[0].text = "测试岗位签核：测试工程师确认第二至七章的分批场景、逐批工时、第三批 4.00 小时容量及 15 项复用、6 项重测清单可作为执行依据。具体用例步骤、数据和真实证据链接在执行时由 QA2 补充，本签核不代表测试已执行。"
sign2 = copy.deepcopy(ver._tbl)
note.addnext(sign2)
from docx.table import Table
t2 = Table(sign2, anchor._parent)
gap = copy.deepcopy(note)
for r in gap.findall(W + "r"):
    gap.remove(r)
sign2.addnext(gap)
for cell, v in zip(t2.rows[0].cells, ["岗位", "确认内容", "签名", "日期"]):
    set_cell(cell, v)
for cell, v in zip(t2.rows[1].cells, ["测试工程师", "分批场景与工时估算、第三批容量、证据复用与重测清单", "吴梓民", "2026-12-01"]):
    set_cell(cell, v)
add_row(ver, ["V0.2", "2026-12-01", "项目经理", "第八章补测试工程师（吴梓民）签核，数字未改。"])
assert replace_in_runs(d2.paragraphs[1], "V0.1", "V0.2")
assert replace_in_runs(d2.paragraphs[1], "2026-11-24", "2026-12-01")
d2.save(str(f2))
print("ok")
