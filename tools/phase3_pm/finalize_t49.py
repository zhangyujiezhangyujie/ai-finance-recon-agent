"""T49 项目绩效报告 V0.2 → V1.0：抬头版本号、版本记录加“定稿”行（修订人为负责组员 B）、统一页脚。"""
import copy
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "phase2_pm"))
from docgen import PROJECT, Doc, _font

F = Path(__file__).resolve().parents[2] / "docs" / "阶段三" / "T49_项目绩效报告.docx"
d = docx.Document(str(F))


def ptext(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def replace(old, new):
    n = 0
    for p in d.element.body.iter(qn("w:p")):
        ts = list(p.iter(qn("w:t")))
        joined = "".join(t.text or "" for t in ts)
        if old in joined:
            ts[0].text = joined.replace(old, new)
            for t in ts[1:]:
                t.text = ""
            n += 1
    assert n == 1, (old, n)


replace("项目绩效报告 V0.2", "项目绩效报告 V1.0")
replace("按教材模板形成阶段三沟通/绩效报告", "按教材模板编制项目绩效报告")
for tr in d.element.body.iter(qn("w:tr")):
    tcs = tr.findall(qn("w:tc"))
    if tcs and ptext(tcs[0]).strip() == "V0.2":
        new = copy.deepcopy(tr)
        for tc, v in zip(new.findall(qn("w:tc")), ["V1.0", "2026-12-16", "定稿", "刘毅辉（成员B）"]):
            ts = list(tc.iter(qn("w:t")))
            for t in ts:
                t.text = ""
            ts[0].text = v
        tr.addnext(new)
        break
for sec in d.sections:
    footer = sec.footer
    footer.is_linked_to_previous = False
    for child in list(footer._element):
        footer._element.remove(child)
    par = footer.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _font(par.add_run(f"{PROJECT} · 项目绩效报告 · 第 "), 9)
    Doc._page_field(None, par)
    _font(par.add_run(" 页"), 9)
d.save(str(F))
print("ok")
