"""在 T11 SRS 第 2 版中插入图 2-1 系统组件图（2.3 节表 2-3 后）和图 3-1 业务泳道图（3.1 节表 3-1 后），升 v2.2。

图由 srs_figures.py 生成（不含图内标题，标题写在 Word 图题段落中）。只增加配图和说明句，需求内容不变。

用法：python3 tools/phase2_pm/patch_t11_figures.py
"""
import copy
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm

sys.path.insert(0, str(Path(__file__).resolve().parent))

import srs_figures

ROOT = Path(__file__).resolve().parents[2]
DOC = ROOT / "docs" / "阶段二" / "T11_范围说明书（SRS）.docx"
TMP = Path("/tmp/t11_figures")
DATE = "2026-12-10"


def set_text(p_el, text):
    ts = p_el.findall(".//" + qn("w:t"))
    ts[0].text = text
    for t in ts[1:]:
        t.text = ""


def find_para(body, text):
    for e in body:
        if e.tag == qn("w:p") and "".join(e.itertext()).strip().startswith(text):
            return e
    raise ValueError(text)


def insert_after_table(d, caption_text, lead, png, fig_caption, width_cm):
    body = d.element.body
    cap = find_para(body, caption_text)
    tbl = cap.getnext()
    while tbl.tag != qn("w:tbl"):
        tbl = tbl.getnext()
    lead_p = copy.deepcopy(find_para(body, "约定："))
    set_text(lead_p, lead)
    img = d.add_paragraph()
    img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img.paragraph_format.keep_with_next = True
    img.add_run().add_picture(str(png), width=Cm(width_cm))
    fc = copy.deepcopy(cap)
    set_text(fc, fig_caption)
    ppr = fc.find(qn("w:pPr"))
    jc = ppr.find(qn("w:jc"))
    if jc is None:
        jc = ppr.makeelement(qn("w:jc"), {})
        ppr.append(jc)
    jc.set(qn("w:val"), "center")
    keep = ppr.find(qn("w:keepNext"))
    if keep is not None:
        ppr.remove(keep)
    tbl.addnext(fc)
    tbl.addnext(img._p)
    tbl.addnext(lead_p)


def main():
    TMP.mkdir(parents=True, exist_ok=True)
    comp = TMP / "T11_图2-1_系统组件图.png"
    lane = TMP / "T11_图3-1_业务泳道图.png"
    srs_figures.components(comp, title=False)
    srs_figures.swimlane(lane, title=False)
    d = Document(str(DOC))
    insert_after_table(d, "表 2-3", "系统由前端、业务后端、AI 服务和存储四部分组成，组件及调用关系见图 2-1。金额与差异计算只在业务后端完成，大模型 API 不可用时主流程照常运行。", comp, "图 2-1 系统组件图", 16.0)
    insert_after_table(d, "表 3-1", "表 3-1 的七步流程在各角色之间的流转见图 3-1，其中第⑥步按 CR-01 为财务初审加主管复核两级，两级均可退回补充，重提后创建新轮次。", lane, "图 3-1 端到端业务泳道图（含 CR-01 固定两级审核）", 15.0)
    body = d.element.body
    head = find_para(body, "T11 ｜ 版本")
    for t in head.findall(".//" + qn("w:t")):
        t.text = t.text.replace("v2.1", "v2.2")
    t = next(t for t in d.tables if t.rows[0].cells[0].text == "版本")
    tr = copy.deepcopy(t.rows[-1]._tr)
    t._tbl.append(tr)
    row = ["v2.2", DATE, "补充图 2-1 系统组件图和图 3-1 端到端业务泳道图（含 CR-01 两级审核及退回回路），需求条目、编号和验收标准不变。", "张雨杰（项目经理）"]
    for cell, v in zip(t.rows[-1].cells, row):
        set_text(cell.paragraphs[0]._p, v)
    d.save(str(DOC))


if __name__ == "__main__":
    main()
