"""把 T19、T28、T35 中的分幅小图换成 gantt_a3.py 生成的 A3 横版彩色甘特图。

做法：删除原“教材式甘特图 k 共 n 幅”标题和对应图片，在原位置插入一个 A3 横版分节，
每页一个标题加一张整页图；分节前后保持文档原有纸张设置。版本号、日期和修订记录同步更新。
排程数据不变。

用法：python3 tools/phase2_pm/patch_gantt_a3.py
"""
import copy
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm

sys.path.insert(0, str(Path(__file__).resolve().parent))

import gantt_a3

ROOT = Path(__file__).resolve().parents[2]
TMP = Path("/tmp/gantt_a3")
DATE = "2026-12-10"
NOTE = "参考 MS Project 导出样式重绘甘特图：改为 A3 横版 2 页，左侧 WBS/活动/负责人/工期/起止表格，月+周两层刻度，关键路径红色、非关键蓝色，依赖箭线、里程碑日期、精简图例；排程数据不变。"

DOCS = [
    dict(
        key="t19",
        path=ROOT / "T19_基准甘特图.docx",
        header_idx=2,
        old_ver="V0.4",
        new_ver="V0.5",
        heading="三 甘特图",
        caption="T19 基准甘特图 第 {k} / {n} 页",
        rev=lambda: ["V0.5", DATE, "张雨杰（项目经理）", NOTE],
    ),
    dict(
        key="t28",
        path=ROOT / "T28_跟踪甘特图.docx",
        header_idx=2,
        old_ver="V2.4",
        new_ver="V2.5",
        heading=None,
        caption="T28 跟踪甘特图 第 {k} / {n} 页",
        rev=lambda: ["V2.5", DATE, NOTE, "张雨杰（项目经理）"],
        desc=(5, "每个活动上方彩色条为状态日前的实际记录（关键活动红色、非关键蓝色，条内黑色细线为完成比例），下方灰条为原基准（T19）；只有灰条的活动截至状态日尚未开始，标“应开未开”的按基准应已开工。横轴为日历日期，上层月份、下层每周一；虚线为状态日 2027-02-19，斜线带为春节假期。"),
    ),
    dict(
        key="t35",
        path=ROOT / "docs" / "阶段二" / "T35_进度压缩与更新基准甘特图.docx",
        header_idx=1,
        old_ver="V1.4",
        new_ver="V1.5",
        heading=None,
        caption="T35 更新基准甘特图 第 {k} / {n} 页",
        rev=lambda: ["V1.5", DATE, "张雨杰（项目经理）", NOTE],
    ),
]


def set_text(p_el, text):
    ts = p_el.findall(".//" + qn("w:t"))
    ts[0].text = text
    for t in ts[1:]:
        t.text = ""


def a3_sectpr(orig):
    s = copy.deepcopy(orig)
    sz = s.find(qn("w:pgSz"))
    sz.set(qn("w:w"), "23811")
    sz.set(qn("w:h"), "16838")
    sz.set(qn("w:orient"), "landscape")
    mar = s.find(qn("w:pgMar"))
    for side in ("top", "bottom", "left", "right"):
        mar.set(qn("w:" + side), "567")
    mar.set(qn("w:header"), "284")
    mar.set(qn("w:footer"), "284")
    return s


def patch(cfg):
    pngs = getattr(gantt_a3, cfg["key"])(TMP)
    d = Document(str(cfg["path"]))
    body = d.element.body
    els = list(body)
    caps = [i for i, e in enumerate(els) if e.tag == qn("w:p") and "教材式" in "".join(e.itertext())]
    imgs = [i for i, e in enumerate(els) if "graphic" in e.xml and e.tag == qn("w:p")]
    first = caps[0]
    last = max(i for i in imgs if i > first)
    cap_tpl = copy.deepcopy(els[caps[1]])
    head_tpl = copy.deepcopy(els[caps[0]])
    final_sect = body.find(qn("w:sectPr"))
    anchor = els[first]
    new = []
    brk = d.add_paragraph()._p
    ppr = brk.get_or_add_pPr()
    ppr.append(copy.deepcopy(final_sect))
    new.append(brk)
    for k, png in enumerate(pngs, 1):
        c = copy.deepcopy(head_tpl if k == 1 and cfg["heading"] else cap_tpl)
        text = cfg["caption"].format(k=k, n=len(pngs))
        if k == 1 and cfg["heading"]:
            text = cfg["heading"] + "  " + text
        set_text(c, text)
        pb = c.find(qn("w:pPr")).find(qn("w:pageBreakBefore"))
        if k == 1 and pb is not None:
            pb.getparent().remove(pb)
        new.append(c)
        p = d.add_paragraph()
        p.paragraph_format.space_before = 0
        p.paragraph_format.space_after = 0
        p.add_run().add_picture(png, width=Cm(35.5))
        new.append(p._p)
    new[-1].get_or_add_pPr().append(a3_sectpr(final_sect))
    for e in new:
        anchor.addprevious(e)
    for e in els[first:last + 1]:
        body.remove(e)
    # 版本号与日期
    hp = list(body)[cfg["header_idx"]]
    for t in hp.findall(".//" + qn("w:t")):
        t.text = t.text.replace(cfg["old_ver"], cfg["new_ver"]).replace("2026-12-04", DATE)
    if "desc" in cfg:
        idx, text = cfg["desc"]
        set_text(list(body)[idx], text)
    # 修订记录
    t = next(t for t in d.tables if t.rows[0].cells[0].text == "版本")
    tr = copy.deepcopy(t.rows[-1]._tr)
    t._tbl.append(tr)
    for cell, v in zip(t.rows[-1].cells, cfg["rev"]()):
        set_text(cell.paragraphs[0]._p, v)
    # 清掉不再引用的图片关系
    xml = d.element.xml
    for rid, rel in list(d.part.rels.items()):
        if rel.reltype.endswith("/image") and f'"{rid}"' not in xml:
            d.part.drop_rel(rid)
    d.save(str(cfg["path"]))
    return pngs


if __name__ == "__main__":
    for cfg in DOCS:
        print(cfg["path"].name, patch(cfg))
