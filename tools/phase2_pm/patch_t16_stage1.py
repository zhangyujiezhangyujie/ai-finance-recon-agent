"""T16 原基准 V0.5：把逐活动分幅图换成连通时标双代号网络图（与第二版同一画法），数据不变、版本号不变。

用法：python3 patch_t16_stage1.py <tile 目录>（目录由 t16_network_stage1.py 生成）
"""
import copy
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm
from docx.text.paragraph import Paragraph

ROOT = Path(__file__).resolve().parents[2]
path = ROOT / "T16_AOA网络图关键路径与浮动时间.docx"
tiles = sorted(Path(sys.argv[1]).glob("tile*.png"))
WIN = [(0, 20), (19, 40), (39, 60), (59, 80), (79, 100), (99, 119)]
d = Document(str(path))
body = d.element.body
if any(p.text.startswith("连通时标网络图") for p in d.paragraphs):
    raise SystemExit("已更新过")


def set_text(par, text):
    runs = par.runs
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    runs[0].text = text


# 1. 修订记录
vt = d.tables[0]
tr = copy.deepcopy(vt.rows[-1]._tr)
vt._tbl.append(tr)
vals = ["V0.5", "2026-12-03", "张雨杰（项目经理）", "第 4 节分幅图改画为连通时标双代号网络图（6 页横向，与第二版 T16 V2.1 同一画法），按岗位分泳道并标负责人，关键路径加粗；图中事件按时间重新编号；工期、ES/EF/LS/LF、TF/FF 和关键路径均不变，版本号不变"]
for cell, v in zip(vt.rows[-1].cells, vals):
    set_text(cell.paragraphs[0], v)

# 2. 第 4 节说明与旧分幅图
paras = d.paragraphs
h4 = next(p for p in paras if p.text.startswith("4 双代号"))
note = next(p for p in paras if p.text.startswith("配套"))
h5 = next(p for p in paras if p.text.startswith("5 校验"))
tpl = next(p for p in paras if p.text.startswith("网络图分幅 1"))
tpl_p = copy.deepcopy(tpl._p)
set_text(h4, "4 双代号连通时标网络图")
set_text(note, "下图为同一网络的双代号连通时标网络图：横轴为累计工作日（上行工作日序号、下行对应日期），每个岗位一条泳道并标出负责人；圆圈为事件，实箭线为有工期的活动，箭线上方为活动编号，下方为工期和总浮动 TF；虚箭线为零工期虚活动，表示跨岗位或多项紧前的逻辑关系，距离较远的只在终点旁画短引线并标“自 N”；粗线为关键路径（TF = 0）。1.1.1-A 至 1.1.3-A 为 MS0 前已具备的准备活动，工期记 0。图中事件按发生时间重新编号，只用于读图；第 1 节的 112 个事件为计算网络编号，二者不混用。全图按工作日分 6 段，相邻两段约有 1 个工作日重叠。")
el = note._p.getnext()
while el is not None and el is not h5._p:
    nxt = el.getnext()
    body.remove(el)
    el = nxt

# 3. 横向小节放 6 张图
sect = body.find(qn("w:sectPr"))
portrait = copy.deepcopy(sect)
land = copy.deepcopy(sect)
pg = land.find(qn("w:pgSz"))
w_, h_ = pg.get(qn("w:w")), pg.get(qn("w:h"))
pg.set(qn("w:w"), h_)
pg.set(qn("w:h"), w_)
pg.set(qn("w:orient"), "landscape")
end1 = d.add_paragraph()._p
end1.get_or_add_pPr().append(portrait)
note._p.addnext(end1)
anchor = end1
for k, img in enumerate(tiles, 1):
    hh = copy.deepcopy(tpl_p)
    anchor.addnext(hh)
    hp = Paragraph(hh, note._parent)
    a, b = WIN[k - 1]
    set_text(hp, f"连通时标网络图 {k}/{len(tiles)}（第 {a}–{b} 个工作日）")
    hp.paragraph_format.page_break_before = k > 1
    pic = d.add_paragraph()
    pic.add_run().add_picture(str(img), width=Cm(23))
    hh.addnext(pic._p)
    anchor = pic._p
end2 = d.add_paragraph()._p
end2.get_or_add_pPr().append(land)
anchor.addnext(end2)
d.save(str(path))
print("ok", len(tiles))
