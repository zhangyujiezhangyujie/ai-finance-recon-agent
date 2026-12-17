"""阶段三补图（12-17 缺图检查，用户选择补高、中优先级）：
T49 加图 1 挣值分析图，附录甘特图改横向页并放大；T46 第 6 节加图 6-1 问题升级路径；T24 第 9.4 节加图 9-1（同 T46）。
T52 的图 6-1 由 build_t52.py 生成。版本号和修订记录不变。脚本可重复运行（已插入的图会跳过）。

用法：python3 tools/phase3_pm/add_phase3_figures.py <临时目录>
"""
import copy
import subprocess
import sys
from pathlib import Path

import docx
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Emu

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
P3 = ROOT / "docs" / "阶段三"
TMP = Path(sys.argv[1])
TMP.mkdir(parents=True, exist_ok=True)


def draw(script, name):
    path = TMP / name
    subprocess.run([sys.executable, str(HERE / script), str(path)], check=True)
    return path


def find(d, prefix):
    hits = [p for p in d.paragraphs if p.text.strip().startswith(prefix)]
    assert len(hits) == 1, (prefix, len(hits))
    return hits[0]


def has(d, prefix):
    return any(p.text.strip().startswith(prefix) for p in d.paragraphs)


def set_text(p_el, text):
    ts = list(p_el.iter(qn("w:t")))
    ts[0].text = text
    for t in ts[1:]:
        t.text = ""


def picture_par(d, path, width_emu):
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Emu(width_emu))
    el = p._p
    el.getparent().remove(el)
    return el


def caption_par(template_el, text):
    el = copy.deepcopy(template_el)
    for br in el.iter(qn("w:br")):
        br.getparent().remove(br)
    set_text(el, text)
    return el


def centered(el):
    ppr = el.get_or_add_pPr()
    jc = ppr.find(qn("w:jc"))
    if jc is None:
        jc = ppr.makeelement(qn("w:jc"), {})
        ppr.append(jc)
    jc.set(qn("w:val"), "center")
    ind = ppr.find(qn("w:ind"))
    if ind is not None:
        ppr.remove(ind)
    return el


def keep_next(el):
    ppr = el.get_or_add_pPr()
    if ppr.find(qn("w:keepNext")) is None:
        ppr.insert(0, ppr.makeelement(qn("w:keepNext"), {}))
    return el


def append_sentence(p, sentence):
    if sentence not in p.text:
        set_text(p._p, p.text + sentence)


# ---------- T49 ----------
f49 = P3 / "T49_项目绩效报告.docx"
d = docx.Document(str(f49))
if not has(d, "图 1　挣值分析图"):
    ev = draw("draw_t49_ev.py", "T49_图1_挣值分析图.png")
    anchor = find(d, "说明：本报告时点沿用原基准口径")
    cap_tpl = find(d, "附图 A-1")._p
    cap = caption_par(cap_tpl, "图 1　挣值分析图（截至 2027-02-19，原基准口径）")
    keep_next(cap)
    img = picture_par(d, ev, 6700000)
    note = copy.deepcopy(anchor._p)
    set_text(note, "图中 EV、AC 实线为截至报告日的实绩，虚线为按 SPI、CPI 外推的预测；浅色竖带为本报告周。MR-02 新基准在报告日尚待批准，图中不画；完整挣值图见 T29。")
    anchor._p.addnext(cap)
    cap.addnext(img)
    img.addnext(note)
# 附录改为横向页，甘特图放大到版心
sect_tpl = d.element.body.find(qn("w:sectPr"))
lead = find(d, "附图为 D 提供的 T28 V2.5")
ppr = lead._p.get_or_add_pPr()
if ppr.find(qn("w:sectPr")) is None:
    ppr.append(copy.deepcopy(sect_tpl))
    last = d.sections[-1]
    w = last.page_width
    h = last.page_height
    last.orientation = WD_ORIENT.LANDSCAPE
    last.page_width = h
    last.page_height = w
head = find(d, "附录A")._p
nxt = head.getnext()
if "".join(t.text or "" for t in nxt.iter(qn("w:t"))).strip() == "":
    for br in list(nxt.iter(qn("w:br"))):
        if br.get(qn("w:type")) == "page":
            br.getparent().remove(br)
last = d.sections[-1]
usable_w = last.page_width - last.left_margin - last.right_margin
for inline in d.element.body.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}inline"):
    ext = inline.find("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")
    cx = int(ext.get("cx"))
    cy = int(ext.get("cy"))
    if abs(cx / cy - 1.414) > 0.02:
        continue
    usable_h = last.page_height - last.top_margin - last.bottom_margin
    new_cx = int(min(usable_w * 0.97, usable_h * 0.80 * 1.414))
    new_cy = int(new_cx * cy / cx)
    ext.set("cx", str(new_cx))
    ext.set("cy", str(new_cy))
    for e in inline.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}ext"):
        e.set("cx", str(new_cx))
        e.set("cy", str(new_cy))
d.save(str(f49))

# ---------- T46 ----------
esc = draw("draw_t46_escalation.py", "T46_图6-1_问题升级路径.png")
f46 = P3 / "T46_沟通管理计划.docx"
d = docx.Document(str(f46))
if not has(d, "图 6-1　问题升级路径"):
    anchor = find(d, "先由问题相关人员直接沟通并登记")
    append_sentence(anchor, "升级路径见图 6-1。")
    img = picture_par(d, esc, 5600000)
    cap = centered(caption_par(anchor._p, "图 6-1　问题升级路径"))
    anchor._p.addnext(img)
    img.addnext(cap)
d.save(str(f46))

# ---------- T24 ----------
f24 = ROOT / "T24_软件项目管理计划.docx"
d = docx.Document(str(f24))
if not has(d, "图 9-1　问题升级路径"):
    anchor = find(d, "成员之间的问题先由当事人沟通并登记")
    append_sentence(anchor, "升级路径见图 9-1。")
    cap_tpl = find(d, "图 12-1")._p
    img = picture_par(d, esc, 5600000)
    cap = caption_par(cap_tpl, "图 9-1　问题升级路径（同 T46 图 6-1）")
    anchor._p.addnext(img)
    img.addnext(cap)
d.save(str(f24))
print("ok")
