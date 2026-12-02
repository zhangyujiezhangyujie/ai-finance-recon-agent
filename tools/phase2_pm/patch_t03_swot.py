"""T03 SWOT 项目选择分析：在 SWOT 表后插入思维导图式 SWOT 分析图，升 v1.2。

用法：python3 patch_t03_swot.py <swot.png> <T03.docx>
图由 t03_swot_figure.py 生成，文字取自 T03 SWOT 表，不改原表内容。
"""
import copy
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor
from docx.oxml.ns import qn

png = sys.argv[1]
path = sys.argv[2]
doc = Document(path)
body = doc.element.body
paras = doc.paragraphs


def style_run(run, size, bold=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '宋体')


# 1. 页眉版本号
for p in paras:
    if '版本：v1.1' in p.text:
        for r in p.runs:
            if 'v1.1' in r.text:
                r.text = r.text.replace('v1.1', 'v1.2')
            if '2026 年 11 月 14 日' in r.text:
                r.text = r.text.replace('2026 年 11 月 14 日', '2026 年 12 月 2 日')
        break

# 2. 版本记录加一行
vt = doc.tables[0]
last = vt.rows[-1]._tr
new = copy.deepcopy(last)
last.addnext(new)
row = vt.rows[-1]
vals = ['v1.2', '2026-12-02', '在 SWOT 表后补画思维导图式 SWOT 分析图（图 1），表内文字不变', '张雨杰（项目经理）']
for cell, v in zip(row.cells, vals):
    ps = cell.paragraphs
    runs = ps[0].runs
    runs[0].text = v
    for r in runs[1:]:
        r.text = ''

# 3. 在 SWOT 表后插图、图题和说明
swot_tbl = doc.tables[1]._tbl
pic_p = doc.add_paragraph()
pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
pic_p.add_run().add_picture(png, width=Cm(25))
cap = doc.add_paragraph()
cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
style_run(cap.add_run('图 1  SWOT 分析图'), 10.5, True)
note = doc.add_paragraph()
note.paragraph_format.first_line_indent = Pt(21)
style_run(note.add_run('图 1 按上表内容整理，第 1–4 支为优势、劣势、机会、威胁，第 5 支为由此得出的应对策略：SO 发挥优势、抓住机会，以受控 Web 原型切入；WO 用虚构样本先验证，弥补缺少实测的劣势；ST 关键金额走规则、AI 只作解释，降低误报风险；WT 权限分级、安全评审后再接入真实数据。劣势和威胁在后续风险登记册中以 R01、R03、R11 跟踪。'), 10.5)
anchor = swot_tbl
for el in (pic_p._p, cap._p, note._p):
    anchor.addnext(el)
    anchor = el

# 4. 图单独放一页横向节：图前一段结束纵向节，说明段结束横向节
body_sect = body.sectPr
portrait = copy.deepcopy(body_sect)
landscape = copy.deepcopy(body_sect)
pg = landscape.find(qn('w:pgSz'))
w, h = pg.get(qn('w:w')), pg.get(qn('w:h'))
pg.set(qn('w:w'), h)
pg.set(qn('w:h'), w)
pg.set(qn('w:orient'), 'landscape')
brk = doc.add_paragraph()
swot_tbl.addnext(brk._p)
brk._p.get_or_add_pPr().append(portrait)
note._p.get_or_add_pPr().append(landscape)
doc.save(path)
print('ok')
