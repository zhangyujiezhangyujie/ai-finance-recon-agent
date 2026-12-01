"""为 T23（成员 B 的文档）补充投资回收期图，并增加 v2.1 版本记录。只追加图和说明，不改原有数字。"""
import copy
import sys
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm

ROOT = Path(__file__).resolve().parents[2]
SRC = ROOT / "T23_NPV_ROI投资回收期测算_预算上限情景.docx"
TMP = ROOT / "tmp" / "t23"
TMP.mkdir(parents=True, exist_ok=True)
FIG = TMP / "t23_payback.png"

I = 543961.07
NET = 430000.0
RATE = 0.08
simple = [-I]
disc = [-I]
for t in range(1, 4):
    simple.append(simple[-1] + NET)
    disc.append(disc[-1] + round(NET / (1 + RATE) ** t, 2))
simple_pb = I / NET
disc_pb = 1 + (-disc[1]) / (disc[2] - disc[1])
assert abs(disc[3] - 564190.63) < 0.02
assert abs(simple_pb - 1.265) < 0.001

font_manager.fontManager.addfont("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc")
plt.rcParams["font.family"] = "WenQuanYi Zen Hei"
plt.rcParams["axes.unicode_minus"] = False
fig, ax = plt.subplots(figsize=(7.2, 4.4), dpi=200)
years = [0, 1, 2, 3]
ax.plot(years, [v / 10000 for v in simple], color="black", marker="o", linewidth=1.2, label="累计净现金流（未折现）")
ax.plot(years, [v / 10000 for v in disc], color="black", marker="s", markerfacecolor="white", linewidth=1.2, linestyle="--", label="累计净现金流折现值（8%）")
ax.axhline(0, color="black", linewidth=0.8)
ax.axvline(simple_pb, color="#7f7f7f", linewidth=0.8, linestyle=":")
ax.axvline(disc_pb, color="#7f7f7f", linewidth=0.8, linestyle=":")
ax.annotate(f"简单回收期 {simple_pb:.2f} 年", (simple_pb, 0), xytext=(-110, 40), textcoords="offset points", fontsize=9, arrowprops={"arrowstyle": "->", "color": "black", "linewidth": 0.8})
ax.annotate(f"折现回收期约 {disc_pb:.2f} 年", (disc_pb, 0), xytext=(15, -45), textcoords="offset points", fontsize=9, arrowprops={"arrowstyle": "->", "color": "black", "linewidth": 0.8})
for x, v in zip(years, simple):
    ax.annotate(f"{v / 10000:.2f}", (x, v / 10000), xytext=(-8, 8), textcoords="offset points", fontsize=8, ha="right")
for x, v in zip(years[1:], disc[1:]):
    ax.annotate(f"{v / 10000:.2f}", (x, v / 10000), xytext=(8, -12), textcoords="offset points", fontsize=8)
ax.set_xticks(years)
ax.set_xticklabels(["第 0 年\n（开发投入）", "第 1 年", "第 2 年", "第 3 年"])
ax.set_xlim(-0.2, 3.3)
ax.set_ylabel("累计金额（万元）")
ax.legend(loc="upper left", fontsize=8.5, frameon=True, edgecolor="black", framealpha=1)
for side in ax.spines.values():
    side.set_color("black")
fig.tight_layout()
fig.savefig(FIG)
plt.close(fig)

doc = Document(str(SRC))
paras = doc.paragraphs
anchor = next(p for p in paras if p.text == "结果解释")
body_tpl = next(p for p in paras if p.text.startswith("以 543,961.07"))
if any(p.text == "投资回收期图" for p in paras):
    sys.exit("已含回收期图，不重复插入")


def clone(tpl, text):
    el = copy.deepcopy(tpl._p)
    runs = el.findall("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r")
    for r in runs[1:]:
        el.remove(r)
    anchor._p.addprevious(el)
    from docx.text.paragraph import Paragraph
    par = Paragraph(el, anchor._parent)
    par.runs[0].text = text
    return par


clone(anchor, "投资回收期图")
pic = clone(body_tpl, "")
pic.paragraph_format.first_line_indent = Cm(0)
pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
pic.runs[0].add_picture(str(FIG), width=Cm(15))
cap = clone(body_tpl, "图 1　投资回收期图（初始投资 543,961.07 元，年净现金流 430,000 元）")
cap.paragraph_format.first_line_indent = Cm(0)
cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
cap.runs[0].bold = True
clone(body_tpl, f"实线为未折现累计净现金流，在第 {simple_pb:.2f} 年由负转正，即表中的简单投资回收期（约 15.2 个月）；虚线为按 8% 折现后的累计值，第 1 年末为 {disc[1]:,.2f} 元，第 2 年末为 {disc[2]:,.2f} 元，按年内均匀实现插值，折现回收期约 {disc_pb:.2f} 年，仅作参考，正式指标仍以简单回收期为准。第 3 年末折现累计值 {disc[3]:,.2f} 元即 NPV。")

ver = doc.tables[0]
row = copy.deepcopy(ver.rows[-1]._tr)
ver._tbl.append(row)
new = ver.rows[-1]
vals = ["v2.1", "2026-11-29", "按课程模板补充投资回收期图（图 1）及说明，数字未改。", "张雨杰（项目经理）"]
for cell, v in zip(new.cells, vals):
    p = cell.paragraphs[0]
    for r in p.runs[:-1]:
        r._r.getparent().remove(r._r)
    p.runs[-1].text = v
for p in doc.paragraphs[:4]:
    for r in p.runs:
        if "v2.0" in r.text:
            r.text = r.text.replace("v2.0", "v2.1")
        if "2026 年 11 月 23 日" in r.text:
            r.text = r.text.replace("2026 年 11 月 23 日", "2026 年 11 月 29 日")
doc.save(str(SRC))
print("ok", simple_pb, disc_pb, disc)
