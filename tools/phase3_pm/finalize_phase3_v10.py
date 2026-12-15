"""阶段三成员文档定稿：T45、T45附、T46、T47、T47附、T48 升 v1.0，版本记录各加一行“定稿”，统一页脚；
同步 T24 v3.0、T52 中引用的版本号。"""
import copy
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "phase2_pm"))
from docgen import PROJECT, Doc, _font

ROOT = Path(__file__).resolve().parents[2]
P3 = ROOT / "docs" / "阶段三"
DATE = "2026-12-15"
WHO = "张雨杰（项目经理）"  # 定稿行修改人已按 12-15 用户要求改为各文档负责组员


def paragraphs(doc):
    return list(doc.element.body.iter(qn("w:p")))


def replace(doc, old, new, expect=1):
    n = 0
    for p in paragraphs(doc):
        ts = list(p.iter(qn("w:t")))
        joined = "".join(t.text or "" for t in ts)
        if old not in joined:
            continue
        done = False
        for t in ts:
            if t.text and old in t.text:
                t.text = t.text.replace(old, new)
                done = True
        if not done:
            ts[0].text = joined.replace(old, new)
            for t in ts[1:]:
                t.text = ""
        n += 1
    if n != expect:
        sys.exit(f"{old[:30]}：期望 {expect} 处，实际 {n} 处")


def ptext(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def add_row_after(doc, first_cell, values):
    for tr in doc.element.body.iter(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if tcs and ptext(tcs[0]).strip() == first_cell:
            new = copy.deepcopy(tr)
            for tc, v in zip(new.findall(qn("w:tc")), values):
                ts = list(tc.iter(qn("w:t")))
                for t in ts:
                    t.text = ""
                ts[-1].text = v
            tr.addnext(new)
            return
    sys.exit(f"找不到版本行 {first_cell}")


def set_footer(doc, name):
    for sec in doc.sections:
        footer = sec.footer
        footer.is_linked_to_previous = False
        body = footer._element
        for child in list(body):
            body.remove(child)
        par = footer.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _font(par.add_run(f"{PROJECT} · {name} · 第 "), 9)
        Doc._page_field(None, par)
        _font(par.add_run(" 页"), 9)


def row4(ver):
    return [ver, DATE, "定稿", WHO]


# T45
f = P3 / "T45_风险管理计划.docx"
d = docx.Document(str(f))
replace(d, "T45　V0.2　2026-12-10", "T45　V1.0　2026-12-15")
replace(d, "本文为评审稿，未代填批准或执行结果。", "本文未代填批准或执行结果。")
replace(d, "数值为待评审估计", "数值为 D 的估计")
replace(d, "评审若认定重复，则合并措施", "执行中若认定重复，则合并措施")
replace(d, "评审需确认：", "执行中持续确认：")
replace(d, "以上为评审条目，", "以上为跟踪条目，")
replace(d, "T45附_风险识别输入_成员C v0.1", "T45附_风险识别输入_成员C v1.0")
# T45 版本表列顺序：版本 | 日期 | 修订人 | 主要变更
add_row_after(d, "V0.2", ["V1.0", DATE, WHO, "定稿"])
set_footer(d, "风险管理计划")
d.save(str(f))

# T45附
f = P3 / "T45附_风险识别输入_成员C.docx"
d = docx.Document(str(f))
replace(d, "T45 附    v0.1", "T45 附    v1.0")
add_row_after(d, "v0.1", ["v1.0", DATE, "定稿", WHO])
set_footer(d, "风险识别输入")
d.save(str(f))

# T46
f = P3 / "T46_沟通管理计划.docx"
d = docx.Document(str(f))
replace(d, "沟通管理计划 V0.1", "沟通管理计划 V1.0")
add_row_after(d, "V0.1", ["V1.0", DATE, "定稿", WHO])
set_footer(d, "沟通管理计划")
d.save(str(f))

# T47
f = P3 / "T47_采购管理计划.docx"
d = docx.Document(str(f))
replace(d, "T47    v0.2", "T47    v1.0")
replace(d, "《T47附_采购费用测算_成员D》V0.1", "《T47附_采购费用测算_成员D》V1.0")
add_row_after(d, "v0.2", ["v1.0", DATE, "定稿", WHO])
set_footer(d, "采购管理计划")
d.save(str(f))

# T47附
f = P3 / "T47附_采购费用测算_成员D.docx"
d = docx.Document(str(f))
replace(d, "T47附（成员D）　V0.1", "T47附（成员D）　V1.0")
replace(d, "本文为评审稿，未代填批准或执行结果。", "本文未代填批准或执行结果。")
replace(d, "均为待评审风险估计", "均为风险估计")
replace(d, "C：T47 v0.2已补", "C：T47 v1.0已补")
replace(d, "T47成员C v0.1", "T47 v1.0")
# T47附 版本表列顺序：版本 | 日期 | 修订人 | 主要变更
add_row_after(d, "V0.1", ["V1.0", DATE, WHO, "定稿"])
set_footer(d, "采购费用测算")
d.save(str(f))

# T48
f = P3 / "T48_RFP.docx"
d = docx.Document(str(f))
replace(d, "版本 v0.2（课程模拟评审稿）", "版本 v1.0")
add_row_after(d, "v0.2", ["v1.0", DATE, "定稿", WHO])
set_footer(d, "征求建议书")
d.save(str(f))

# T24 v3.0 编制依据表
f = ROOT / "T24_软件项目管理计划.docx"
d = docx.Document(str(f))
for tr in d.element.body.iter(qn("w:tr")):
    tcs = tr.findall(qn("w:tc"))
    if len(tcs) == 4:
        key = ptext(tcs[0]).strip()
        newv = {"T45": "V1.0", "T46": "V1.0", "T47 及附件": "v1.0 / V1.0"}.get(key)
        if newv:
            ts = list(tcs[2].iter(qn("w:t")))
            for t in ts:
                t.text = ""
            ts[0].text = newv
d.save(str(f))
print("ok")
