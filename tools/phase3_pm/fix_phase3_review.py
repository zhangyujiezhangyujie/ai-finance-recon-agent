"""按 T45–T47 评审意见和项目经理 12-15 决定直接修正阶段三成员文档（不加修改记录）。

- T45、T45附、T47、T47附：角色代号“A”统一为“项目经理”；
- T45：删去 3.4 节的课程交接安排句；
- T47：2.2 节去掉模板文件名，改为归档文件名称；
- T46：版本记录措辞；
- T48：写入递交方式、书面答疑和随标附件，去掉“待确认”。
"""
import re
import sys
from pathlib import Path

import docx
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[2]
P3 = ROOT / "docs" / "阶段三"
A_RE = re.compile(r" ?(?<![A-Za-z0-9\-])A(?![A-Za-z0-9\-]) ?")


def paragraphs(doc):
    return list(doc.element.body.iter(qn("w:p")))


def single_run_texts(p):
    return [t for t in p.iter(qn("w:t"))]


def sub_in_doc(doc, func):
    changed = 0
    for p in paragraphs(doc):
        for t in single_run_texts(p):
            if t.text:
                new = func(t.text)
                if new != t.text:
                    t.text = new
                    changed += 1
    return changed


def replace_exact(doc, old, new, expect=1):
    n = 0
    for p in paragraphs(doc):
        ts = single_run_texts(p)
        joined = "".join(t.text or "" for t in ts)
        if old in joined:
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
        sys.exit(f"替换次数不符：{old[:30]} 期望 {expect} 实际 {n}")


def fix_a(s):
    s = s.replace("A 项目经理张雨杰", "项目经理张雨杰")
    if s.strip() == "A 项目经理":
        return s.replace("A 项目经理", "项目经理")
    return A_RE.sub("项目经理", s)


def fix_role_a(name):
    path = P3 / name
    doc = docx.Document(str(path))
    n = sub_in_doc(doc, fix_a)
    return doc, path, n


# T45
doc, path, n = fix_role_a("T45_风险管理计划.docx")
if any("课程交接" in "".join(t.text or "" for t in single_run_texts(p)) for p in paragraphs(doc)):
    replace_exact(doc, "课程交接：12-10至12-12完成T45并交项目经理、C评审，项目经理据此整合T24 v3.0。", "")
doc.save(str(path))
print("T45", n)

doc, path, n = fix_role_a("T45附_风险识别输入_成员C.docx")
doc.save(str(path))
print("T45附", n)

# T47
doc, path, n = fix_role_a("T47_采购管理计划.docx")
replace_exact(doc, "模板及用途", "归档文件")
replace_exact(doc, "make-or-buy analysis.doc自制或外购分析", "自制或外购分析")
replace_exact(doc, "qualified sellers list.doc合格供应商名录", "合格供应商名录")
replace_exact(doc, "contract statement of work.doc、contract.doc服务说明与合同", "服务说明与合同")
replace_exact(doc, "deliverable acceptance form.doc、contract closure notice.doc验收与结项", "验收与结项")
doc.save(str(path))
print("T47", n)

doc, path, n = fix_role_a("T47附_采购费用测算_成员D.docx")
doc.save(str(path))
print("T47附", n)

# T46
path = P3 / "T46_沟通管理计划.docx"
doc = docx.Document(str(path))
replace_exact(doc, "按教材模板形成阶段三沟通/绩效报告", "按教材模板编制沟通管理计划")
doc.save(str(path))
print("T46 ok")

# T48
path = P3 / "T48_RFP.docx"
doc = docx.Document(str(path))
replace_exact(doc, "课设模拟时间与本文件编制日期分别列示。评分细则、投标资格及发标事项的待确认内容见第六节。",
              "课设模拟时间与本文件编制日期分别列示。")
replace_exact(doc, "投标资格（商务评审建议，待 B 确认）", "投标资格")
replace_exact(doc, "提交渠道、接收人和答疑联系方式由甲方随发标通知发布。",
              "电子版建议书发送至甲方财务部招标专用邮箱，纸质密封件一式 3 份于 11 月 16 日 17:00 前送达甲方财务部，逾期不予接收。"
              "答疑只接受书面提问，11 月 6 日截止，甲方统一书面答复全部投标人。"
              "随本文件发布 T11《范围说明书（SRS）》v1.0 的功能需求和验收标准部分作为技术附件。")
replace_exact(doc, "成员 B 复核投标资格、评分细则及拟纳入合同的补充条款。项目经理确认递交和答疑渠道、接收人及随标附件。",
              "递交与答疑方式及随标附件见第四节。")
doc.save(str(path))
print("T48 ok")
