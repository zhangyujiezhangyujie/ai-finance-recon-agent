"""按项目经理 2026-11-29 评审意见（7 条），将 T38 质量管理计划由 v0.2 定稿为 v1.0。只改版本、依据、状态和评审确认事项，不改指标。"""
import copy
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

ROOT = Path(__file__).resolve().parents[2]
F = ROOT / "docs" / "阶段二" / "T38_质量管理计划.docx"
doc = Document(str(F))


def set_par(par, text):
    runs = par.runs
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    runs[0].text = text


def set_cell(cell, text):
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    set_par(cell.paragraphs[0], text)


def para(start):
    hits = [p for p in doc.paragraphs if p.text.startswith(start)]
    assert len(hits) == 1, start
    return hits[0]


def row(table, first):
    hits = [r for r in table.rows if r.cells[0].text.startswith(first)]
    assert len(hits) == 1, first
    return hits[0]


def add_row(table, values, after=None):
    src = table.rows[-1]._tr
    tr = copy.deepcopy(src)
    if after is None:
        table._tbl.append(tr)
    else:
        after._tr.addnext(tr)
    from docx.table import _Row
    new = _Row(tr, table)
    for cell, v in zip(new.cells, values):
        set_cell(cell, v)


t = doc.tables
# 1 版本
set_par(para("T38"), "T38　v1.0　2026-12-01　吴梓民（成员 C）编制，项目经理张雨杰评审定稿")
set_par(para("供项目经理及测试岗位评审"), "本版为定稿，已按项目经理 2026-11-29 评审意见修订，纳入《软件项目管理计划》（T24 v2.0）第八章。")
add_row(t[0], ["v1.0", "2026-12-01", "按项目经理评审意见定稿：更新编制依据版本，确认 P95 计算约定，补充质量成本数字和补充工程师代码评审要求，更新第 5.3 节依赖状态。", "成员 C；项目经理定稿"])

# 2 编制依据
set_cell(row(t[1], "T07").cells[0], "T07 v2.1、T11 v2.1")
set_cell(row(t[1], "T24").cells[0], "T24 v2.0 第八章")
r35 = row(t[1], "T35")
set_cell(r35.cells[0], "T35 V1.2 及执行确认单 v1.2")
set_cell(r35.cells[1], "QA2 并行、28/19/7 分批和 20% 返工假设；第三批回归容量与证据复用核验 V0.2（测试工程师已签核）。")
add_row(t[1], ["T39 v1.0", "补充工程师与 QA2 的入场时间、结对和离场安排，质量活动的人员投入。"], after=r35)

# 3 P95
p95 = para("P95 采用最近秩法")
set_par(p95, p95.text.replace("P95 的计算约定由项目经理评审本稿时一并确认。", "该计算约定已经项目经理 2026-12-01 评审确认。"))

# 4 质量成本
qc = para("需求和设计评审属于预防成本")
set_par(qc, "需求和设计评审属于预防成本，测试、回归及交付核验属于评估成本，缺陷返工按实际归集，均映射既有 WBS，不在本计划另加预算。按 T21 V2.1 工作包成本核算：预防成本 6,500 元不变；评估成本在第 1 版 51,000 元基础上增加 CR-01 测试 4,625 元（CR01-06、07）和 QA2 返工 1,551 元，为 57,176 元；失败成本以已触发的 R01、R06 实际超支为主，已由应急储备和 MR-01 承担（与 T24 v2.0 第 8.3 节一致）。T02 F13 已批准成本基准 494,510.06 元、管理储备 49,451.01 元及总预算 543,961.07 元。超出已批工时或预算的处理须经项目经理按变更流程评估批准，C 负责说明对验收及范围的影响。")

# 5 补充工程师代码评审
roles = para("项目经理组织质量评审")
set_par(roles, roles.text + "组合 1 赶工新增的 3 名补充工程师，每次合并请求都须经主岗或技术负责人代码评审后才能合并，评审覆盖率 100%（T24 v2.0 第 8.2 节）。")

# 第 4.3 节第三批容量的状态
cap = para("第三批门槛为第 95.74 个工作日")
set_par(cap, cap.text.replace("由 D 与测试岗位补逐批工时及复用清单；", "D 已在《第三批回归容量与证据复用核验》V0.2 给出逐批工时和复用清单，第三批预计 4.00 小时，测试工程师已于 2026-12-01 签核；"))

# 6 第 5.3 节依赖状态
dep = t[8]
set_cell(row(dep, "逐批回归容量").cells[2], "已完成。第三批回归容量与证据复用核验 V0.2 已由测试工程师签核（2026-12-01），执行确认单 v1.2 第七章已签字。")
set_cell(row(dep, "课堂讲授口径").cells[2], "已完成。项目经理已按课程质量计划模板核对五章、两附件和图表，P95 计算约定已确认（2026-12-01）。")
set_cell(row(dep, "正式质量计划发布").cells[2], "已完成。v1.0 于 2026-12-01 定稿，纳入 T24 v2.0 第八章。")

doc.save(str(F))
print("ok")
