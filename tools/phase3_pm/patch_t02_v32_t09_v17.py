"""T02 v3.1 → v3.2（G5、G10 按建议值定稿）；T09 v1.6 → v1.7（每月 300 张改为假设表 E8 的 4,500 张）。"""
import copy
import sys
from pathlib import Path

import docx
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[2]


def ptext(p):
    return ''.join(t.text or '' for t in p.iter(qn('w:t')))


def replace_in_doc(doc, old, new, expect=1):
    n = 0
    for p in doc.element.body.iter(qn('w:p')):
        for r in p.iter(qn('w:r')):
            for t in r.findall(qn('w:t')):
                if t.text and old in t.text:
                    t.text = t.text.replace(old, new)
                    n += 1
    if n != expect:
        sys.exit(f'替换次数不符：{old[:30]} 期望 {expect} 实际 {n}')


def find_row(doc, first_cell_text):
    for tr in doc.element.body.iter(qn('w:tr')):
        tcs = tr.findall(qn('w:tc'))
        if tcs and ptext(tcs[0]).strip() == first_cell_text:
            return tr
    sys.exit(f'找不到行：{first_cell_text}')


def set_tc(tc, text):
    ps = tc.findall(qn('w:p'))
    for p in ps[1:]:
        tc.remove(p)
    ts = list(ps[0].iter(qn('w:t')))
    for t in ts:
        t.text = ''
    ts[-1].text = text


def add_version_row(doc, after_version, values):
    tr = find_row(doc, after_version)
    new = copy.deepcopy(tr)
    for tc, v in zip(new.findall(qn('w:tc')), values):
        set_tc(tc, v)
    tr.addnext(new)


# ---------- T02 ----------
t02 = docx.Document(str(ROOT / 'T02_项目假设表.docx'))
replace_in_doc(t02, '预算上限 460,000 元（建议值，待 B 确认）', '预算上限 460,000 元（项目经理 2026-12-15 确认）')
replace_in_doc(t02, '以上商务条款由 B 在 T48 中确认，调整后回填本项', '项目经理 2026-12-15 按本项定稿，B 在 T48 中按本项编写商务条款')
replace_in_doc(t02, '493,491.31 元（建议值，待 D 复核）', '493,491.31 元（项目经理 2026-12-15 确认）')
replace_in_doc(t02, 'D 复核后如有调整，回填本项并提升版本号', '项目经理 2026-12-15 按本项定稿，D 在最终项目报告中按本项提供决算明细')
replace_in_doc(t02, 'G5、G10 中标注“建议值”的项由 B、D 确认后回填，并在版本记录中注明', 'G5、G10 已于 v3.2 由项目经理定稿')
add_version_row(t02, 'v3.1', ['v3.2', '2026-12-15', 'G5 RFP 预算上限与商务条款、G10 实际决算按 v3.0 建议值定稿，取值不变；更新第四节第 6 条。项目经理确认', '项目经理'])
t02.save(str(ROOT / 'T02_项目假设表.docx'))

# ---------- T09 ----------
t09 = docx.Document(str(ROOT / 'T09_范围管理计划.docx'))
replace_in_doc(t09, 'T09 ｜ 计划阶段 ｜ 版本 v1.6', 'T09 ｜ 计划阶段 ｜ 版本 v1.7')
replace_in_doc(t09, '以“某公司每月 300 张报销票据”为背景',
               '以“甲方财务部每月约 4,500 张票据（报销发票约 3,000 张、采购发票约 1,500 张，假设表 E8）”为背景')
replace_in_doc(t09, '《范围管理计划》v1.6（本文件）', '《范围管理计划》v1.7（本文件）')
set_tc(find_row(t09, '文档版本').findall(qn('w:tc'))[1], 'v1.7')
set_tc(find_row(t09, '修订日期').findall(qn('w:tc'))[1], '2026-12-15')
add_version_row(t09, 'v1.6', ['v1.7', '2026-12-15', '场景走查的票据量由“每月 300 张”改为假设表 E8 的每月约 4,500 张，与商业论证 T18 v2.2 一致；其余不变。', '项目经理'])
t09.save(str(ROOT / 'T09_范围管理计划.docx'))
print('ok')
