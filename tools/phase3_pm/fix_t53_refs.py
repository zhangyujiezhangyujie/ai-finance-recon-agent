"""T53 交叉检查整改：T45、T45附、T47、T47附 正文引用的假设表版本 v3.0 → v3.2（G 部分取值未变；版本记录行不改）；
T24 v3.0 表 3-3 标题引用假设表 v2.5 → v3.2（F 部分数字未变）、第十三章引用 T47 v0.2 → v1.0；
T45、T45附、T47附 依据中的 T22 V2.3 → V2.4、T35 V1.2/V1.4 → V1.5、SRS v2.1 → v2.2（数字未变）；
T45 去掉“G10 待 D 复核”和内部交接语句；T49附 页脚统一。脚本可重复运行。"""
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "phase2_pm"))
from docgen import PROJECT, Doc, _font

ROOT = Path(__file__).resolve().parents[2]
P3 = ROOT / "docs" / "阶段三"
PAIRS = {
    "T45_风险管理计划.docx": [
        ("按项目假设表 v3.0 G1", "按项目假设表 v3.2 G1"),
        ("数据依据：项目假设表v3.0", "数据依据：项目假设表v3.2"),
        ("T22 V2.3、T35 V1.4、MR-01", "T22 V2.4、T35 V1.5、MR-01"),
        ("假设表 G2；T35 V1.4", "假设表 G2；T35 V1.5"),
        ("F13/G2；T22 V2.3；MR-02", "F13/G2；T22 V2.4；MR-02"),
        ("T21 V2.2；T35 V1.4", "T21 V2.2；T35 V1.5"),
        ("493,491.31元是待D复核的决算建议", "493,491.31元是收尾时的预计决算"),
        ("交接项目经理：本文件5.4/5.5作为风险登记册v3.0全文；T50更新T24第十一章时保留六节摘要并引用本计划，换入R01–R17。交接C：新增R16/R17及API/云费用边界与T47一致。T24原“EMV可由管理储备覆盖”的说法应同时写明应急缺口和逐笔审批条件；本轮不代替项目经理修改综合计划或假设表。",
         "本计划5.4/5.5为风险登记册v3.0全文，T24 v3.0第十一章为其摘要并引用本计划。R16/R17及API、云费用边界与T47一致。EMV由储备覆盖时，须同时写明应急缺口和逐笔审批条件。"),
    ],
    "T45附_风险识别输入_成员C.docx": [
        ("（T02 v3.0 G1）", "（T02 v3.2 G1）"),
        ("逐项对照 T02 v3.0 F7", "逐项对照 T02 v3.2 F7"),
        ("SRS v2.1、T38 v1.0、T35 V1.2", "SRS v2.2、T38 v1.0、T35 V1.5"),
    ],
    "T47_采购管理计划.docx": [("（T02 v3.0 G1）", "（T02 v3.2 G1）"), ("取自 T02 v3.0 D1", "取自 T02 v3.2 D1")],
    "T47附_采购费用测算_成员D.docx": [
        ("外购。T02 v3.0 G3", "外购。T02 v3.2 G3"),
        ("依据：项目假设表v3.0", "依据：项目假设表v3.2"),
        ("T21 V2.2、T22 V2.3；原T21", "T21 V2.2、T22 V2.4；原T21"),
    ],
    "../../T24_软件项目管理计划.docx": [("关键数字（取自假设表 v2.5）", "关键数字（取自假设表 v3.2 F 部分）"), ("《采购管理计划》（T47 v0.2）", "《采购管理计划》（T47 v1.0）")],
}
for name, pairs in PAIRS.items():
    d = docx.Document(str(P3 / name))
    for old, new in pairs:
        n = 0
        for p in d.element.body.iter(qn("w:p")):
            ts = list(p.iter(qn("w:t")))
            joined = "".join(t.text or "" for t in ts)
            if old in joined:
                hit = [t for t in ts if t.text and old in t.text]
                if hit:
                    hit[0].text = hit[0].text.replace(old, new)
                else:
                    ts[0].text = joined.replace(old, new)
                    for t in ts[1:]:
                        t.text = ""
                n += 1
        if n == 0:
            body = "".join(t.text or "" for t in d.element.body.iter(qn("w:t")))
            assert new in body, (name, old)
            continue
        assert n == 1, (name, old, n)
    d.save(str(P3 / name))

f = P3 / "T49附_进度与成本数据_成员D.docx"
d = docx.Document(str(f))
for sec in d.sections:
    footer = sec.footer
    footer.is_linked_to_previous = False
    for child in list(footer._element):
        footer._element.remove(child)
    par = footer.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _font(par.add_run(f"{PROJECT} · 绩效报告数据交接 · 第 "), 9)
    Doc._page_field(None, par)
    _font(par.add_run(" 页"), 9)
d.save(str(f))
print("ok")
