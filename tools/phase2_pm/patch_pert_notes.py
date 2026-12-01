"""在 T21、T35 正文补 PERT 口径说明（数字不变，版本号不变，修订表加行）。"""
import copy
import sys
from pathlib import Path

from docx import Document

sys.path.insert(0, str(Path(__file__).parent))
from gantt_owners import add_revision

ROOT = Path(__file__).resolve().parents[2]
P2 = ROOT / "docs/阶段二"

T21_NOTE = "PERT 口径：本成本估计的人工按 PERT 加权平均工期计价，期望工期 = (O + 4M + P) / 6，各活动的 O、M、P 和期望值见 T15。原人工 367,500 元为原基准各活动 PERT 期望人天 245 人天 × 1,500 元/人天；CR-01 新增人工 163/12 人天即 CR01-01 至 CR01-08 八项活动 PERT 期望工期之和，乘 1,500 元/人天得 20,375 元；赶工追加 22.57 活动·天为 T15 中 35 项赶工活动“原期望日”与“批准日”之差的合计。"
T35_NOTE = "PERT 口径：剩余活动的工期一律采用 PERT 加权平均，期望工期 = (O + 4M + P) / 6，O、M、P 和期望值见 T15。不压缩方案按 PERT 期望工期排定，项目于 2027-07-02 结束；组合 1 在此基础上对 35 项活动赶工，更新基准甘特图采用 T15 的“批准日”，未赶工活动的批准日即其 PERT 期望工期。"


def insert_after(doc, anchor_start, text):
    if any(p.text == text for p in doc.paragraphs):
        return False
    anchor = next(p for p in doc.paragraphs if p.text.startswith(anchor_start))
    new = copy.deepcopy(anchor._p)
    anchor._p.addnext(new)
    from docx.text.paragraph import Paragraph
    par = Paragraph(new, anchor._parent)
    for r in par.runs[1:]:
        r._r.getparent().remove(r._r)
    par.runs[0].text = text
    return True


def main():
    f21 = P2 / "T21_成本估计.docx"
    d = Document(str(f21))
    insert_after(d, "工程成本边界：", T21_NOTE)
    d.save(str(f21))
    add_revision(f21, ["V2.1", "2026-12-01", "张雨杰（项目经理）", "正文补 PERT 口径说明：原人工、CR-01 增量和赶工追加的人天均来自 T15 的 PERT 期望工期；数字不变，版本号不变"])
    f35 = P2 / "T35_进度压缩与更新基准甘特图.docx"
    d = Document(str(f35))
    insert_after(d, "日历沿用项目假设表B3/B4", T35_NOTE)
    d.save(str(f35))
    add_revision(f35, ["V1.2", "2026-12-01", "张雨杰（项目经理）", "正文补 PERT 口径说明：不压缩方案和更新基准甘特图的工期来自 T15 的 PERT 期望工期；排程和数字不变，版本号不变"])
    print("ok")


if __name__ == "__main__":
    main()
