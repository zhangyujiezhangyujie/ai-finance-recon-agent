"""T13 WBS 定稿 v2.0：按阶段一 V1.0 的格式补“WBS 缩进层级清单”。

59 个工作包的编码和名称与 V1.0 完全相同，因此复制 V1.0 的缩进清单表，
只给 CR-01 涉及的 10 个工作包加“（CR-01）”标注。结构与编码不变，版本号不变，修订表加一行。

用法：python3 tools/phase2_pm/patch_t13_indent.py
"""
import copy
import re
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[2]
SRC = ROOT / "T13_WBS定稿.docx"
DST = ROOT / "docs/阶段二/T13_WBS定稿.docx"
TITLE = "WBS 缩进层级清单"
CR01 = ["3.1.2", "4.6.1", "4.4.4", "5.2.1", "5.3.1", "5.3.2", "5.4.1", "5.4.2", "7.1.1", "7.2.2"]
NOTE = (
    "下表沿用 V1.0 的缩进层级格式，按 V2.0 范围基线 FinAgent-WBS-BL-2.0 列出全部节点。"
    "项目根节点及一级、二级汇总行加粗，三级行为 59 个工作包；序号为清单行号，WBS 编码保留在名称中。"
    "CR-01 未新增或删除工作包，名称后标“（CR-01）”的 10 个工作包为两级审核变更涉及的包，变化内容见第二章。"
)
REV = [
    "V2.0 补图",
    "2026-12-04",
    "张雨杰（项目经理）",
    "按 V1.0 格式补 WBS 缩进层级清单（95 行，含 59 个工作包），标注 CR-01 涉及的 10 个包；结构、编码与估算不变，版本号不变。",
]


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def el_text(el):
    return "".join(t.text or "" for t in el.iter(W + "t")).strip()


def body_index(body, text):
    for i, el in enumerate(body.iterchildren()):
        if el_text(el) == text:
            return i
    raise ValueError(text)


def set_par_text(par, text):
    runs = par.runs
    runs[0].text = text
    for r in runs[1:]:
        r._element.getparent().remove(r._element)


def main():
    src = Document(str(SRC))
    dst = Document(str(DST))
    body = dst.element.body
    if any(el_text(el) == TITLE for el in body.iterchildren()):
        print("已存在，跳过")
        return

    table = None
    for t in src.tables:
        if t.rows[0].cells[0].text == "序号" and len(t.rows) == 95:
            table = t
    tbl = copy.deepcopy(table._tbl)
    for sz in tbl.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sz"):
        sz.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "20")
    for szcs in tbl.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}szCs"):
        szcs.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "20")

    from docx.table import Table
    new_table = Table(tbl, dst.element.body)
    marked = 0
    for row in new_table.rows[1:]:
        name = row.cells[1]
        txt = name.text.strip()
        for code in CR01:
            if txt.startswith(code + " "):
                name.paragraphs[0].runs[-1].text += "（CR-01）"
                marked += 1
    assert marked == 10, marked

    # 小标题沿用“一级分支 1”的格式，说明段沿用第一章正文格式
    elems = list(body.iterchildren())
    head = copy.deepcopy(elems[body_index(body, "一级分支 1")])
    note = copy.deepcopy(elems[5])
    from docx.text.paragraph import Paragraph
    set_par_text(Paragraph(head, dst.element.body), TITLE)
    set_par_text(Paragraph(note, dst.element.body), NOTE)

    anchor = elems[body_index(body, "二 变更工作包及估算归属")]
    anchor.addprevious(head)
    anchor.addprevious(note)
    anchor.addprevious(tbl)

    rev = dst.tables[0]
    new_row = copy.deepcopy(rev.rows[-1]._tr)
    rev._tbl.append(new_row)
    for cell, text in zip(rev.rows[-1].cells, REV):
        set_par_text(cell.paragraphs[0], text)

    dst.save(str(DST))
    print("ok", marked)


if __name__ == "__main__":
    main()
