"""阶段二精简提交包（清单见 package_list.py）：统一页脚，按文件夹复制 Word，并用 LibreOffice 转出 PDF。

用法：python3 tools/phase2_pm/build_package.py <输出目录> [--fix-footers]
--fix-footers 会把仓库中提交范围内文档的页脚统一为
“AI财务票据整理与异常对账智能体 · 文档名 · 第 X 页”，只改页脚，不改正文。
"""
import json
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

sys.path.insert(0, str(Path(__file__).parent))
from docgen import PROJECT
from docgen import _font

ROOT = Path(__file__).resolve().parents[2]
P2 = "docs/阶段二/"

# 精简提交包：清单见 package_list.py（只含老师原文要求的文件 + T26 提交清单）
from package_list import FOOTER
from package_list import entries

PACKAGE = [(folder, p, FOOTER[p]) for folder, p in entries()]


def set_footer(path, name):
    doc = Document(str(path))
    for sec in doc.sections:
        footer = sec.footer
        footer.is_linked_to_previous = False
        body = footer._element
        for child in list(body):
            body.remove(child)
        par = footer.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _font(par.add_run(f"{PROJECT} · {name} · 第 "), 9)
        from docgen import Doc
        Doc._page_field(None, par)
        _font(par.add_run(" 页"), 9)
    doc.save(str(path))


def pdf_pages(pdf):
    out = subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True).stdout
    for line in out.splitlines():
        if line.startswith("Pages:"):
            return int(line.split()[1])
    return 0


def main():
    out = Path(sys.argv[1])
    fix = "--fix-footers" in sys.argv
    missing = [p for _, p, _ in PACKAGE if not (ROOT / p).exists()]
    if missing:
        print("缺少文件：", missing)
    if fix:
        for _, p, name in PACKAGE:
            if (ROOT / p).exists():
                set_footer(ROOT / p, name)
    if out.exists():
        shutil.rmtree(out)
    pages = {}
    for folder, p, _ in PACKAGE:
        src = ROOT / p
        if not src.exists():
            continue
        for kind in ["Word", "PDF"]:
            (out / kind / folder).mkdir(parents=True, exist_ok=True)
        dst = out / "Word" / folder / src.name
        shutil.copy2(src, dst)
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out / "PDF" / folder), str(dst)], capture_output=True)
        pdf = out / "PDF" / folder / (src.stem + ".pdf")
        pages[p] = pdf_pages(pdf)
    (out.parent / (out.name + "_pages.json")).write_text(json.dumps(pages, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps(pages, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
