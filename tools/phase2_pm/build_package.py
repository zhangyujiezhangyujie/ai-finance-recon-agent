"""阶段二提交包：统一页脚，按文件夹复制 Word，并用 LibreOffice 转出 PDF。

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

# (文件夹, 仓库路径, 页脚中的文档名)
PACKAGE = [
    ("01_执行与监控", "T02_项目假设表.docx", "项目假设表"),
    ("01_执行与监控", "T28_跟踪甘特图.docx", "跟踪甘特图"),
    ("01_执行与监控", P2 + "T28附_状态日活动实际进度方案.docx", "状态日活动实际进度方案"),
    ("01_执行与监控", "T29_挣值分析.docx", "挣值分析"),
    ("01_执行与监控", P2 + "MR-01_管理储备动用审批单.docx", "管理储备动用审批单"),
    ("02_变更与第二版基准", P2 + "T30_变更请求_CR-01.docx", "变更请求 CR-01"),
    ("02_变更与第二版基准", P2 + "T30_CR-01_D工期与成本影响估算.docx", "CR-01 工期与成本影响估算"),
    ("02_变更与第二版基准", P2 + "T11_范围说明书（SRS）.docx", "范围说明书（SRS）"),
    ("02_变更与第二版基准", P2 + "T13_WBS定稿.docx", "WBS 定稿"),
    ("02_变更与第二版基准", P2 + "T14_WBS字典.docx", "WBS 字典"),
    ("02_变更与第二版基准", P2 + "T15_活动清单工期估算与前后关系.docx", "活动清单、工期估算与前后关系"),
    ("02_变更与第二版基准", P2 + "T16_AOA网络图关键路径与浮动时间.docx", "AOA 网络图、关键路径与浮动时间"),
    ("02_变更与第二版基准", "T19_基准甘特图.docx", "基准甘特图（原基准）"),
    ("02_变更与第二版基准", P2 + "T35_进度压缩与更新基准甘特图.docx", "进度压缩与更新基准甘特图"),
    ("02_变更与第二版基准", P2 + "T35附_执行事项确认单.docx", "执行事项确认单"),
    ("02_变更与第二版基准", P2 + "T35附_日期容差与销售方相似规则建议.docx", "日期容差与销售方相似规则建议"),
    ("02_变更与第二版基准", P2 + "T35附_第三批回归容量与证据复用核验.docx", "第三批回归容量与证据复用核验"),
    ("02_变更与第二版基准", "T20_里程碑列表.docx", "里程碑列表"),
    ("02_变更与第二版基准", "T07_项目章程.docx", "项目章程"),
    ("02_变更与第二版基准", P2 + "T21_成本估计.docx", "成本估计"),
    ("02_变更与第二版基准", P2 + "T22_成本预算.docx", "成本预算"),
    ("02_变更与第二版基准", P2 + "MR-02_追加预算审批单.docx", "追加预算审批单"),
    ("02_变更与第二版基准", "T18_商业论证与收益测算.docx", "商业论证书"),
    ("02_变更与第二版基准", "T23_NPV_ROI投资回收期测算_预算上限情景.docx", "NPV、ROI 与投资回收期测算"),
    ("03_第二版计划与子计划", "T24_软件项目管理计划.docx", "软件项目管理计划"),
    ("03_第二版计划与子计划", P2 + "T38_质量管理计划.docx", "质量管理计划"),
    ("03_第二版计划与子计划", P2 + "T39_资源管理计划.docx", "资源管理计划"),
    ("03_第二版计划与子计划", P2 + "T39_D活动资源估算.docx", "活动资源估算"),
    ("03_第二版计划与子计划", P2 + "T40_团队性格评估.docx", "团队性格评估"),
    ("04_检查与提交", P2 + "T32_WBS需求映射核对_成员C.docx", "WBS 需求映射核对"),
    ("04_检查与提交", P2 + "T33_CR-01估算与进度复核_成员C.docx", "CR-01 估算与进度复核"),
    ("04_检查与提交", "T25_交叉检查表.docx", "交叉检查表"),
    ("04_检查与提交", "T26_项目管理文档提交清单.docx", "提交清单"),
]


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
    (out / "pages.json").write_text(json.dumps(pages, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps(pages, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
