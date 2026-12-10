"""2026-12-10 第二轮补图与改图写入 Word。

新增图：T22 图 1、T38 图 3-3 / 3-4 / 4-1、T40 图 3-1、T24 图 4-1 / 图 12-1。
替换图（数据不变，改彩色或修排版）：T16 网络图 4 幅、T24 图 11-1、T29 图 1、T38 图 3-1 / 3-2、T39 图 4-1 / 4-2、T45 图 4-1 / 5-1。
T16 保持黑白，修拼接处标签截断并去掉网络图后的空白页。T13 树状图函数保留但不执行（项目经理决定不推送）。各文档升版本并加修订记录。

先运行 figs_round2.py、t16_network.render_tiles、draw_t29_ev_standard.py 生成图片到 /tmp/fx/out。
用法：python3 tools/phase2_pm/patch_round2.py
"""
import copy
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm
from PIL import Image

ROOT = Path(__file__).resolve().parents[2]
IMG = Path("/tmp/fx/out")
DATE = "2026-12-10"
PM = "张雨杰（项目经理）"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def body_list(d):
    return list(d.element.body)


def set_text(el, text):
    ts = el.findall(".//" + qn("w:t"))
    ts[0].text = text
    for t in ts[1:]:
        t.text = ""


def replace_in(el, old, new):
    hit = False
    for t in el.findall(".//" + qn("w:t")):
        if t.text and old in t.text:
            t.text = t.text.replace(old, new)
            hit = True
    assert hit, old


def find_para(d, start):
    for e in d.element.body:
        if e.tag == qn("w:p") and "".join(e.itertext()).strip().startswith(start):
            return e
    raise ValueError(start)


def center(el):
    ppr = el.find(qn("w:pPr"))
    if ppr is None:
        ppr = el.makeelement(qn("w:pPr"), {})
        el.insert(0, ppr)
    jc = ppr.find(qn("w:jc"))
    if jc is None:
        jc = ppr.makeelement(qn("w:jc"), {})
        ppr.append(jc)
    jc.set(qn("w:val"), "center")
    for tag in ("w:ind", "w:pageBreakBefore"):
        x = ppr.find(qn(tag))
        if x is not None:
            ppr.remove(x)
    return el


def pic_para(d, png, width_cm):
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = 0
    p.add_run().add_picture(str(png), width=Cm(width_cm))
    p._p.getparent().remove(p._p)
    return p._p


def clone_text(tpl, text):
    e = copy.deepcopy(tpl)
    set_text(e, text)
    return e


def insert_after(anchor, els):
    for e in reversed(els):
        anchor.addnext(e)
    return els[-1]


def replace_images(d, pngs):
    blips = list(d.element.body.iter(A + "blip"))
    assert len(blips) == len(pngs), (len(blips), len(pngs))
    for blip, png in zip(blips, pngs):
        part = d.part.related_parts[blip.get(qn("r:embed"))]
        part._blob = Path(png).read_bytes()
        w, h = Image.open(png).size
        inline = blip
        while inline.tag not in (WP + "inline", WP + "anchor"):
            inline = inline.getparent()
        ext = inline.find(WP + "extent")
        cx = int(ext.get("cx"))
        cy = int(cx * h / w)
        ext.set("cy", str(cy))
        for e in inline.iter(A + "ext"):
            e.set("cy", str(cy))


def add_rev(d, version, text):
    t = next(t for t in d.tables if t.rows[0].cells[0].text.strip() == "版本")
    head = [c.text.strip() for c in t.rows[0].cells]
    tr = copy.deepcopy(t.rows[-1]._tr)
    t._tbl.append(tr)
    vals = {"版本": version, "日期": DATE, "修订人": PM, "修改人": PM, "主要变更": text, "修改内容": text}
    for cell, h in zip(t.rows[-1].cells, head):
        for extra in cell.paragraphs[1:]:
            extra._p.getparent().remove(extra._p)
        set_text(cell.paragraphs[0]._p, vals[h])


def drop_orphan_images(d):
    xml = d.element.xml
    for rid, rel in list(d.part.rels.items()):
        if rel.reltype.endswith("/image") and f'"{rid}"' not in xml:
            d.part.drop_rel(rid)


def a3_landscape_sect(orig):
    s = copy.deepcopy(orig)
    sz = s.find(qn("w:pgSz"))
    sz.set(qn("w:w"), "23811")
    sz.set(qn("w:h"), "16838")
    sz.set(qn("w:orient"), "landscape")
    mar = s.find(qn("w:pgMar"))
    for side in ("top", "bottom", "left", "right"):
        mar.set(qn("w:" + side), "851")
    return s


def sect_para(d, sect):
    p = d.add_paragraph()._p
    p.getparent().remove(p)
    p.get_or_add_pPr().append(copy.deepcopy(sect))
    return p


# ---------------------------------------------------------------- 各文档
def t13():
    path = ROOT / "docs" / "阶段二" / "T13_WBS定稿.docx"
    d = Document(str(path))
    replace_in(body_list(d)[1], "V2.0  2026-11-22", "V2.1  " + DATE)
    p36 = find_para(d, "本版保留原59包结构")
    replace_in(p36, "原T13 V1.0树状图和ProjectLibre结构文件的节点层级仍适用", "第2版树状图见图1，节点层级与ProjectLibre结构文件一致")
    head3 = find_para(d, "三 完整工作包清单")
    lead_tpl = find_para(d, "保留原7个一级分支")
    final = d.element.body.find(qn("w:sectPr"))
    lead = clone_text(lead_tpl, "图1为WBS第2版树状图：7个一级分支、27个二级节点、59个工作包，编码与V1.0相同。橙色底为CR-01扩展的设计与开发包（3.1.2、4.4.4、4.6.1），橙色虚框为CR-01需要适配或验证、但不另计费的7个包（见第二章表）。")
    portrait_end = sect_para(d, final)
    img = pic_para(d, IMG / "T13_WBS树状图.png", 37.0)
    cap = center(clone_text(lead_tpl, "图1　WBS第2版树状图（标出CR-01影响的工作包）"))
    land_end = sect_para(d, a3_landscape_sect(final))
    pb = head3.find(qn("w:pPr"))
    # 插在“三 完整工作包清单”之前：说明句留在竖版页，图单独占一张横版页
    head3.addprevious(lead)
    head3.addprevious(portrait_end)
    head3.addprevious(img)
    head3.addprevious(cap)
    head3.addprevious(land_end)
    add_rev(d, "V2.1", "补图1 WBS第2版树状图（A3横版一页），标出CR-01扩展的3个包和适配验证的7个包；工作包、编码、主责和估算不变。")
    d.save(str(path))


def t22():
    path = ROOT / "docs" / "阶段二" / "T22_成本预算.docx"
    d = Document(str(path))
    replace_in(body_list(d)[1], "V2.3  2026-12-04", "V2.4  " + DATE)
    tpl = find_para(d, "保留状态日前逐日PV累计")
    tbl = tpl.getnext()
    assert tbl.tag == qn("w:tbl")
    lead = clone_text(tpl, "图1为累计成本基准S曲线：蓝线为原成本基准（2027-05-31累计417,375.00元），红线为MR-02批准的新成本基准（2027-06-11累计494,510.06元），两者在状态日前重合；绿线为总预算543,961.07元，新基准与总预算之间为管理储备49,451.01元；状态日另标实际成本AC和挣值EV。曲线点为上表月末累计值。")
    img = pic_para(d, IMG / "T22_累计成本基准S曲线.png", 16.0)
    cap = center(clone_text(tpl, "图1　累计成本基准S曲线（原基准、新基准与总预算，单位：万元）"))
    insert_after(tbl, [lead, img, cap])
    add_rev(d, "V2.4", "补图1累计成本基准S曲线（原基准、MR-02新基准、总预算与管理储备，标状态日AC、EV），金额与月度表不变。")
    d.save(str(path))


def t38():
    path = ROOT / "docs" / "阶段二" / "T38_质量管理计划.docx"
    d = Document(str(path))
    replace_in(body_list(d)[2], "v1.0　2026-12-01", "v1.1　" + DATE)
    replace_images(d, [IMG / "T38_帕累托图.png", IMG / "T38_月度直方图.png"])
    body_tpl = find_para(d, "两张图取自")
    cap_tpl = find_para(d, "图 3-1")
    note_tpl = find_para(d, "课程模拟数据")
    h33 = find_para(d, "3.3 帕累托图")
    last33 = find_para(d, "2027-02 的模拟新增问题数最高")
    h34 = clone_text(h33, "3.4 因果图与控制图")
    l1 = clone_text(body_tpl, "图 3-3 针对阶段二已触发的风险 R01（OCR 识别质量不达标，对应帕累托图中占比最高的“OCR 与字段”类）列出六类可能原因。5.3.2 质量测试前，AI 算法岗位按此图逐项排查，并用固定的 200 张样本复测 Q-1、Q-2 验证改进效果。")
    i1 = pic_para(d, IMG / "T38_因果图.png", 16.0)
    c1 = clone_text(cap_tpl, "图 3-3　R01 OCR 识别质量不达标因果图（鱼骨图）")
    l2 = clone_text(body_tpl, "图 3-4 用同一组 50 个模拟问题的月度新增数画缺陷数控制图（c 图）：中心线 CL = 50 ÷ 7 = 7.14，控制上限 UCL = CL + 3√CL = 15.16，控制下限按 0 计。2027-02 的 15 个接近上限，按规则需要查找原因；各月均未超出控制限。正式执行时改用实际缺陷台账按周绘制。")
    i2 = pic_para(d, IMG / "T38_控制图.png", 16.0)
    c2 = clone_text(cap_tpl, "图 3-4　月度新增质量问题控制图（c 图）")
    n2 = copy.deepcopy(note_tpl)
    insert_after(last33, [h34, l1, i1, c1, l2, i2, c2, n2])
    p45 = find_para(d, "流程为发现、登记、分派")
    l3 = clone_text(body_tpl, "问题处理流程见图 4-1。")
    i3 = pic_para(d, IMG / "T38_问题处理流程图.png", 16.0)
    c3 = clone_text(cap_tpl, "图 4-1　质量问题处理流程图")
    insert_after(p45, [l3, i3, c3])
    add_rev(d, "v1.1", "补图 3-3 R01 因果图、图 3-4 c 控制图（数据同 F15）、图 4-1 问题处理流程图；图 3-1、3-2 改为彩色，数据不变。")
    d.save(str(path))


def t40():
    path = ROOT / "docs" / "阶段二" / "T40_团队性格评估.docx"
    d = Document(str(path))
    replace_in(body_list(d)[2], "版本：v1.0　｜　日期：2026-11-29", "版本：v1.1　｜　日期：" + DATE)
    cap_tpl = find_para(d, "表 3-2")
    body_tpl = find_para(d, "测评说明：")
    tbl = cap_tpl.getnext()
    while tbl.tag != qn("w:tbl"):
        tbl = tbl.getnext()
    lead = clone_text(body_tpl, "图 3-1 把表 3-2 画成威尔逊“果断性 × 回应性”四象限图：C、D 在驾驭型，B 在分析型，项目经理在亲切型，表现型暂无成员。自评没有分值，点位只表示所在象限。")
    img = pic_para(d, IMG / "T40_威尔逊四象限图.png", 13.5)
    cap = clone_text(cap_tpl, "图 3-1　威尔逊社交风格四象限图")
    insert_after(tbl, [lead, img, cap])
    add_rev(d, "v1.1", "补图 3-1 威尔逊社交风格四象限图（标出 4 人和 MBTI 类型），测评结果不变")
    d.save(str(path))


def t24():
    path = ROOT / "T24_软件项目管理计划.docx"
    d = Document(str(path))
    replace_in(body_list(d)[2], "版本：v2.0　｜　日期：2026-12-01", "版本：v2.1　｜　日期：" + DATE)
    replace_images(d, [IMG / "T24_概率影响矩阵.png"])
    cap_tpl = find_para(d, "图 11-1")
    p41 = find_para(d, "承建方采用平衡矩阵型组织")
    i1 = pic_para(d, IMG / "T24_项目组织结构图.png", 16.0)
    c1 = clone_text(cap_tpl, "图 4-1　项目组织结构图（第 2 版，橙色虚框为新增临时人员）")
    insert_after(p41, [i1, c1])
    p173 = find_para(d, "基线批准后的任何变化统一走六步流程")
    i2 = pic_para(d, IMG / "T24_变更控制流程图.png", 16.0)
    c2 = clone_text(cap_tpl, "图 12-1　变更控制流程图")
    insert_after(p173, [i2, c2])
    replace_in(p173, "（T09 第 6.2 节）", "（T09 第 6.2 节，见图 12-1）")
    add_rev(d, "v2.1", "补图 4-1 项目组织结构图（含 3 名补充工程师和 QA2）、图 12-1 变更控制流程图；图 11-1 改为彩色，风险数值不变")
    d.save(str(path))


def t39():
    path = ROOT / "docs" / "阶段二" / "T39_资源管理计划.docx"
    d = Document(str(path))
    replace_in(body_list(d)[2], "版本：v1.0　｜　日期：2026-11-29", "版本：v1.1　｜　日期：" + DATE)
    replace_images(d, [IMG / "T39_资源直方图.png", IMG / "T39_人天对比.png"])
    add_rev(d, "v1.1", "图 4-1、图 4-2 改为彩色（与全套图统一配色），数据不变")
    d.save(str(path))


def t45():
    path = ROOT / "docs" / "阶段三" / "T45_风险管理计划.docx"
    d = Document(str(path))
    replace_in(find_para(d, "T45　V0.1"), "V0.1", "V0.2")
    replace_images(d, [IMG / "T45_RBS.png", IMG / "T45_概率成本影响矩阵.png"])
    add_rev(d, "V0.2", "图4-1 RBS、图5-1概率—影响矩阵按全套图统一字体和配色重绘；矩阵旁注明R10、R11、R16不在格内的原因。风险编号与数值不变。")
    d.save(str(path))


def t16():
    path = ROOT / "docs" / "阶段二" / "T16_AOA网络图关键路径与浮动时间.docx"
    d = Document(str(path))
    replace_in(body_list(d)[1], "V2.1  2026-11-22", "V2.2  " + DATE)
    replace_images(d, [IMG / f"T16_tile{k}.png" for k in range(1, 5)])
    note = find_para(d, "AOA 采用双代号连通时标网络图")
    h = find_para(d, "活动时间参数（i→j")
    ppr = h.find(qn("w:pPr"))
    pb = ppr.find(qn("w:pageBreakBefore"))
    ppr.remove(pb)
    prev = h.getprevious()
    if prev.tag == qn("w:p") and not "".join(prev.itertext()).strip() and prev.find(".//" + qn("w:sectPr")) is None:
        prev.getparent().remove(prev)
    add_rev(d, "V2.2", "网络图4幅每幅单独排版，活动标签不再在拼接处截断，加图例和接续标记；删去网络图后的空白页。仍为黑白，网络数据、事件编号和时间参数不变。")
    d.save(str(path))


def t29():
    path = ROOT / "T29_挣值分析.docx"
    d = Document(str(path))
    replace_in(body_list(d)[2], "V2.8  |  2026-12-10", "V2.9  |  " + DATE)
    replace_images(d, [IMG / "T29_挣值图.png"])
    p = find_para(d, "图 1 按 DOE EVMS Gold Card")
    replace_in(p, "T35 批准的更新进度基准完工日仍为 2027-06-11。", "T35 批准的更新进度基准完工日仍为 2027-06-11。横轴按月标刻度，图中另画 06-11 批准完工线（紫色）；07-13 是不采取压缩措施时按 SPI 外推的完工日，仅作对照。")
    add_rev(d, "V2.9", "图 1 横轴改为按月刻度，增加 2027-06-11 批准完工线，并注明 2027-07-13 是不压缩时的外推完工日；金额口径不变。")
    d.save(str(path))




# ---------------------------------------------------------------- 2026-12-10 用户追加：精简版本记录
CONDENSE = {
    ROOT / "T29_挣值分析.docx": [
        ["V2.0", "2026-11-21", "依据 T02 v2.0 与 D 阶段一交接数据，精算状态日挣值、完工预测并绘制累计趋势图。", "刘毅辉（成员 B）"],
        ["V2.1–V2.3", "2026-11-23～11-24", "按 T28 实绩和 T22 V2.2 核对 MR-02 批准 EAC；补 149 个工作日 EVM 完工预测、全周期及月度 PV、EV、AC 表和报告字段。", "刘毅辉（成员 B）"],
        ["V2.4–V2.7", "2026-12-04", "按批注多次调整挣值图（状态日图、EV / AC 预测虚线、PV 延伸），金额口径不变。", "刘毅辉（成员 B）"],
        ["V2.8–V2.9", "2026-12-10", "按 DOE 标准样式重绘图 1（彩色平滑 S 曲线，标 SV、CV、BAC、EAC、VAC，单列 MR-02 新基准 PV）；横轴按月刻度，加 06-11 批准完工线并注明 07-13 为外推；金额口径不变。", "张雨杰（项目经理）"],
    ],
    ROOT / "docs" / "阶段二" / "T35_进度压缩与更新基准甘特图.docx": [
        ["V0.1–V1.0", "2026-11-22", "比较四种情景，增加组合方案和成本明细；定稿组合 1，批准延期 8 个工作日。", "邓皓天"],
        ["V1.1", "2026-11-22", "修正 MS4 口径为 5 月 10 日，同步 MR-02 预算批准及 1.3.1 投入不追加。", "邓皓天"],
        ["V1.2", "2026-11-29～12-01", "交叉检查 Q2 整改，恢复六方案比较表；图中补注负责人；正文补 PERT 口径说明。排程和成本不变。", "张雨杰（项目经理）"],
        ["V1.4", "2026-12-04", "按教材补 WBS 层级、概要任务和依赖箭线，保留负责人、里程碑及既有排程。", "邓皓天"],
        ["V1.5", "2026-12-10", "参考 MS Project 样式重绘为 A3 横版彩色甘特图，排程数据不变。", "张雨杰（项目经理）"],
    ],
    ROOT / "docs" / "阶段二" / "T11_范围说明书（SRS）.docx": [
        ["v1.1–v1.5", "2026-11-10～11-15", "阶段一校核功能边界、验收样本、阈值和工作包映射，按假设表更新口径，关闭 OI-1、OI-2、OI-6。", "成员 C"],
        ["v2.0", "2026-11-22", "按 CR-01 v1.1 批准范围更新两级审核与验收，阶段二文档沿用 T11 编号。", "成员 C"],
        ["v2.1", "2026-11-24", "按课程模板补 3.5 交付物汇总；回写批准的日期及销售方规则，关闭 OI-3、OI-4、OI-7 并补边界样本。", "成员 C"],
        ["v2.2", "2026-12-10", "补充图 2-1 系统组件图和图 3-1 端到端业务泳道图，需求条目和验收标准不变。", "张雨杰（项目经理）"],
    ],
}


def condense(path, rows):
    d = Document(str(path))
    t = next(t for t in d.tables if t.rows[0].cells[0].text.strip() == "版本")
    tpl = copy.deepcopy(t.rows[-1]._tr)
    for r in list(t.rows)[1:]:
        t._tbl.remove(r._tr)
    for vals in rows:
        tr = copy.deepcopy(tpl)
        t._tbl.append(tr)
        for cell, v in zip(t.rows[-1].cells, vals):
            for extra in cell.paragraphs[1:]:
                extra._p.getparent().remove(extra._p)
            set_text(cell.paragraphs[0]._p, v)
    d.save(str(path))


def t45_title_date():
    path = ROOT / "docs" / "阶段三" / "T45_风险管理计划.docx"
    d = Document(str(path))
    big = find_para(d, "2026-12-09")
    big.getparent().remove(big)
    replace_in(find_para(d, "T45　V0.2"), "T45　V0.2　", "T45　V0.2　2026-12-10　")
    replace_in(find_para(d, "模拟生效日：2027-02-22"), "；课程编制日期见上", "")
    d.save(str(path))


def round2_followup():
    for path, rows in CONDENSE.items():
        condense(path, rows)
    t45_title_date()


if __name__ == "__main__":
    # 项目经理 2026-12-10：T13 不推送，不改；其余写图后精简版本记录、去掉 T45 标题下日期
    for fn in (t22, t38, t40, t24, t39, t45, t16, t29):
        fn()
        print(fn.__name__, "ok")
    round2_followup()
    print("followup ok")
