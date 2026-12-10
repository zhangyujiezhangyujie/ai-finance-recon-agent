import copy
import sys
from docx import Document
from docx.shared import Emu

src = sys.argv[1]
img = sys.argv[2]
d = Document(src)
P = d.paragraphs


def set_text(p, text):
    runs = p.runs
    runs[0].text = text
    for r in runs[1:]:
        r.text = ""


set_text(P[2], P[2].text.replace("V2.7", "V2.8").replace("2026-12-04", "2026-12-10"))

set_text(P[8], "表 3 按月列示获批 PV 基准，并对状态日前 EV、AC 的比例分摊作辅助核对；分摊值不是逐月实绩。"
         "图 1 中状态日前 EV、AC 按 PV×SPI、EV×1.15 的比例画成平滑累计曲线，仅表示趋势；"
         "状态日后 EV、AC 预测按原基准剩余 PV 曲线形状拉伸至 EVM 预计完工日 2027-07-13，"
         "EV 到达原 BAC 417,375.00 元，AC 到达 EAC 479,981.25 元。")

set_text(P[12], "图 1 按 DOE EVMS Gold Card 标准挣值图样式绘制：红色实线为原基准 PV（月末累计值与状态日值平滑连接，"
         "2027-05-31 到达原 BAC 417,375.00 元），紫色点线为 MR-02 批准新基准 PV（2027-02-22 起，2027-06-11 到达 494,510.06 元）；"
         "EV、AC 状态日前为实线，状态日后为长虚线预测。状态日处标 SV（EV−PV = −38,804.69 元，SPI 0.80）"
         "和 CV（EV−AC = −23,282.81 元，CPI 0.87）；右侧标 BAC、EAC（原 BAC ÷ CPI = 479,981.25 元）"
         "及 VAC（BAC−EAC = −62,606.25 元），BAC 上方为原管理储备 41,737.50 元。"
         "图中 EAC 为原范围的 CPI 外推，不含 CR-01 与组合 1 赶工/测试费用；MR-02 批准 EAC 仍为 494,510.06 元，"
         "T35 批准的更新进度基准完工日仍为 2027-06-11。")

set_text(P[14], "图 1  挣值分析图：PV、EV、AC 与 SV、CV、BAC、EAC、VAC（元）")

# revision row
t = d.tables[0]
last = t.rows[-1]._tr
new = copy.deepcopy(last)
last.addnext(new)
row = t.rows[-1]
vals = ["V2.8", "2026-12-10",
        "按 DOE 标准挣值图样式重绘图 1（彩色）：PV、EV、AC 改为平滑 S 曲线；EV、AC 状态日后用长虚线预测，"
        "EV 至原 BAC、AC 至 EAC 479,981.25 元；标注 SV、CV、BAC、EAC、VAC 与管理储备，并单列 MR-02 新基准 PV。"
        "相应修改图 1 说明和表 3 说明，金额口径不变。",
        "张雨杰（项目经理）"]
for c, v in zip(row.cells, vals):
    ps = c.paragraphs
    set_text(ps[0], v)
    for extra in ps[1:]:
        extra._p.getparent().remove(extra._p)

# replace image, keep width, fix height to new aspect
from PIL import Image
w, h = Image.open(img).size
blip_rels = [r for r in d.part.rels.values() if "image" in r.reltype]
assert len(blip_rels) == 1
blip_rels[0].target_part._blob = open(img, "rb").read()
for inl in d.element.body.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}inline"):
    ext = inl.find("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")
    cx = int(ext.get("cx"))
    cy = int(cx * h / w)
    ext.set("cy", str(cy))
    for e in inl.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}ext"):
        e.set("cy", str(cy))
d.save(src)
print("patched")
