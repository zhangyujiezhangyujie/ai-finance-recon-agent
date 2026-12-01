"""在 T19 原基准甘特图、T28 跟踪甘特图、T35 更新基准甘特图中标注每项活动的负责人。

排程数据全部沿用原脚本和交接数据，只在图中活动标签旁加负责人姓名，然后按原尺寸替换 docx 中的图片。
岗位与成员的对应关系按 CLAUDE.md、T17 职责分工表：
项目经理 张雨杰；需求分析、测试 吴梓民；前端、后端（二）刘毅辉；技术负责人（后端一）、AI 算法 邓皓天。
T35 中赶工活动另标补充工程师，QA2 为借调测试人员（T39）。
"""
import io
import json
import math
import re
import subprocess
import zipfile
from bisect import bisect_left
from datetime import date
from datetime import timedelta
from pathlib import Path

from docx import Document
from PIL import Image
from PIL import ImageDraw
from PIL import ImageFont

ROOT = Path(__file__).resolve().parents[2]
O = ROOT / "docs" / "阶段二"
TMP = ROOT / "tmp" / "gantt_owners"
TMP.mkdir(parents=True, exist_ok=True)
FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"

OWNER = {
    "PM": "张雨杰",
    "BA": "吴梓民",
    "QA": "吴梓民",
    "FE": "刘毅辉",
    "B2": "刘毅辉",
    "B1": "邓皓天",
    "AI": "邓皓天",
    "EXT": "甲方",
    "QA2": "借调QA2",
}
POOL = {"FE": "前端补充", "B1": "后端补充一", "B2": "后端补充二"}


def font(n):
    return ImageFont.truetype(FONT, n)


BASE = json.loads((O / "D阶段1交接数据.json").read_text(encoding="utf-8"))["baseline_activities"]
BL = {a["id"]: a for a in BASE}
HOL = {date(2027, 1, 1), date(2027, 4, 5)} | {date(2027, 2, d) for d in range(5, 14)} | {date(2027, 5, d) for d in range(1, 6)}
START = date(2026, 12, 1)
END = date(2027, 5, 31)
STATUS = date(2027, 2, 19)


def work(x, hol=HOL):
    return x.weekday() < 5 and x not in hol


def media_order(docx_path):
    """按正文出现顺序返回图片在压缩包中的路径。"""
    d = Document(str(docx_path))
    out = []
    for shape in d.inline_shapes:
        rid = shape._inline.graphic.graphicData.pic.blipFill.blip.embed
        out.append("word/" + d.part.rels[rid].target_ref)
    return out


def replace_media(docx_path, images):
    order = media_order(docx_path)
    assert len(order) == len(images), (docx_path, len(order), len(images))
    with zipfile.ZipFile(docx_path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    for name, img in zip(order, images):
        with zipfile.ZipFile(docx_path) as z:
            old = Image.open(io.BytesIO(z.read(name)))
        assert old.size == img.size, (name, old.size, img.size)
    new = {name: img for name, img in zip(order, images)}
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename in new:
                b = io.BytesIO()
                new[info.filename].save(b, format="PNG")
                data = b.getvalue()
            z.writestr(info, data)
    Path(docx_path).write_bytes(buf.getvalue())


# ---------- T19 原基准 ----------
def t19_images():
    path = ROOT / "T19_基准甘特图.docx"
    d = Document(str(path))
    groups = []
    for t in d.tables:
        if t.rows[0].cells[0].text == "活动" and t.rows[0].cells[1].text == "岗位":
            groups.append([r.cells[0].text.split()[0] for r in t.rows[1:]])
    assert [len(g) for g in groups] == [21, 21, 21, 18]
    f = font(22)
    ft = font(24)
    x0 = 630
    per_day = 4.7
    top = 98
    rh = 39
    images = []
    for k, ids in enumerate(groups, 1):
        h = 929 if k < 4 else 812
        im = Image.new("RGB", (1500, h), "white")
        dr = ImageDraw.Draw(im)
        dr.text((12, 18), f"活动基准甘特图 {k}/4  2026年12月至2027年5月  实条关键 空心非关键 菱形零工期  右列为负责人", font=ft, fill="black")
        for m, label in [(date(2026, 12, 1), "12月"), (date(2027, 1, 1), "1月"), (date(2027, 2, 1), "2月"), (date(2027, 3, 1), "3月"), (date(2027, 4, 1), "4月"), (date(2027, 5, 1), "5月")]:
            x = x0 + (m - START).days * per_day
            dr.line((x, top, x, h), fill="#dddddd")
            dr.text((x + 3, 58), label, font=f, fill="black")
        dr.text((518, 58), "负责人", font=f, fill="black")
        for j, aid in enumerate(ids):
            a = BL[aid]
            y = top + j * rh
            dr.line((0, y + rh, 1500, y + rh), fill="#eeeeee")
            name = a["name"]
            label = f"{aid} {name}"
            while dr.textlength(label, font=f) > 500:
                label = label[:-1]
            if label != f"{aid} {name}":
                label = label[:-1] + "…"
            dr.text((12, y + 8), label, font=f, fill="black")
            dr.text((518, y + 8), OWNER[a["role"]], font=f, fill="black")
            s = date.fromisoformat(a["start"])
            e = date.fromisoformat(a["finish"])
            xs = x0 + (s - START).days * per_day
            if not a["d"]:
                cy = y + 18
                dr.polygon([(xs - 5, cy), (xs, cy - 6), (xs + 5, cy), (xs, cy + 6)], fill="black")
                continue
            xe = x0 + ((e - START).days + 1) * per_day
            fill = "black" if a["TF"] == 0 else "white"
            dr.rectangle((xs, y + 11, max(xs + 4, xe), y + 25), outline="black", fill=fill, width=2)
        images.append(im)
    return path, images


# ---------- T28 跟踪甘特图（沿用 tools/t28/insert_word.py 的版式，历史提交 32782cd） ----------
def t28_images():
    src = subprocess.check_output(["git", "-C", str(ROOT), "show", "e691e71:T28_跟踪甘特图.docx"])
    d0 = Document(io.BytesIO(src))
    weekly = [t for t in d0.tables if len(t.columns) > 20]
    groups = [[r.cells[0].text for r in t.rows[2:]] for t in weekly]
    assert sum(len(g) for g in groups) == 82
    actual = {}
    for t in Document(str(O / "T28附_状态日活动实际进度方案.docx")).tables:
        for r in t.rows:
            c = [v.text for v in r.cells]
            if len(c) == 11 and c[0] in BL:
                actual[c[0]] = c
    workdays = [START + timedelta(days=i) for i in range((END - START).days + 1) if work(START + timedelta(days=i))]

    def parse(s):
        m, k = map(int, s.split("/"))
        return date(2026 if m == 12 else 2027, m, k)

    f = font(28)
    small = font(24)
    W = 2200
    left = 540
    scale = 13.2
    rh = 62
    top = 125

    def panel(ids):
        im = Image.new("RGB", (W, top + len(ids) * rh + 14), "white")
        dr = ImageDraw.Draw(im)

        def text(x, y, s, ft=f):
            dr.text((x, y), s, font=ft, fill="black")

        def xx(v):
            return left + bisect_left(workdays, v) * scale

        for i in range(0, len(workdays), 10):
            x = left + i * scale
            dr.line((x, 85, x, im.height), fill="#dddddd")
            text(x, 12, str(i), small)
            text(x, 44, workdays[i].strftime("%m-%d"), small)
        text(10, 72, "活动 / 岗位 / 负责人", small)
        text(350, 72, "状态 / 进度", small)

        def bar(a, b, y, pct=None):
            x1 = xx(a)
            x2 = xx(b + timedelta(days=1))
            dr.rectangle((x1, y, max(x1 + 2, x2), y + 14), outline="black", fill="white", width=1)
            if pct is not None and pct > 0:
                dr.rectangle((x1, y, x1 + (x2 - x1) * pct, y + 14), fill="black")

        for j, aid in enumerate(ids):
            y = top + j * rh
            loe = aid == "1.3.1-LOE"
            a = BL[aid] if not loe else dict(role="PM", start=str(START), finish=str(END), d=119)
            text(10, y + 2, aid + " " + a["role"], small)
            text(10, y + 30, OWNER[a["role"]], small)
            c = actual.get(aid)
            st = c[6] if c else "持续" if loe else "未开始"
            pct = c[7] if c else "LOE" if loe else "0%"
            text(350, y, st, small)
            text(350, y + 28, pct, small)
            ps = date.fromisoformat(a["start"])
            pf = date.fromisoformat(a["finish"])
            if a["d"] == 0:
                cx = xx(ps) + 4
                cy = y + 13
                dr.polygon([(cx - 5, cy), (cx, cy - 5), (cx + 5, cy), (cx, cy + 5)], outline="black", fill="white")
            else:
                bar(ps, pf, y + 6)
            if loe:
                bar(START, STATUS, y + 38, 1)
            elif c and c[4] != "—":
                ast = parse(c[4])
                af = parse(c[5]) if c[5] != "—" else STATUS
                bar(ast, af, y + 38, int(pct[:-1]) / 100)
                late = sum(work(pf + timedelta(days=i)) for i in range(1, (af - pf).days + 1)) if af > pf else 0
                if late:
                    text(xx(af) + scale + 6, y + 34, ("已逾" if st == "进行中" else "晚") + str(late) + "工作日", small)
            elif ps <= STATUS:
                text(xx(STATUS) + scale + 8, y + 34, "应开未开", small)
        sx = xx(STATUS + timedelta(days=1))
        for y in range(110, im.height, 22):
            dr.line((sx, y, sx, y + 13), fill="black", width=3)
        text(sx + 8, 82, "状态日 02/19", small)
        return im

    images = []
    for ids in groups:
        chunks = math.ceil(len(ids) / 14)
        size = math.ceil(len(ids) / chunks)
        for k in range(0, len(ids), size):
            images.append(panel(ids[k:k + size]))
    assert len(images) == 8
    return ROOT / "T28_跟踪甘特图.docx", images


# ---------- T35 更新基准（排程取自 tools/phase2_stage2/build.py 的计算部分） ----------
def t35_images():
    code = (ROOT / "tools" / "phase2_stage2" / "build.py").read_text(encoding="utf-8")
    head = code[:code.index("def new(")]
    crash_part = code[code.index("crash=[]"):code.index("critical=")]
    ns = {}
    exec(compile(head.replace("R=Path.cwd()", "R=Path(%r)" % str(ROOT)), "phase2_head", "exec"), ns)
    exec(compile("from decimal import Decimal,ROUND_HALF_UP\n" + "def cash(v):return float(Decimal(str(v)).quantize(Decimal('.01'),rounding=ROUND_HALF_UP))\n" + crash_part, "phase2_crash", "exec"), ns)
    S = ns["S"]
    finish = ns["finish"]
    ds = ns["ds"]
    crashed = {c["id"] for c in ns["crash"]}
    assert len(S) == 89 and ds(finish, True) == "2027-06-11"
    f = font(18)
    images = []
    for k in range(0, len(S), 24):
        ch = S[k:k + 24]
        im = Image.new("RGB", (1600, 95 + 32 * len(ch)), "white")
        dr = ImageDraw.Draw(im)
        for tick in range(0, math.ceil(finish) + 1, 10):
            xx = 300 + tick * 9
            dr.line((xx, 55, xx, im.height), fill="#dddddd")
            dr.text((xx, 5), str(tick), font=f, fill="black")
            dr.text((xx, 26), ds(tick)[5:], font=f, fill="black")
        dr.text((0, 30), "活动 岗位 负责人", font=f, fill="black")
        for j, a in enumerate(ch):
            y = 70 + j * 32
            who = OWNER[a["role"]]
            if a["id"] in crashed:
                who += "+" + POOL[a["role"]]
            label = a["id"] + " " + a["role"] + " " + who
            dr.text((0, y - 6), label, font=f, fill="black")
            fill = "black" if a["done"] or a["TF"] == 0 else "white"
            dr.rectangle((300 + a["ES"] * 9, y, 300 + max(a["EF"], a["ES"] + 0.2) * 9, y + 13), outline="black", fill=fill)
        images.append(im)
    return O / "T35_进度压缩与更新基准甘特图.docx", images


def add_revision(docx_path, row):
    d = Document(str(docx_path))
    t = next(t for t in d.tables if t.rows[0].cells[0].text == "版本")
    if any(r.cells[3].text == row[3] or r.cells[2].text == row[3] for r in t.rows):
        return
    import copy
    tr = copy.deepcopy(t.rows[-1]._tr)
    t._tbl.append(tr)
    for cell, v in zip(t.rows[-1].cells, row):
        p = cell.paragraphs[0]
        for r in p.runs[:-1]:
            r._r.getparent().remove(r._r)
        if p.runs:
            p.runs[-1].text = v
        else:
            p.add_run(v)
    d.save(str(docx_path))


if __name__ == "__main__":
    for fn in [t19_images, t28_images, t35_images]:
        path, imgs = fn()
        for i, im in enumerate(imgs, 1):
            im.save(TMP / f"{path.stem}_{i}.png")
        replace_media(path, imgs)
        print("ok", path.name, len(imgs))
    record_revisions()


def record_revisions():
    note = "图中每项活动旁补注负责人（张雨杰：项目经理；吴梓民：需求、测试；刘毅辉：前端、后端二；邓皓天：技术负责人、AI），排程数据不变；为保持各文档引用一致，版本号不变"
    add_revision(ROOT / "T19_基准甘特图.docx", ["V0.2", "2026-12-01", "张雨杰（项目经理）", note])
    add_revision(ROOT / "T28_跟踪甘特图.docx", ["V2.2", "2026-12-01", note, "张雨杰（项目经理）"])
    add_revision(O / "T35_进度压缩与更新基准甘特图.docx", ["V1.2", "2026-12-01", "张雨杰（项目经理）", note + "；赶工活动另标补充工程师，QA2 为借调测试（T39）"])
