"""T16 第二版：按 T16 V2.1 的网络数据画连通的时标双代号（AOA）网络图。

数据与 tools/phase2_stage2/build.py 完全相同（61 项剩余活动的 ES、EF、TF、紧前），不改任何工期和浮动。
画法：横轴为累计工作日（时标），每个岗位一条泳道，圆圈为事件，实箭线为活动，虚箭线为零工期虚活动；
关键活动（TF = 0）用粗线。泳道标出负责人。全图按工作日切成三段，每段一张图。
"""
import math
import sys
from pathlib import Path

from PIL import Image
from PIL import ImageDraw
from PIL import ImageFont

sys.path.insert(0, str(Path(__file__).parent))
from gantt_owners import OWNER
from gantt_owners import ROOT

FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
LANES = ["PM", "BA", "B1", "B2", "AI", "FE", "QA", "QA2"]
LANE_NAME = {"PM": "项目经理", "BA": "需求分析", "B1": "技术负责人", "B2": "后端（二）", "AI": "AI 算法", "FE": "前端", "QA": "测试", "QA2": "借调测试"}
PX = 80
LEFT = 230
TOP = 110
LH = 130
R = 17
WINDOWS = [(51.5, 71), (70, 90), (89, 109), (108, 127.5)]


def load():
    code = (ROOT / "tools" / "phase2_stage2" / "build.py").read_text(encoding="utf-8")
    ns = {}
    head = code[:code.index("def new(")].replace("R=Path.cwd()", "R=Path(%r)" % str(ROOT))
    exec(compile(head, "phase2_head", "exec"), ns)
    crash = code[code.index("crash=[]"):code.index("critical=")]
    exec(compile("from decimal import Decimal,ROUND_HALF_UP\ndef cash(v):return float(Decimal(str(v)).quantize(Decimal('.01'),rounding=ROUND_HALF_UP))\n" + crash, "phase2_crash", "exec"), ns)
    rem = ns["rem"]
    assert len(rem) == 61
    return rem, ns["finish"], ns["ds"]


def build_network(rem):
    ids = {a["id"] for a in rem}
    nodes = []

    def node(t, lane):
        nodes.append({"t": t, "lane": lane})
        return len(nodes) - 1

    start = node(52.0, None)
    end_of = {}
    acts = []
    dummies = []
    lane_start = {}
    # 传递约简：若紧前 q 已能经另一紧前 p 间接到达，则 q 是重复逻辑，去掉后排程不变
    direct = {a["id"]: [q for q in a["pred"] if q in ids] for a in rem}
    anc = {}

    def ancestors(x):
        if x not in anc:
            res = set()
            for q in direct[x]:
                res.add(q)
                res |= ancestors(q)
            anc[x] = res
        return anc[x]

    reduced = {}
    for x, ps in direct.items():
        reduced[x] = [q for q in ps if not any(q in ancestors(p) for p in ps if p != q)]
    for a in sorted(rem, key=lambda x: (x["ES"], LANES.index(x["role"]))):
        preds = reduced[a["id"]]
        same = [q for q in preds if acts and any(v["id"] == q for v in acts)]
        reuse = None
        for q in same:
            pa = next(v for v in acts if v["id"] == q)
            if pa["role"] == a["role"] and abs(pa["EF"] - a["ES"]) < 1e-6 and not any(v["from"] == end_of[q] for v in acts):
                reuse = q
                break
        if reuse:
            s = end_of[reuse]
        else:
            s = node(a["ES"], a["role"])
        for q in preds:
            if q != reuse:
                dummies.append((end_of[q], s))
        if not preds:
            dummies.append((start, s))
        e = node(a["EF"], a["role"])
        end_of[a["id"]] = e
        acts.append({"id": a["id"], "role": a["role"], "ES": a["ES"], "EF": a["EF"], "TF": a["TF"], "dur": a["dur"], "from": s, "to": e})
    has_succ = {q for a in rem for q in a["pred"]}
    final = None
    last = max(acts, key=lambda v: v["EF"])
    final = last["to"]
    for v in acts:
        if v["id"] not in has_succ and v["to"] != final:
            dummies.append((v["to"], final))
    # 事件编号：按拓扑顺序编号，保证每条箭线 i < j；同时可选时按时间、泳道排序
    import heapq
    edges = [(v["from"], v["to"]) for v in acts] + list(dummies)
    indeg = {i: 0 for i in range(len(nodes))}
    out = {i: [] for i in range(len(nodes))}
    for s_, e_ in edges:
        indeg[e_] += 1
        out[s_].append(e_)

    def key(i):
        return (nodes[i]["t"], LANES.index(nodes[i]["lane"]) if nodes[i]["lane"] else -1, i)

    heap = [key(i) for i in indeg if indeg[i] == 0]
    heapq.heapify(heap)
    order = []
    while heap:
        i = heapq.heappop(heap)[2]
        order.append(i)
        for e_ in out[i]:
            indeg[e_] -= 1
            if indeg[e_] == 0:
                heapq.heappush(heap, key(e_))
    assert len(order) == len(nodes)
    number = {i: k + 1 for k, i in enumerate(order)}
    assert all(number[s_] < number[e_] for s_, e_ in edges)
    return nodes, acts, dummies, number, start, final


def draw(rem, finish, ds):
    nodes, acts, dummies, number, start, final = build_network(rem)
    width = LEFT + int((128 - 51) * PX) + 60
    height = TOP + LH * len(LANES) + 40
    im = Image.new("RGB", (width, height), "white")
    dr = ImageDraw.Draw(im)
    f = ImageFont.truetype(FONT, 22)
    fs = ImageFont.truetype(FONT, 19)

    def X(t):
        return LEFT + (t - 51) * PX

    def Y(lane):
        if lane is None:
            return TOP - 45
        return TOP + LH * LANES.index(lane) + LH // 2

    for t in range(52, 128, 2):
        dr.line((X(t), TOP - 70, X(t), height - 20), fill="#e0e0e0")
        dr.text((X(t) - 10, 8), str(t), font=fs, fill="black")
        dr.text((X(t) - 20, 30), ds(t)[5:], font=fs, fill="black")
    for k, lane in enumerate(LANES):
        y0 = TOP + LH * k
        dr.line((0, y0, width, y0), fill="#e0e0e0")
    cross = {}

    shift = {}
    by_lane = {}
    for i, n in enumerate(nodes):
        by_lane.setdefault(n["lane"], []).append(i)
    for lane, ids in by_lane.items():
        prev = None
        for i in sorted(ids, key=lambda k: nodes[k]["t"]):
            x = X(nodes[i]["t"])
            if prev is not None and x - prev < 2 * R + 6:
                x = prev + 2 * R + 6
            shift[i] = x
            prev = x

    def pos(i):
        n = nodes[i]
        return shift[i], Y(n["lane"])

    def arrow(x1, y1, x2, y2, w, dashed=False):
        L = math.hypot(x2 - x1, y2 - y1)
        if L < 2 * R + 2:
            return
        ux = (x2 - x1) / L
        uy = (y2 - y1) / L
        sx = x1 + ux * R
        sy = y1 + uy * R
        ex = x2 - ux * R
        ey = y2 - uy * R
        if dashed:
            n = int(math.hypot(ex - sx, ey - sy) // 10)
            for k in range(n):
                a0 = k / n
                a1 = (k + 0.55) / n
                dr.line((sx + (ex - sx) * a0, sy + (ey - sy) * a0, sx + (ex - sx) * a1, sy + (ey - sy) * a1), fill="black", width=w)
        else:
            dr.line((sx, sy, ex, ey), fill="black", width=w)
        hx = ex - ux * 12
        hy = ey - uy * 12
        px = -uy * 5
        py = ux * 5
        dr.polygon([(ex, ey), (hx + px, hy + py), (hx - px, hy - py)], fill="black")

    crit_nodes = set()
    for v in acts:
        if v["TF"] == 0:
            crit_nodes.add(v["from"])
            crit_nodes.add(v["to"])
    stubs = {}
    for s, e in dummies:
        x1, y1 = pos(s)
        x2, y2 = pos(e)
        bold = s in crit_nodes and e in crit_nodes and abs(nodes[s]["t"] - nodes[e]["t"]) < 1e-6
        if nodes[s]["lane"] != nodes[e]["lane"] and nodes[s]["lane"] is not None and abs(x2 - x1) > 1.2 * PX:
            stubs.setdefault(e, []).append(s)
            continue
        arrow(x1, y1, x2, y2, 3 if bold else 1, dashed=True)
    for e, srcs in stubs.items():
        x2, y2 = pos(e)
        label = "自 " + "、".join(str(number[q]) for q in sorted(srcs, key=lambda q: number[q]))
        sx = x2 - 22
        sy = y2 - 58
        arrow(sx, sy, x2, y2, 1, dashed=True)
        dr.text((sx - 4, sy), label, font=fs, fill="black", anchor="rm")
    placed = {}
    for v in acts:
        x1, y1 = pos(v["from"])
        x2, y2 = pos(v["to"])
        crit = v["TF"] == 0
        arrow(x1, y1, x2, y2, 4 if crit else 2)
        mx = (x1 + x2) / 2
        top_txt = v["id"]
        bot_txt = f"{v['dur']}日 TF{v['TF']:g}"
        lane = v["role"]
        for txt, base, key, step in [(top_txt, y1 - 26, "t", -22), (bot_txt, y1 + 40, "b", 22)]:
            wtxt = dr.textlength(txt, font=fs)
            left_x = mx - wtxt / 2
            used = placed.setdefault((lane, key), [])
            level = 0
            while any(lv == level and left_x < rx + 6 and lx < left_x + wtxt + 6 for lx, rx, lv in used):
                level += 1
            used.append((left_x, left_x + wtxt, level))
            dr.text((mx, base + step * level), txt, font=fs, fill="black", anchor="ms")
    for i, n in enumerate(nodes):
        x, y = pos(i)
        w = 3 if i in crit_nodes else 2
        dr.ellipse((x - R, y - R, x + R, y + R), outline="black", fill="white", width=w)
        dr.text((x, y), str(number[i]), font=fs, fill="black", anchor="mm")
    x, y = pos(start)
    dr.text((x + R + 4, y - 9), "起点（状态日后第 52 个工作日）", font=fs, fill="black")
    tiles = []
    for k, (a, b) in enumerate(WINDOWS, 1):
        x1 = int(X(a))
        x2 = int(X(b))
        tile = Image.new("RGB", (LEFT + (x2 - x1), height), "white")
        tile.paste(im.crop((x1, 0, x2, height)), (LEFT, 0))
        td = ImageDraw.Draw(tile)
        td.rectangle((0, 0, LEFT - 4, height), fill="white")
        td.text((8, 8), f"工作日（{k}/{len(WINDOWS)}）", font=fs, fill="black")
        td.text((8, 30), "日期", font=fs, fill="black")
        td.text((8, TOP - 55), "起点", font=fs, fill="black")
        for j, lane in enumerate(LANES):
            y0 = TOP + LH * j
            td.line((0, y0, tile.width, y0), fill="#e0e0e0")
            td.text((8, y0 + 32), LANE_NAME[lane], font=f, fill="black")
            td.text((8, y0 + 64), "借调人员" if lane == "QA2" else OWNER[lane], font=f, fill="black")
        td.line((LEFT - 4, 0, LEFT - 4, height), fill="black")
        tiles.append(tile)
    return im, tiles, nodes, acts, dummies, number


CRIT = "#c0392b"
NORM = "#2e5d8a"
DUMMY = "#7a8a99"
LANE_FILL = ["#f6f9fc", "#ffffff"]


def render_tiles(rem, finish, ds, mono=True):
    """2026-12-10：每一段单独绘制，活动标签放在本段可见箭线的中点，不再被拼接处截断。
    mono=True 为黑白版（项目经理 2026-12-10 要求 AOA 保持黑白），mono=False 为彩色版。"""
    CRIT = "black" if mono else globals()["CRIT"]
    NORM = "black" if mono else globals()["NORM"]
    DUMMY = "black" if mono else globals()["DUMMY"]
    LANE_FILL = ["#ffffff", "#ffffff"] if mono else globals()["LANE_FILL"]
    nodes, acts, dummies, number, start, final = build_network(rem)
    height = TOP + LH * len(LANES) + 40
    fs = ImageFont.truetype(FONT, 19)
    f = ImageFont.truetype(FONT, 22)
    shift_t = {}
    by_lane = {}
    for i, n in enumerate(nodes):
        by_lane.setdefault(n["lane"], []).append(i)
    for lane, ids in by_lane.items():
        prev = None
        for i in sorted(ids, key=lambda k: nodes[k]["t"]):
            t = nodes[i]["t"]
            if prev is not None and (t - prev) * PX < 2 * R + 6:
                t = prev + (2 * R + 6) / PX
            shift_t[i] = t
            prev = t
    crit_nodes = set()
    for v in acts:
        if v["TF"] == 0:
            crit_nodes.add(v["from"])
            crit_nodes.add(v["to"])
    tiles = []
    for k, (a, b) in enumerate(WINDOWS, 1):
        width = LEFT + int((b - a) * PX)
        im = Image.new("RGB", (width, height), "white")
        dr = ImageDraw.Draw(im)

        def X(t):
            return LEFT + (t - a) * PX

        def Y(lane):
            if lane is None:
                return TOP - 45
            return TOP + LH * LANES.index(lane) + LH // 2

        def pos(i):
            return X(shift_t[i]), Y(nodes[i]["lane"])

        for j in range(len(LANES)):
            y0 = TOP + LH * j
            dr.rectangle((0, y0, width, y0 + LH), fill=LANE_FILL[j % 2])
            dr.line((0, y0, width, y0), fill="#d5dde6")
        for t in range(52, 128, 2):
            if a - 0.3 <= t <= b + 0.3:
                dr.line((X(t), TOP - 70, X(t), height - 20), fill="#e3e8ee")
                if X(t) - 32 < LEFT or X(t) + 32 > width:
                    continue
                dr.text((X(t), 8), str(t), font=fs, fill="#333333", anchor="mt")
                dr.text((X(t), 30), ds(t)[5:], font=fs, fill="#333333", anchor="mt")

        def arrow(x1, y1, x2, y2, w, col, dashed=False):
            L = math.hypot(x2 - x1, y2 - y1)
            if L < 2 * R + 2:
                return
            ux = (x2 - x1) / L
            uy = (y2 - y1) / L
            sx = x1 + ux * R
            sy = y1 + uy * R
            ex = x2 - ux * R
            ey = y2 - uy * R
            if dashed:
                n = max(1, int(math.hypot(ex - sx, ey - sy) // 10))
                for q in range(n):
                    a0 = q / n
                    a1 = (q + 0.55) / n
                    dr.line((sx + (ex - sx) * a0, sy + (ey - sy) * a0, sx + (ex - sx) * a1, sy + (ey - sy) * a1), fill=col, width=w)
            else:
                dr.line((sx, sy, ex, ey), fill=col, width=w)
            hx = ex - ux * 13
            hy = ey - uy * 13
            px = -uy * 5.5
            py = ux * 5.5
            dr.polygon([(ex, ey), (hx + px, hy + py), (hx - px, hy - py)], fill=col)

        stubs = {}
        for s_, e_ in dummies:
            x1, y1 = pos(s_)
            x2, y2 = pos(e_)
            bold = s_ in crit_nodes and e_ in crit_nodes and abs(nodes[s_]["t"] - nodes[e_]["t"]) < 1e-6
            if nodes[s_]["lane"] != nodes[e_]["lane"] and nodes[s_]["lane"] is not None and abs(x2 - x1) > 1.2 * PX:
                stubs.setdefault(e_, []).append(s_)
                continue
            arrow(x1, y1, x2, y2, 3 if bold else 1, CRIT if bold else DUMMY, dashed=True)
        for e_, srcs in stubs.items():
            x2, y2 = pos(e_)
            label = "自 " + "、".join(str(number[q]) for q in sorted(srcs, key=lambda q: number[q]))
            sx = x2 - 22
            sy = y2 - 68
            arrow(sx, sy, x2, y2, 1, DUMMY, dashed=True)
            tw = dr.textlength(label, font=fs)
            if sx - 4 - tw >= LEFT + 4:
                dr.text((sx - 4, sy), label, font=fs, fill="#555555", anchor="rm")
            else:
                dr.text((sx + 6, sy - 8), label, font=fs, fill="#555555", anchor="lm")
        placed = {}
        for v in acts:
            x1, y1 = pos(v["from"])
            x2, y2 = pos(v["to"])
            crit = v["TF"] == 0
            col = CRIT if crit else NORM
            arrow(x1, y1, x2, y2, 4 if crit else 2, col)
            vis_l = max(x1, LEFT + 2)
            vis_r = min(x2, width - 2)
            if vis_r - vis_l < 30:
                continue
            mx = (vis_l + vis_r) / 2
            for txt, base, key, step in [(v["id"], y1 - 26, "t", -22), (f"{v['dur']}日 TF{v['TF']:g}", y1 + 40, "b", 22)]:
                wtxt = dr.textlength(txt, font=fs)
                cx = min(max(mx, LEFT + wtxt / 2 + 4), width - wtxt / 2 - 4)
                left_x = cx - wtxt / 2
                used = placed.setdefault((v["role"], key), [])
                level = 0
                while any(lv == level and left_x < rx + 10 and lx_ < left_x + wtxt + 10 for lx_, rx, lv in used):
                    level += 1
                used.append((left_x, left_x + wtxt, level))
                dr.text((cx, base + step * level), txt, font=fs, fill=col if crit else "#222222", anchor="ms")
        for i, n in enumerate(nodes):
            x, y = pos(i)
            if x < LEFT - R or x > width + R:
                continue
            c_ = CRIT if i in crit_nodes else NORM
            w = 3 if i in crit_nodes else 2
            dr.ellipse((x - R, y - R, x + R, y + R), outline=c_, fill="white", width=w)
            dr.text((x, y), str(number[i]), font=fs, fill="#222222", anchor="mm")
        x, y = pos(start)
        if LEFT <= x <= width:
            dr.text((x + R + 4, y - 9), "起点（状态日后第 52 个工作日）", font=fs, fill="#222222")
        dr.rectangle((0, 0, LEFT - 4, height), fill="white")
        dr.text((8, 8), f"工作日（{k}/{len(WINDOWS)}）", font=fs, fill="black")
        dr.text((8, 30), "日期", font=fs, fill="black")
        dr.text((8, TOP - 55), "起点", font=fs, fill="black")
        for j, lane in enumerate(LANES):
            y0 = TOP + LH * j
            dr.rectangle((0, y0, LEFT - 4, y0 + LH), fill=LANE_FILL[j % 2])
            dr.line((0, y0, width, y0), fill="#d5dde6")
            dr.text((8, y0 + 32), LANE_NAME[lane], font=f, fill="black" if mono else "#1f3a5f")
            dr.text((8, y0 + 64), "借调人员" if lane == "QA2" else OWNER[lane], font=f, fill="#333333")
        dr.line((LEFT - 4, 0, LEFT - 4, height), fill="black" if mono else "#1f3a5f", width=2)
        if k < len(WINDOWS):
            dr.text((width - 8, height - 8), f"接第 {k + 1} 段 →", font=fs, fill="#555555", anchor="rd")
        if k > 1:
            dr.text((LEFT + 8, height - 8), f"← 接第 {k - 1} 段", font=fs, fill="#555555", anchor="ld")
        lg_y = height - 22
        lx0 = LEFT + 260 if k > 1 else LEFT + 20
        dr.line((lx0, lg_y, lx0 + 40, lg_y), fill=CRIT, width=4)
        dr.text((lx0 + 48, lg_y), "粗线：关键活动（TF = 0）" if mono else "关键活动（TF = 0）", font=fs, fill="#222222", anchor="lm")
        dr.line((lx0 + 260, lg_y, lx0 + 300, lg_y), fill=NORM, width=2)
        dr.text((lx0 + 308, lg_y), "细线：非关键活动" if mono else "非关键活动", font=fs, fill="#222222", anchor="lm")
        for q in range(4):
            dr.line((lx0 + 450 + q * 10, lg_y, lx0 + 455 + q * 10, lg_y), fill=DUMMY, width=1)
        dr.text((lx0 + 498, lg_y), "虚线：虚活动" if mono else "虚活动", font=fs, fill="#222222", anchor="lm")
        tiles.append(im)
    return tiles


if __name__ == "__main__":
    rem, finish, ds = load()
    out = ROOT / "tmp" / "t16"
    out.mkdir(parents=True, exist_ok=True)
    im, tiles, nodes, acts, dummies, number = draw(rem, finish, ds)
    im.save(out / "full.png")
    for k, t in enumerate(tiles, 1):
        t.save(out / f"tile{k}.png")
    print(len(nodes), len(acts), len(dummies), [t.size for t in tiles])


def update_docx(tiles, nodes, acts, dummies, number):
    import copy
    import re
    from docx import Document
    from docx.shared import Cm
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    from docx.oxml.ns import qn

    path = ROOT / "docs" / "阶段二" / "T16_AOA网络图关键路径与浮动时间.docx"
    d = Document(str(path))
    body = d.element.body
    W = qn
    if any("连通时标网络图" in p.text for p in d.paragraphs):
        raise SystemExit("已更新过")
    paras = d.paragraphs
    note = next(p for p in paras if p.text.startswith("AOA采用双代号"))
    heading_tpl = next(p for p in paras if p.text == "完整虚活动事件连接表")
    ij = {v["id"]: (number[v["from"]], number[v["to"]]) for v in acts}

    def set_text(par, text):
        runs = par.runs
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        runs[0].text = text

    set_text(note, "AOA 采用双代号连通时标网络图：横轴为累计工作日，每个岗位一条泳道并标出负责人；圆圈为事件，编号按发生时间排序；实箭线为有工期的活动，箭线上方为活动编号，下方为工期和总浮动 TF；虚箭线为零工期虚活动，表示跨岗位或多项紧前的逻辑关系；距离较远的虚活动不画长斜线，只在终点事件旁画短引线并标“自 N”，表示来自事件 N，完整关系见虚活动表；粗线为关键路径（TF = 0）。起点事件 1 为状态日后第 52 个工作日，终点为 1.4.1-A 完成事件。全图按工作日分 4 段，相邻两段有约 1 个工作日重叠。各活动的 ES、EF、LS、LF、TF、FF 见网络图后的时间参数表，i→j 为图中事件编号。")

    # 1. 删除原逐行分解图，表格前补标题
    elems = list(body)
    img_paras = [el for el in elems if el.tag == W("w:p") and el.xpath(".//w:drawing")]
    first_tbl = None
    for el in img_paras:
        prev = el.getprevious()
        if prev is not None and prev.tag == W("w:p") and prev.xpath('.//w:br[@w:type="page"]'):
            if first_tbl is None:
                first_tbl = el.getnext()
            body.remove(prev)
        nxt = el.getnext()
        gap = copy.deepcopy(note._p)
        for r in gap.findall(W("w:r")):
            gap.remove(r)
        el.addprevious(gap)
        body.remove(el)
    h = copy.deepcopy(heading_tpl._p)
    first_tbl.addprevious(h)
    set_text(Paragraph(h, note._parent), "活动时间参数（i→j 为网络图事件编号）")
    pb = copy.deepcopy(note._p)
    for r in pb.findall(W("w:r")):
        pb.remove(r)
    from docx.oxml import OxmlElement
    ppr = pb.find(W("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        pb.insert(0, ppr)
    pbb = OxmlElement("w:pageBreakBefore")
    ppr.append(pbb)
    h.addprevious(pb) if False else None
    hp = Paragraph(h, note._parent)
    hp.paragraph_format.page_break_before = True

    # 2. 时间参数表第一列改为新事件编号
    for t in d.tables:
        if t.rows[0].cells[0].text == "活动 i→j":
            for r in t.rows[1:]:
                c = r.cells[0]
                aid = c.text.split()[0]
                i, j = ij[aid]
                set_text(c.paragraphs[0], f"{aid} ({i}, {j})")

    # 3. 虚活动表重建
    dtabs = [t for t in d.tables if t.rows[0].cells[0].text == "虚箭线事件"]
    keep = dtabs[0]
    for t in dtabs[1:]:
        prev = t._tbl.getprevious()
        if prev is not None and prev.tag == W("w:p") and prev.xpath('.//w:br[@w:type="page"]'):
            body.remove(prev)
        body.remove(t._tbl)
    tpl_row = copy.deepcopy(keep.rows[1]._tr)
    for r in list(keep.rows)[1:]:
        keep._tbl.remove(r._tr)
    succ_of = {}
    for v in acts:
        succ_of.setdefault(v["from"], []).append(v["id"])
    end_of = {}
    for v in acts:
        end_of.setdefault(v["to"], []).append(v["id"])
    rows = []
    for s, e in sorted(dummies, key=lambda x: (number[x[0]], number[x[1]])):
        if s == 0:
            what = "起点连接 " + "、".join(succ_of.get(e, []))
        elif e == max(range(len(nodes)), key=lambda k: number[k]) or not succ_of.get(e):
            what = "、".join(end_of.get(s, [])) + " 连接终点"
        else:
            what = "、".join(end_of.get(s, [])) + " → " + "、".join(succ_of.get(e, []))
        rows.append([f"{number[s]}→{number[e]}", "0", what])
    for vals in rows:
        tr = copy.deepcopy(tpl_row)
        keep._tbl.append(tr)
        from docx.table import _Row
        row = _Row(tr, keep)
        for cell, v in zip(row.cells, vals):
            for extra in cell.paragraphs[1:]:
                extra._p.getparent().remove(extra._p)
            set_text(cell.paragraphs[0], v)
    keep.rows[0].cells[2].paragraphs[0].runs[0].text = "逻辑关系"

    # 4. 横向小节放 4 张网络图
    body_sect = body.find(W("w:sectPr"))
    portrait = copy.deepcopy(body_sect)
    land = copy.deepcopy(body_sect)
    pg = land.find(W("w:pgSz"))
    w_ = pg.get(W("w:w"))
    h_ = pg.get(W("w:h"))
    pg.set(W("w:w"), h_)
    pg.set(W("w:h"), w_)
    pg.set(W("w:orient"), "landscape")
    end1 = copy.deepcopy(note._p)
    for r in end1.findall(W("w:r")):
        end1.remove(r)
    p1 = end1.find(W("w:pPr"))
    if p1 is None:
        p1 = OxmlElement("w:pPr")
        end1.insert(0, p1)
    p1.append(portrait)
    note._p.addnext(end1)
    anchor = end1
    for k, tile in enumerate(tiles, 1):
        img = ROOT / "tmp" / "t16" / f"tile{k}.png"
        hh = copy.deepcopy(heading_tpl._p)
        anchor.addnext(hh)
        hpar = Paragraph(hh, note._parent)
        set_text(hpar, f"连通时标网络图 {k}/{len(tiles)}（第 {WINDOWS[k - 1][0]:g}–{WINDOWS[k - 1][1]:g} 个工作日）")
        if k > 1:
            hpar.paragraph_format.page_break_before = True
        pic = d.add_paragraph()
        pic.add_run().add_picture(str(img), width=Cm(24))
        hh.addnext(pic._p)
        anchor = pic._p
    end2 = copy.deepcopy(end1)
    end2.find(W("w:pPr")).remove(end2.find(W("w:pPr")).find(W("w:sectPr")))
    end2.find(W("w:pPr")).append(land)
    anchor.addnext(end2)
    d.save(str(path))
    return rows


if __name__ == "__main__" and len(sys.argv) > 1 and sys.argv[1] == "--docx":
    rem, finish, ds = load()
    im, tiles, nodes, acts, dummies, number = draw(rem, finish, ds)
    rows = update_docx(tiles, nodes, acts, dummies, number)
    print("docx ok", len(rows))
