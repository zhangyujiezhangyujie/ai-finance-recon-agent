"""T16 第一版（原基准 V0.5）：按阶段一交接数据画连通的时标双代号（AOA）网络图，画法与第二版 t16_network.py 相同。

数据取 docs/阶段二/D阶段1交接数据.json 的 81 项原基准活动（ES、EF、TF、紧前），不改任何工期和浮动。仅供演讲包使用。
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
LANES = ["EXT", "PM", "BA", "B1", "B2", "AI", "FE", "QA"]
LANE_NAME = {"EXT": "甲方确认", "PM": "项目经理", "BA": "需求分析", "B1": "技术负责人", "B2": "后端（二）", "AI": "AI 算法", "FE": "前端", "QA": "测试", "QA2": "借调测试"}
PX = 80
LEFT = 230
TOP = 110
LH = 130
R = 17
T0 = 0
T1 = 119
WINDOWS = [(-1.5, 20), (19, 40), (39, 60), (59, 80), (79, 100), (99, 120.5)]


def load():
    import datetime
    import json
    data = json.loads((ROOT / "docs" / "阶段二" / "D阶段1交接数据.json").read_text(encoding="utf-8"))
    rem = []
    for a in data["baseline_activities"]:
        rem.append({"id": a["id"], "role": a["role"], "ES": a["ES"], "EF": a["EF"], "TF": a["TF"], "pred": a["pred"], "dur": a["d"]})
    assert len(rem) == 81
    hol = {"2027-01-01", "2027-02-05", "2027-02-08", "2027-02-09", "2027-02-10", "2027-02-11", "2027-02-12", "2027-04-05", "2027-05-03", "2027-05-04", "2027-05-05"}
    days = []
    d = datetime.date(2026, 12, 1)
    while len(days) < 125:
        if d.weekday() < 5 and d.isoformat() not in hol:
            days.append(d.isoformat())
        d += datetime.timedelta(days=1)
    assert len([x for x in days if x <= "2027-05-31"]) == 119
    for a in data["baseline_activities"]:
        if a["d"] > 0:
            assert days[a["ES"]] == a["start"], a["id"]

    def ds(t):
        return days[min(int(t), len(days) - 1)]
    return rem, None, ds


def build_network(rem):
    ids = {a["id"] for a in rem}
    nodes = []

    def node(t, lane):
        nodes.append({"t": t, "lane": lane})
        return len(nodes) - 1

    start = node(float(T0), None)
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
    width = LEFT + int((T1 + 3) * PX) + 60
    height = TOP + LH * len(LANES) + 40
    im = Image.new("RGB", (width, height), "white")
    dr = ImageDraw.Draw(im)
    f = ImageFont.truetype(FONT, 22)
    fs = ImageFont.truetype(FONT, 19)

    def X(t):
        return LEFT + (t - T0 + 2) * PX

    def Y(lane):
        if lane is None:
            return TOP - 45
        return TOP + LH * LANES.index(lane) + LH // 2

    for t in range(T0, T1 + 2, 2):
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
    dr.text((x + R + 4, y - 9), "起点（2026-12-01 开工，第 0 个工作日）", font=fs, fill="black")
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
            td.text((8, y0 + 64), "" if lane == "EXT" else OWNER[lane], font=f, fill="black")
        td.line((LEFT - 4, 0, LEFT - 4, height), fill="black")
        tiles.append(tile)
    return im, tiles, nodes, acts, dummies, number




if __name__ == "__main__":
    rem, finish, ds = load()
    out = Path(sys.argv[1])
    out.mkdir(parents=True, exist_ok=True)
    im, tiles, nodes, acts, dummies, number = draw(rem, finish, ds)
    for k, t in enumerate(tiles, 1):
        t.save(out / f"tile{k}.png")
    print(len(nodes), len(acts), len(dummies), [t.size for t in tiles])
