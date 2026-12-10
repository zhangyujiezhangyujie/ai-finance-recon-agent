"""A3 横版甘特图（参考 MS Project 导出样式，彩色版，项目经理 2026-12-10 同意甘特图用彩色）。

左侧为带格线的表格（WBS / 活动 / 负责人 / 工期 / 开始 / 完成），右侧为“月 + 周”两层时间刻度的横道图。
关键活动为红色条，非关键活动为蓝色条，概要任务为带端钩的细黑条，里程碑为实心菱形。
依赖箭线：关键链为红色，非关键链为蓝色；跨页前置在负责人后用文字注明。
底部只列本图实际用到的图例，项目名、文档名和页码分区放置，互不重叠。
排程数据只读自 docs/阶段二 下的 D 交接数据，不改任何数值。

用法：python3 tools/phase2_pm/gantt_a3.py t19 输出目录
"""
import json
import math
import sys
from datetime import date
from datetime import timedelta
from pathlib import Path

import matplotlib

matplotlib.use("Agg")

from matplotlib import font_manager
from matplotlib import patheffects
from matplotlib import pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.patches import FancyArrowPatch
from matplotlib.patches import Polygon
from matplotlib.patches import Rectangle

ROOT = Path(__file__).resolve().parents[2]
DATA = ROOT / "docs" / "阶段二"
FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
font_manager.fontManager.addfont(FONT)
plt.rcParams["font.family"] = font_manager.FontProperties(fname=FONT).get_name()
plt.rcParams["pdf.fonttype"] = 42

PROJECT = "AI财务票据整理与异常对账智能体"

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

WBS_NAMES = {
    "1": "项目管理",
    "1.1": "启动",
    "1.2": "计划",
    "1.3": "监控",
    "1.4": "收尾",
    "2": "需求分析",
    "2.1": "需求调研",
    "2.2": "需求分析",
    "2.3": "SRS 编写与评审",
    "3": "系统设计",
    "3.1": "架构设计",
    "3.2": "数据库设计",
    "3.3": "接口设计",
    "3.4": "AI 模型方案设计",
    "4": "开发实现",
    "4.1": "票据采集与 OCR 识别",
    "4.2": "票据分类与信息抽取",
    "4.3": "对账规则引擎",
    "4.4": "AI 异常检测与预警",
    "4.5": "报表与可视化",
    "4.6": "用户与权限管理",
    "5": "测试",
    "5.1": "单元测试",
    "5.2": "集成测试",
    "5.3": "系统测试",
    "5.4": "用户验收测试",
    "6": "部署上线",
    "6.1": "环境搭建",
    "6.2": "数据迁移",
    "6.3": "上线发布",
    "7": "培训与交付",
    "7.1": "用户培训",
    "7.2": "文档交付",
    "7.3": "项目验收",
}

SPRING = (date(2027, 2, 5), date(2027, 2, 13))

# 页面几何（毫米）
PW = 420
PH = 297
L = 10
R = 410
TOP = 14
HEAD = 10
FOOT_TOP = 271
COLS = [
    ("WBS", 10, 22),
    ("活动名称", 32, 60),
    ("负责人", 92, 14),
    ("工期", 106, 9),
    ("开始", 115, 13),
    ("完成", 128, 13),
]
CX0 = 141
FS = 6.2
GRAY = "#9a9a9a"
LIGHT = "#d8d8d8"
RED = "#e8706a"
RED_LINE = "#d0312d"
BLUE = "#8cb8e8"
BLUE_LINE = "#3b78c9"
EDGE_R = "#b0302b"
EDGE_B = "#3b6ea8"
DONE = "#9e9e9e"


def wbs_key(code):
    return [int(p) for p in code.split(".")]


def build_rows(acts, milestones, loe, end_label=None):
    """按 WBS 层级排序，插入一级、二级概要行，里程碑紧跟其完成依据活动。"""
    by_l2 = {}
    for a in acts:
        l2 = ".".join(a["wbs"].split(".")[:2])
        by_l2.setdefault(l2, []).append(a)
    ms_after = {}
    for m in milestones:
        ms_after.setdefault(m["after"], []).append(m)
    rows = []
    for l1 in sorted({k.split(".")[0] for k in WBS_NAMES}, key=int):
        l2s = sorted([k for k in WBS_NAMES if k.startswith(l1 + ".")], key=wbs_key)
        rows.append(dict(kind="L1", code=l1, name=WBS_NAMES[l1], l2s=l2s))
        for l2 in l2s:
            rows.append(dict(kind="L2", code=l2, name=WBS_NAMES[l2]))
            items = list(by_l2.get(l2, []))
            if l2 == "1.3":
                items.insert(0, loe)
            items.sort(key=lambda a: (wbs_key(a["wbs"]), a["order"]))
            for a in items:
                rows.append(a)
                for m in ms_after.get(a["id"], []):
                    rows.append(m)
    for r in rows:
        if r["kind"] in ("L1", "L2"):
            kids = [x for x in rows if x["kind"] in ("act", "loe") and (x["wbs"] + ".").startswith(r["code"] + ".")]
            r["start"] = min(x["start"] for x in kids)
            r["finish"] = max(x["finish"] for x in kids)
            r["d"] = None
    return rows


def split_pages(rows, pages=2):
    """在二级概要行处切页，使各页行数尽量平均。"""
    if pages == 1:
        return [rows]
    cuts = [i for i, r in enumerate(rows) if r["kind"] in ("L1", "L2") and i > 0]
    best = min(cuts, key=lambda i: abs(i - len(rows) / 2))
    if rows[best - 1]["kind"] == "L1":
        best -= 1
    return [rows[:best], rows[best:]]


class Page:
    def __init__(self, pdf, meta, rows, page_no, page_total, nrows):
        self.meta = meta
        self.rows = rows
        self.fig = plt.figure(figsize=(PW / 25.4, PH / 25.4))
        ax = self.fig.add_axes([0, 0, 1, 1])
        ax.set_xlim(0, PW)
        ax.set_ylim(PH, 0)
        ax.axis("off")
        self.ax = ax
        self.pdf = pdf
        self.page_no = page_no
        self.page_total = page_total
        self.y0 = TOP + HEAD
        self.rh = (FOOT_TOP - 3 - self.y0) / nrows
        self.d0 = meta["axis_start"]
        self.d1 = meta["axis_end"]
        self.mm_per_day = (R - CX0) / ((self.d1 - self.d0).days + 1)
        self.pos = {}

    def x(self, d):
        return CX0 + (d - self.d0).days * self.mm_per_day

    def text(self, x, y, s, size=FS, weight="normal", ha="left", va="center"):
        t = self.ax.text(x, y, s, fontsize=size, ha=ha, va=va, color="black", zorder=6)
        if weight == "bold":
            t.set_path_effects([patheffects.withStroke(linewidth=size * 0.06, foreground="black")])
        return t

    def line(self, xs, ys, lw=0.3, color="black", ls="-", z=1):
        self.ax.plot(xs, ys, lw=lw, color=color, ls=ls, zorder=z, solid_capstyle="butt")

    def draw_frame(self):
        m = self.meta
        self.text(L, 8, m["title"], size=11, weight="bold")
        self.text(R, 8, m["subtitle"], size=7.5, ha="right")
        yb = self.y0 + len(self.rows) * self.rh
        # 表头
        self.line([L, R], [TOP, TOP], lw=0.6)
        self.line([L, R], [self.y0, self.y0], lw=0.6)
        self.line([L, R], [yb, yb], lw=0.6)
        heads = self.meta.get("heads", [c[0] for c in COLS])
        for (name, x, w), head in zip(COLS, heads):
            self.line([x, x], [TOP, yb], lw=0.3)
            self.text(x + w / 2, TOP + HEAD / 2, head, size=6.8 if len(head) < 5 else 5.8, weight="bold", ha="center")
        self.line([CX0, CX0], [TOP, yb], lw=0.6)
        self.line([R, R], [TOP, yb], lw=0.6)
        self.line([L, L], [TOP, yb], lw=0.6)
        if heads[3] == "工期":
            self.text(COLS[3][1] + COLS[3][2] / 2, TOP + HEAD / 2 + 3, "(工作日)", size=4.6, ha="center")
        mid = TOP + HEAD / 2
        self.line([CX0, R], [mid, mid], lw=0.3)
        # 月层
        d = date(self.d0.year, self.d0.month, 1)
        while d <= self.d1:
            nxt = date(d.year + (d.month == 12), d.month % 12 + 1, 1)
            xa = max(self.x(d), CX0)
            xb = min(self.x(nxt), R)
            if xb - xa > 16:
                self.text((xa + xb) / 2, TOP + HEAD / 4, f"{d.year}年{d.month}月", size=6.8, weight="bold", ha="center")
            if self.x(d) > CX0:
                self.line([self.x(d), self.x(d)], [TOP, mid], lw=0.3)
                self.line([self.x(d), self.x(d)], [self.y0, yb], lw=0.35, color=GRAY, z=0)
            d = nxt
        # 周层（每周一）
        d = self.d0 + timedelta(days=(7 - self.d0.weekday()) % 7)
        while d <= self.d1:
            xx = self.x(d)
            self.line([xx, xx], [mid, self.y0], lw=0.25)
            self.line([xx, xx], [self.y0, yb], lw=0.2, color=LIGHT, z=0)
            if xx + 4 < R:
                self.text(xx + 0.6, mid + HEAD / 4, f"{d.month}/{d.day}", size=5, ha="left")
            d += timedelta(days=7)
        # 春节假期
        xa = self.x(SPRING[0])
        xb = self.x(SPRING[1] + timedelta(days=1))
        self.ax.add_patch(Rectangle((xa, self.y0), xb - xa, yb - self.y0, facecolor="none", edgecolor=LIGHT, hatch="////", lw=0, zorder=0))
        self.text((xa + xb) / 2, yb - 2, "春节", size=5, ha="center")
        for k in self.meta.get("vlines", []):
            xx = self.x(k["date"] + timedelta(days=1))
            self.line([xx, xx], [self.y0, yb], lw=0.8, ls=(0, (4, 2)), z=5)
            self.text(xx + 0.8, yb - 2, k["label"], size=5.5, weight="bold")

    def draw_rows(self):
        for i, r in enumerate(self.rows):
            yt = self.y0 + i * self.rh
            yc = yt + self.rh / 2
            self.line([L, CX0], [yt + self.rh, yt + self.rh], lw=0.15, color=GRAY)
            kind = r["kind"]
            bold = "bold" if kind in ("L1", "L2", "ms") else "normal"
            indent = {"L1": 0, "L2": 1.8}.get(kind, 3.6)
            code = r["code"] if kind in ("L1", "L2") else r["id"]
            self.text(COLS[0][1] + 1 + indent, yc, code, weight=bold)
            self.text(COLS[1][1] + 1 + indent, yc, self.fit(r["name"], COLS[1][2] - 2 - indent), weight=bold)
            if kind in ("act", "loe", "ms"):
                self.text(COLS[2][1] + COLS[2][2] / 2, yc, r["owner"] if kind != "ms" else "", ha="center")
            if "cells" in r:
                cells = r["cells"]
            else:
                cells = [self.fmt_d(r["d"]) if r.get("d") is not None else "", r["start"].strftime("%m-%d"), r["finish"].strftime("%m-%d")]
            for c, v in zip(COLS[3:], cells):
                self.text(c[1] + c[2] / 2, yc, v, ha="center", weight=bold)
            self.draw_bar(r, yt, yc)

    @staticmethod
    def fmt_d(d):
        if isinstance(d, float) and abs(d - round(d)) > 1e-6:
            return f"{d:.2f}"
        return str(int(round(d)))

    @staticmethod
    def width(s, size):
        per = size * 0.3528
        return sum(per if ord(ch) > 0x2e80 else per * 0.55 for ch in s)

    def fit(self, s, width_mm):
        per = FS * 0.3528 * 1.0
        out = ""
        w = 0
        for ch in s:
            cw = per if ord(ch) > 0x2e80 else per * 0.55
            if w + cw > width_mm:
                return out[:-1] + "…"
            out += ch
            w += cw
        return out

    def draw_bar(self, r, yt, yc):
        kind = r["kind"]
        xs = self.x(r["start"])
        xe = self.x(r["finish"] + timedelta(days=1))
        if "xs_d" in r:
            xs = CX0 + r["xs_d"] * self.mm_per_day
            xe = CX0 + r["xe_d"] * self.mm_per_day
        bh = self.rh * 0.42
        if kind in ("L1", "L2"):
            h = self.rh * (0.22 if kind == "L1" else 0.16)
            self.ax.add_patch(Rectangle((xs, yc - h), xe - xs, h, facecolor="black", lw=0, zorder=3))
            hook = min(1.0, (xe - xs) / 3)
            for xx, sgn in ((xs, 1), (xe, -1)):
                self.ax.add_patch(Polygon([(xx, yc - h), (xx + sgn * hook, yc), (xx, yc + h * 1.2)], closed=True, facecolor="black", lw=0, zorder=3))
            self.pos[r["code"]] = (xs, xe, yc)
            return
        if kind == "ms" or (kind == "act" and r["d"] == 0):
            xm = xe if kind == "ms" else xs
            if kind == "ms" and "xs_d" in r:
                xm = xe
            s = self.rh * 0.32
            solid = kind == "ms" and not r.get("hollow")
            self.ax.add_patch(Polygon([(xm - s, yc), (xm, yc - s), (xm + s, yc), (xm, yc + s)], closed=True, facecolor="black" if solid else "white", edgecolor="black", lw=0.5, zorder=4))
            label = r.get("label") or (f"{r['id']} {r['finish'].strftime('%m-%d')}" if kind == "ms" else r["owner"])
            for b in r.get("baseline", []):
                bx = self.x(b[1] + timedelta(days=1))
                bs = s * 0.75
                self.ax.add_patch(Polygon([(bx - bs, yc + s * 0.6), (bx, yc + s * 0.6 - bs), (bx + bs, yc + s * 0.6), (bx, yc + s * 0.6 + bs)], closed=True, facecolor=GRAY, lw=0, zorder=2))
            label = label + self.cross_note(r)
            if xm + s + 0.8 + self.width(label, 5.6) > R - 0.5:
                self.text(xm - s - 0.8, yc, label, size=5.6, weight="bold" if solid else "normal", ha="right")
            else:
                self.text(xm + s + 0.8, yc, label, size=5.6, weight="bold" if solid else "normal")
            self.pos[r["id"]] = (xm, xm, yc)
            return
        if kind == "loe":
            self.ax.add_patch(Rectangle((xs, yc - bh / 2), xe - xs, bh, facecolor="white", edgecolor="black", hatch="......", lw=0.4, zorder=3))
        else:
            for b in r.get("baseline", []):
                bxs = self.x(b[0])
                bxe = self.x(b[1] + timedelta(days=1))
                self.ax.add_patch(Rectangle((bxs, yc + bh / 2 + 0.1), bxe - bxs, bh * 0.45, facecolor=GRAY, lw=0, zorder=2))
            crit = r.get("crit")
            if r.get("hide_bar"):
                pass
            else:
                fc = r.get("fill") or (RED if crit else BLUE)
                ec = r.get("edge") or (EDGE_R if crit else EDGE_B)
                self.ax.add_patch(Rectangle((xs, yc - bh / 2), max(xe - xs, 0.4), bh, facecolor=fc, edgecolor=ec, lw=0.35, zorder=3))
                if r.get("progress"):
                    pw = max(xe - xs, 0.4) * r["progress"]
                    self.ax.add_patch(Rectangle((xs, yc - bh * 0.14), pw, bh * 0.28, facecolor="black", lw=0, zorder=4))
            if r.get("hide_bar") and r.get("baseline"):
                xe = self.x(r["baseline"][0][1] + timedelta(days=1))
                xs = self.x(r["baseline"][0][0])
        if kind == "loe":
            self.pos[r["id"]] = (xs, xe, yc)
            return
        label = (r.get("label") or r["owner"]) + self.cross_note(r)
        if xe + 1 + self.width(label, 5.6) > R - 0.5:
            self.text(xs - 0.9, yc, label, size=5.6, ha="right")
        else:
            self.text(xe + 0.9, yc, label, size=5.6)
        self.pos[r["id"]] = (xs, xe, yc)

    def cross_note(self, r):
        here = {x.get("id") for x in self.rows}
        far = [p for p in r.get("preds", []) if p not in here and p in self.meta["page_of"]]
        if not far:
            return ""
        return "  ←" + "、".join(f"{p}（第{self.meta['page_of'][p]}页）" for p in far)

    def draw_links(self, crit_links):
        for r in self.rows:
            if r["kind"] not in ("act", "ms"):
                continue
            if r["id"] not in self.pos:
                continue
            sxs, sxe, syc = self.pos[r["id"]]
            for p in r.get("preds", []):
                if p not in self.pos:
                    continue
                pxs, pxe, pyc = self.pos[p]
                crit = (p, r["id"]) in crit_links
                color = RED_LINE if crit else BLUE_LINE
                lw = 0.45 if crit else 0.3
                xv = pxe + 0.7
                half = self.rh * 0.21
                ms = r["kind"] == "ms" or r.get("d") == 0
                top = syc - (self.rh * 0.32 if ms else half)
                if sxs >= xv + 0.8:
                    self.line([pxe, xv, xv, sxs - 0.2], [pyc, pyc, syc, syc], lw=lw, color=color, z=2)
                    self.arrow(sxs - 1.0, syc, sxs, syc, color)
                else:
                    if ms:
                        xv = sxs
                    self.line([pxe, xv, xv], [pyc, pyc, top - 0.9], lw=lw, color=color, z=2)
                    self.arrow(xv, top - 1.0, xv, top, color)

    def arrow(self, x1, y1, x2, y2, color):
        self.ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="-|>,head_length=0.9,head_width=0.45", mutation_scale=1.6, color=color, lw=0.3, zorder=5, shrinkA=0, shrinkB=0))

    def draw_footer(self):
        y1 = FOOT_TOP
        y2 = PH - 8
        self.line([L, R], [y1, y1], lw=0.6)
        self.line([L, R], [y2, y2], lw=0.6)
        self.line([L, L], [y1, y2], lw=0.6)
        self.line([R, R], [y1, y2], lw=0.6)
        self.line([90, 90], [y1, y2], lw=0.4)
        self.line([370, 370], [y1, y2], lw=0.4)
        self.text(L + 2, y1 + 4, "项目：" + PROJECT, size=6.5)
        self.text(L + 2, y1 + 9, "文档：" + self.meta["doc"], size=6.5)
        self.text(L + 2, y1 + 14, "版本日期：" + self.meta["date"], size=6.5)
        self.text(390, (y1 + y2) / 2, f"第 {self.page_no} / {self.page_total} 页", size=7.5, ha="center")
        items = self.meta["legend"]
        cols = 4
        cw = (370 - 92) / cols
        for k, (key, label) in enumerate(items):
            cx = 94 + (k % cols) * cw
            cy = y1 + 3.5 + (k // cols) * 4.4
            self.legend_sample(key, cx, cy)
            self.text(cx + 14, cy, label, size=6)

    def legend_sample(self, key, x, y):
        ax = self.ax
        if key == "crit":
            ax.add_patch(Rectangle((x, y - 0.9), 11, 1.8, facecolor=RED, edgecolor=EDGE_R, lw=0.35))
        elif key == "noncrit":
            ax.add_patch(Rectangle((x, y - 0.9), 11, 1.8, facecolor=BLUE, edgecolor=EDGE_B, lw=0.35))
        elif key == "base":
            ax.add_patch(Rectangle((x, y - 0.9), 11, 1.2, facecolor="white", edgecolor="black", lw=0.45))
            ax.add_patch(Rectangle((x, y + 0.45), 11, 0.6, facecolor=GRAY, lw=0))
        elif key == "summary":
            ax.add_patch(Rectangle((x, y - 0.8), 11, 0.8, facecolor="black", lw=0))
            for xx, sgn in ((x, 1), (x + 11, -1)):
                ax.add_patch(Polygon([(xx, y - 0.8), (xx + sgn * 1, y), (xx, y + 1)], closed=True, facecolor="black", lw=0))
        elif key == "ms":
            ax.add_patch(Polygon([(x + 5.5 - 1.3, y), (x + 5.5, y - 1.3), (x + 5.5 + 1.3, y), (x + 5.5, y + 1.3)], closed=True, facecolor="black", edgecolor="black", lw=0.5))
        elif key == "zero":
            ax.add_patch(Polygon([(x + 5.5 - 1.3, y), (x + 5.5, y - 1.3), (x + 5.5 + 1.3, y), (x + 5.5, y + 1.3)], closed=True, facecolor="white", edgecolor="black", lw=0.5))
        elif key == "loe":
            ax.add_patch(Rectangle((x, y - 0.9), 11, 1.8, facecolor="white", edgecolor="black", hatch="......", lw=0.4))
        elif key == "clink":
            self.line([x, x + 10], [y, y], lw=0.45, color=RED_LINE)
            self.arrow(x + 10, y, x + 11, y, RED_LINE)
        elif key == "nlink":
            self.line([x, x + 10], [y, y], lw=0.3, color=BLUE_LINE)
            self.arrow(x + 10, y, x + 11, y, BLUE_LINE)
        elif key == "spring":
            ax.add_patch(Rectangle((x, y - 1.2), 11, 2.4, facecolor="none", edgecolor="#b0b0b0", hatch="////", lw=0))
        elif key == "done":
            ax.add_patch(Rectangle((x, y - 0.9), 11, 1.8, facecolor=DONE, edgecolor="#555555", lw=0.35))
        elif key == "progress":
            ax.add_patch(Rectangle((x, y - 0.9), 11, 1.8, facecolor=BLUE, edgecolor=EDGE_B, lw=0.35))
            ax.add_patch(Rectangle((x, y - 0.25), 6, 0.5, facecolor="black", lw=0))
        elif key == "baseline":
            ax.add_patch(Rectangle((x, y - 0.6), 11, 0.9, facecolor=GRAY, lw=0))
        elif key == "basems":
            ax.add_patch(Polygon([(x + 5.5 - 1, y), (x + 5.5, y - 1), (x + 5.5 + 1, y), (x + 5.5, y + 1)], closed=True, facecolor=GRAY, lw=0))
        elif key == "status":
            self.line([x + 5.5, x + 5.5], [y - 1.6, y + 1.6], lw=0.8, ls=(0, (4, 2)))

    def save(self, crit_links):
        self.draw_frame()
        self.draw_rows()
        self.draw_links(crit_links)
        self.draw_footer()
        self.pdf.savefig(self.fig)
        return self.fig


def render(meta, rows, crit_links, out_pdf, out_png_prefix, pages=2):
    chunks = split_pages(rows, pages)
    meta["page_of"] = {r.get("id"): k for k, c in enumerate(chunks, 1) for r in c if r.get("id")}
    nrows = max(len(c) for c in chunks)
    pngs = []
    with PdfPages(out_pdf) as pdf:
        for k, chunk in enumerate(chunks, 1):
            pg = Page(pdf, meta, chunk, k, len(chunks), nrows)
            fig = pg.save(crit_links)
            png = f"{out_png_prefix}_p{k}.png"
            fig.savefig(png, dpi=meta.get("dpi", 220))
            pngs.append(png)
            plt.close(fig)
    return pngs


def baseline_acts():
    data = json.loads((DATA / "D阶段1交接数据.json").read_text(encoding="utf-8"))
    acts = []
    for k, a in enumerate(data["baseline_activities"]):
        acts.append(dict(
            kind="act",
            id=a["id"],
            wbs=a["wbs"],
            name=a["name"],
            owner=OWNER[a["role"]],
            d=a["d"],
            start=date.fromisoformat(a["start"]),
            finish=date.fromisoformat(a["finish"]),
            crit=a["TF"] == 0,
            preds=list(a["pred"]),
            ES=a["ES"],
            EF=a["EF"],
            order=k,
        ))
    return acts


def critical_links(acts):
    by = {a["id"]: a for a in acts}
    links = set()
    for a in acts:
        for p in a["preds"]:
            q = by.get(p)
            if q and q["crit"] and a["crit"] and abs(q["EF"] - a["ES"]) < 1e-6:
                links.add((p, a["id"]))
    return links


def t19(out):
    acts = baseline_acts()
    by = {a["id"]: a for a in acts}
    ms_def = [
        ("MS0", "项目启动", "1.1.3-A"),
        ("MS1", "需求基线确认", "2.3.2-C"),
        ("MS2", "系统设计评审通过", "3.3.2-A"),
        ("MS3", "开发完成、功能冻结", "4.4.4-F"),
        ("MS4", "系统测试完成", "5.3.2-A"),
        ("MS5", "用户验收测试通过", "5.4.2-A"),
        ("MS6", "项目验收移交", "7.3.2-A"),
    ]
    ms = []
    for code, name, after in ms_def:
        f = by[after]["finish"]
        ms.append(dict(kind="ms", id=code, name=f"{code} {name}", owner="", d=0, start=f, finish=f, preds=[after], after=after, crit=True))
    loe = dict(kind="loe", id="1.3.1-LOE", wbs="1.3.1", name="持续监控支持（LOE，非网络活动）", owner="张雨杰", d=119, start=date(2026, 12, 1), finish=date(2027, 5, 31), preds=[], order=-1)
    rows = build_rows(acts, ms, loe)
    links = critical_links(acts) | {(m["after"], m["id"]) for m in ms}
    meta = dict(
        title="T19 基准甘特图（原进度基准，2026-12-01 至 2027-05-31，119 个工作日）",
        subtitle="横轴：日历日，上层月份、下层每周一日期；工期按工作日计，春节 02-05 至 02-13 不排工作",
        doc="T19_基准甘特图",
        date="2026-12-10",
        axis_start=date(2026, 11, 30),
        axis_end=date(2027, 6, 6),
        legend=[("crit", "关键活动（总浮动 0）"), ("noncrit", "非关键活动"), ("summary", "WBS 概要任务"), ("ms", "里程碑（右侧标日期）"), ("zero", "零工期活动"), ("loe", "持续活动（LOE）"), ("clink", "关键依赖（FS）"), ("nlink", "非关键依赖（FS）"), ("spring", "春节假期（不排工作）")],
    )
    out.mkdir(parents=True, exist_ok=True)
    return render(meta, rows, links, out / "T19_基准甘特图_A3.pdf", str(out / "T19_基准甘特图_A3"))


POOL = {"FE": "前端补充", "B1": "后端补充一", "B2": "后端补充二"}


def workdays(holidays, n=240):
    out = []
    d = date(2026, 12, 1)
    while len(out) < n:
        if d.weekday() < 5 and d not in holidays:
            out.append(d)
        d += timedelta(days=1)
    return out


def t35(out):
    data = json.loads((DATA / "D阶段2交接数据.json").read_text(encoding="utf-8"))
    hol = {date.fromisoformat(h) for h in data["calendar"]["holidays"]}
    days = workdays(hol)
    axis0 = date(2026, 11, 30)
    base = {a["id"]: a for a in baseline_acts()}
    crit_ids = set(data["critical_path"])
    crashed = {c["id"] for c in data["crash_cost_details"]}

    def off(v, end=False):
        k = math.floor(round(v, 6))
        frac = round(v - k, 6)
        if end and frac == 0 and k > 0:
            return (days[k - 1] - axis0).days + 1.0
        return (days[k] - axis0).days + frac

    def cal(v, end=False):
        k = math.ceil(round(v, 6)) - 1 if end else math.floor(round(v, 6))
        return days[max(0, k)]

    acts = []
    for k, a in enumerate(data["scenarios"][0]["activities"]):
        es = a["ES"]
        ef = a["EF"]
        zero = abs(ef - es) < 1e-9
        start = cal(es)
        finish = cal(ef, True) if not zero else start
        owner = OWNER[a["role"]]
        label = owner + ("+" + POOL[a["role"]] if a["id"] in crashed else "")
        name = a["name"] if not a["id"].startswith("CR") else "CR-01 " + a["name"]
        if a["id"] in crashed:
            label += "（赶工）"
        r = dict(
            kind="act",
            id=a["id"],
            wbs=a["wbs"],
            name=name,
            owner=owner,
            label=label,
            d=0 if zero else round(ef - es, 2),
            start=start,
            finish=finish,
            xs_d=off(es),
            xe_d=off(ef, True),
            crit=a["id"] in crit_ids,
            preds=list(a["pred"]),
            ES=es,
            EF=ef,
            order=k,
        )
        if a.get("done"):
            r["fill"] = DONE
            r["edge"] = "#555555"
            r["label"] = label + " 已完成"
            r["crit"] = False
        b = base.get(a["id"])
        if b and b["d"] > 0:
            r["baseline"] = [(b["start"], b["finish"])]
        acts.append(r)
    by = {a["id"]: a for a in acts}
    ms_def = [
        ("MS0", "项目启动", "1.1.3-A", date(2026, 12, 1)),
        ("MS1", "需求基线确认", "2.3.2-C", date(2026, 12, 18)),
        ("MS2", "系统设计评审通过", "3.3.2-A", date(2027, 1, 8)),
        ("MS3", "开发完成、功能冻结", "CR01-04", date(2027, 3, 26)),
        ("MS4", "系统测试完成", "5.3.2-A", date(2027, 4, 22)),
        ("MS5", "用户验收测试通过", "5.4.2-A", date(2027, 5, 10)),
        ("MS6", "项目验收移交", "7.3.2-A", date(2027, 5, 27)),
        ("项目结束", "", "1.4.1-A", date(2027, 5, 31)),
    ]
    ms = []
    for code, name, after, old in ms_def:
        a = by[after]
        if code == "MS4":
            a = max((by["5.3.2-A"], by["CR01-07"]), key=lambda v: v["xe_d"])
        f = a["finish"]
        want = data["milestones"].get(code)
        if want:
            assert str(f) == want, (code, f, want)
        lab = f"{code} {f.strftime('%m-%d')}"
        if f != old:
            lab += f"（原 {old.strftime('%m-%d')}）"
        preds = [after]
        if code == "MS4":
            preds.append("CR01-07")
        ms.append(dict(kind="ms", id=code, name=(code + " " + name).strip(), owner="", d=0, start=f, finish=f, xs_d=a["xe_d"], xe_d=a["xe_d"], preds=preds, after=after, crit=True, label=lab, baseline=[(old, old)] if f != old else []))
    loe = dict(kind="loe", id="1.3.1-LOE", wbs="1.3.1", name="持续监控支持（LOE，非网络活动）", owner="张雨杰", d=None, start=date(2026, 12, 1), finish=date(2027, 6, 11), preds=[], order=-1, cells=["持续", "12-01", "06-11"])
    rows = build_rows(acts, ms, loe)
    links = set()
    for a in acts:
        for p in a["preds"]:
            q = by.get(p)
            if q and q["crit"] and a["crit"] and abs(q["EF"] - a["ES"]) < 0.011:
                links.add((p, a["id"]))
    links |= {(m["after"], m["id"]) for m in ms}
    meta = dict(
        title="T35 更新基准甘特图（组合1 赶工与测试快速跟进，项目结束 2027-06-11）",
        subtitle="状态日 2027-02-19 前为实绩；之后按 PERT 期望工期排程；灰条为原基准（T19）；春节、清明、劳动节、端午不排工作",
        doc="T35_进度压缩与更新基准甘特图",
        date="2026-12-10",
        axis_start=axis0,
        axis_end=date(2027, 6, 13),
        vlines=[dict(date=date(2027, 2, 19), label="状态日 02-19")],
        legend=[("crit", "关键活动（更新后关键路径）"), ("noncrit", "非关键活动"), ("done", "状态日前已完成（实绩）"), ("baseline", "原基准（T19）"), ("summary", "WBS 概要任务"), ("ms", "里程碑（括号内为原基准日期）"), ("basems", "原基准里程碑"), ("zero", "零工期活动"), ("loe", "持续活动（LOE）"), ("clink", "关键依赖（FS）"), ("nlink", "非关键依赖（FS）"), ("status", "状态日")],
    )
    out.mkdir(parents=True, exist_ok=True)
    return render(meta, rows, links, out / "T35_更新基准甘特图_A3.pdf", str(out / "T35_更新基准甘特图_A3"))


def t28(out):
    from docx import Document
    status = date(2027, 2, 19)
    hol = {date(2027, 1, 1), date(2027, 4, 5)} | {date(2027, 2, d) for d in range(5, 14)} | {date(2027, 5, d) for d in range(1, 6)}
    actual = {}
    for t in Document(str(DATA / "T28附_状态日活动实际进度方案.docx")).tables:
        for row in t.rows:
            c = [v.text for v in row.cells]
            if len(c) == 11:
                actual[c[0]] = c

    def parse(v):
        m, k = map(int, v.split("/"))
        return date(2026 if m == 12 else 2027, m, k)

    def late(a, b):
        n = 0
        d = a + timedelta(days=1)
        while d <= b:
            if d.weekday() < 5 and d not in hol:
                n += 1
            d += timedelta(days=1)
        return n

    acts = baseline_acts()
    for a in acts:
        c = actual.get(a["id"])
        a["baseline"] = [(a["start"], a["finish"])] if a["d"] > 0 else []
        st = c[6] if c else "未开始"
        pct = c[7] if c else "0%"
        a["cells"] = [pct, "—", "—"]
        if c and c[4] != "—":
            ast = parse(c[4])
            af = parse(c[5]) if c[5] != "—" else status
            a["cells"] = [pct, ast.strftime("%m-%d"), parse(c[5]).strftime("%m-%d") if c[5] != "—" else "—"]
            a["start"] = ast
            a["finish"] = af
            a["progress"] = int(pct.rstrip("%")) / 100
            n = late(a["baseline"][0][1], af) if a["baseline"] and af > a["baseline"][0][1] else 0
            if st == "已完成":
                a["label"] = a["owner"] + (f" 晚{n}工作日" if n else "")
            else:
                a["label"] = a["owner"] + f" 进行中{pct}" + (f" 已逾{n}工作日" if n else "")
            if a["d"] == 0:
                a["label"] = a["owner"]
        else:
            a["hide_bar"] = True
            a["label"] = a["owner"] + (" 应开未开" if a["start"] <= status else "")
    by = {a["id"]: a for a in acts}
    ms_def = [
        ("MS0", "项目启动", "1.1.3-A", True),
        ("MS1", "需求基线确认", "2.3.2-C", True),
        ("MS2", "系统设计评审通过", "3.3.2-A", True),
        ("MS3", "开发完成、功能冻结", "4.4.4-F", False),
        ("MS4", "系统测试完成", "5.3.2-A", False),
        ("MS5", "用户验收测试通过", "5.4.2-A", False),
        ("MS6", "项目验收移交", "7.3.2-A", False),
    ]
    base = {a["id"]: a for a in baseline_acts()}
    ms = []
    for code, name, after, done in ms_def:
        f = base[after]["finish"]
        lab = f"{code} 实际 {f.strftime('%m-%d')}" if done else f"{code} 基准 {f.strftime('%m-%d')}（未到）"
        ms.append(dict(kind="ms", id=code, name=f"{code} {name}", owner="", d=0, start=f, finish=f, preds=[after], after=after, crit=True, label=lab, hollow=not done, cells=["100%" if done else "0%", f.strftime("%m-%d") if done else "—", f.strftime("%m-%d") if done else "—"]))
    loe = dict(kind="loe", id="1.3.1-LOE", wbs="1.3.1", name="持续监控支持（LOE，非网络活动）", owner="张雨杰", d=None, start=date(2026, 12, 1), finish=status, preds=[], order=-1, cells=["持续", "12-01", "—"], baseline=[(date(2026, 12, 1), date(2027, 5, 31))])
    rows = build_rows(acts, ms, loe)
    for r in rows:
        if r["kind"] in ("L1", "L2"):
            kids = [base.get(x["id"], dict(start=date(2026, 12, 1), finish=date(2027, 5, 31))) for x in rows if x["kind"] in ("act", "loe") and (x["wbs"] + ".").startswith(r["code"] + ".")]
            if kids:
                r["start"] = min(k["start"] for k in kids)
                r["finish"] = max(k["finish"] for k in kids)
    links = critical_links(baseline_acts()) | {(m["after"], m["id"]) for m in ms}
    meta = dict(
        title="T28 跟踪甘特图（状态日 2027-02-19，第 52 个工作日）",
        subtitle="上条为实际（黑色细线为完成比例），下方灰条为原基准（T19）；只有灰条表示尚未开始；关键与否按原基准判定",
        doc="T28_跟踪甘特图",
        date="2026-12-10",
        axis_start=date(2026, 11, 30),
        axis_end=date(2027, 6, 6),
        heads=["WBS", "活动名称", "负责人", "完成%", "实际开始", "实际完成"],
        vlines=[dict(date=status, label="状态日 02-19")],
        legend=[("crit", "关键活动（实际）"), ("noncrit", "非关键活动（实际）"), ("progress", "黑色细线：完成比例"), ("baseline", "原基准（T19）"), ("summary", "WBS 概要任务（按基准）"), ("ms", "已达成里程碑"), ("zero", "零工期活动 / 未到里程碑"), ("loe", "持续活动（LOE）"), ("clink", "关键依赖（FS）"), ("nlink", "非关键依赖（FS）"), ("status", "状态日"), ("spring", "春节假期（不排工作）")],
    )
    out.mkdir(parents=True, exist_ok=True)
    return render(meta, rows, links, out / "T28_跟踪甘特图_A3.pdf", str(out / "T28_跟踪甘特图_A3"))


if __name__ == "__main__":
    which = sys.argv[1]
    out = Path(sys.argv[2])
    print(globals()[which](out))
