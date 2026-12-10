"""2026-12-10 第二轮补图与旧图统一配色。

新增：T13 WBS 第 2 版树状图、T22 累计成本基准 S 曲线、T38 因果图 / 控制图 / 问题处理流程图、
T40 威尔逊社交风格四象限图、T24 项目组织结构图 / 变更控制流程图。
重绘（数据不变，改彩色）：T24 概率—影响矩阵、T38 帕累托图与月度直方图、T39 资源直方图与人天对比、
T45 RBS 与概率—成本影响矩阵。
配色、字体与 srs_figures.py 相同。

用法：python3 tools/phase2_pm/figs_round2.py 输出目录
"""
import itertools
import json
import sys
from pathlib import Path

import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parent))

import srs_figures
from srs_figures import AI
from srs_figures import CR
from srs_figures import DECIDE
from srs_figures import EDGE
from srs_figures import LINE
from srs_figures import NAVY
from srs_figures import PERSON
from srs_figures import SYSTEM
from srs_figures import Canvas

import matplotlib.dates as mdates
from matplotlib import patheffects
from matplotlib import pyplot as plt
from matplotlib import ticker
from matplotlib.patches import FancyBboxPatch
from matplotlib.patches import Polygon
from matplotlib.patches import Rectangle

ROOT = Path(__file__).resolve().parents[2]
RED = "#c0392b"
BLUE = "#2e6db4"
GREEN = "#1e8c3a"
PURPLE = "#8e44ad"
GRAY = "#7f8c8d"
CR_FILL = "#fbe3d3"
LOW = "#dff0d8"
MID = "#fcf3cf"
HIGH = "#f5c6c0"
FS_TICK = 9


def _axes_style(ax):
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.spines["left"].set_color("#555555")
    ax.spines["bottom"].set_color("#555555")
    ax.tick_params(labelsize=FS_TICK, colors="#333333")
    ax.grid(axis="y", color="#e3e8ee", lw=0.8, zorder=0)
    ax.set_axisbelow(True)


def _bold(t, color):
    t.set_path_effects([patheffects.withStroke(linewidth=0.5, foreground=color)])
    return t


# ---------------------------------------------------------------- T13 WBS 树
WBS_L1 = [
    ("1", "项目管理", [("1.1", "启动", ["1.1.1 立项与商业论证", "1.1.2 项目章程与组织授权", "1.1.3 项目启动会"]),
                    ("1.2", "计划", ["1.2.1 范围与进度成本计划", "1.2.2 综合管理计划与基线评审"]),
                    ("1.3", "监控", ["1.3.1 进度成本与风险跟踪", "1.3.2 变更与配置管理"]),
                    ("1.4", "收尾", ["1.4.1 管理收尾与经验总结"])]),
    ("2", "需求分析", [("2.1", "需求调研", ["2.1.1 需求调研与干系人访谈"]),
                    ("2.2", "需求分析", ["2.2.1 需求分析与功能模块清单"]),
                    ("2.3", "SRS 编写与评审", ["2.3.1 SRS 编写", "2.3.2 SRS 内部评审与修订"])]),
    ("3", "系统设计", [("3.1", "架构设计", ["3.1.1 系统架构与模块边界设计", "3.1.2 界面与权限流程设计"]),
                    ("3.2", "数据库设计", ["3.2.1 数据模型与数据字典设计", "3.2.2 存储与数据一致性设计"]),
                    ("3.3", "接口设计", ["3.3.1 业务接口与交互契约设计", "3.3.2 扩展接口与设计评审"]),
                    ("3.4", "AI 模型方案设计", ["3.4.1 OCR 与信息提取方案", "3.4.2 分类解释与降级方案"])]),
    ("4", "开发实现", [("4.1", "票据采集与 OCR 识别", ["4.1.1 票据上传与原件存储", "4.1.2 票据归档、查询与预览", "4.1.3 报销单与费用台账导入", "4.1.4 OCR 接入与票据预处理", "4.1.5 字段抽取、置信度与校验"]),
                    ("4.2", "票据分类与信息抽取", ["4.2.1 字段待核对与人工修正", "4.2.2 规则分类与分类依据", "4.2.3 大模型辅助分类", "4.2.4 类别维护与人工调整"]),
                    ("4.3", "对账规则引擎", ["4.3.1 三方匹配与人工匹配", "4.3.2 差异计算、分级与规则配置", "4.3.3 对账批次与结果快照"]),
                    ("4.4", "AI 异常检测与预警", ["4.4.1 异常规则检测", "4.4.2 异常证据链与原件定位", "4.4.3 异常分级与 AI 说明", "4.4.4 人工审核与业务审计"]),
                    ("4.5", "报表与可视化", ["4.5.1 费用统计与图表", "4.5.2 费用导出与月度说明"]),
                    ("4.6", "用户与权限管理", ["4.6.1 登录、角色与会话", "4.6.2 部门隔离与通用操作日志"])]),
    ("5", "测试", [("5.1", "单元测试", ["5.1.1 单元测试用例与自动化测试"]),
                 ("5.2", "集成测试", ["5.2.1 业务链路与接口集成测试", "5.2.2 异常恢复与一致性测试"]),
                 ("5.3", "系统测试", ["5.3.1 功能与缺陷回归测试", "5.3.2 质量属性与合规测试"]),
                 ("5.4", "用户验收测试", ["5.4.1 UAT 准备与数据构造", "5.4.2 UAT 执行与问题闭环"])]),
    ("6", "部署上线", [("6.1", "环境搭建", ["6.1.1 运行环境与依赖配置", "6.1.2 安全备份与监控配置"]),
                    ("6.2", "数据迁移", ["6.2.1 初始化脚本与虚构数据装载", "6.2.2 数据装载核验与恢复演练"]),
                    ("6.3", "上线发布", ["6.3.1 发布部署与回退准备", "6.3.2 上线验证与问题处理"])]),
    ("7", "培训与交付", [("7.1", "用户培训", ["7.1.1 培训材料与演示脚本", "7.1.2 培训实施与反馈"]),
                      ("7.2", "文档交付", ["7.2.1 技术资料与软件移交", "7.2.2 用户资料与版本清单移交"]),
                      ("7.3", "项目验收", ["7.3.1 交付核验与验收申请", "7.3.2 验收签署与移交确认"])]),
]
CR_DEV = {"3.1.2", "4.6.1", "4.4.4"}
CR_ADAPT = {"5.2.1", "5.3.1", "5.3.2", "5.4.1", "5.4.2", "7.1.1", "7.2.2"}
L1_COLORS = ["#4a6fa5", "#4a8f7b", "#7a6aa8", "#b5653a", "#a8556b", "#5b8a3a", "#4d7f9e"]


def t13_tree(out):
    n_pkg = sum(len(l3) for _, _, l2 in WBS_L1 for _, _, l3 in l2)
    assert n_pkg == 59
    cols = []
    for i, (code, name, l2) in enumerate(WBS_L1):
        if code == "4":
            cols.append((i, code, name, l2[:3], True))
            cols.append((i, code, name, l2[3:], False))
        else:
            cols.append((i, code, name, l2, True))
    CW = 37.5
    GAP = 2.2
    W = 8 + len(cols) * CW + (len(cols) - 1) * GAP + 8
    RH = 6.3
    top_l1 = 26
    y_l2 = 40
    rows = max(sum(1 + len(l3) for _, _, l3 in c[3]) for c in cols)
    H = y_l2 + rows * RH + 12
    c = Canvas(W, H)
    root_y = 9
    c.box(W / 2, root_y, 92, 9, "AI 财务票据整理与异常对账智能体（WBS 第 2 版）", fill=NAVY, edge=NAVY, size=8.2)
    c.ax.texts[-1].set_color("white")
    xs = [8 + k * (CW + GAP) + CW / 2 for k in range(len(cols))]
    l1_centers = {}
    for k, (i, code, name, l2, head) in enumerate(cols):
        l1_centers.setdefault(i, []).append(xs[k])
    bus_y = 18.5
    c.ax.plot([W / 2, W / 2], [root_y + 4.5, bus_y], color=LINE, lw=0.8, zorder=2)
    firsts = [sum(v) / len(v) for v in l1_centers.values()]
    c.ax.plot([min(firsts), max(firsts)], [bus_y, bus_y], color=LINE, lw=0.8, zorder=2)
    for i, (code, name, l2) in enumerate(WBS_L1):
        cx = sum(l1_centers[i]) / len(l1_centers[i])
        bw = CW if len(l1_centers[i]) == 1 else 2 * CW + GAP
        c.ax.plot([cx, cx], [bus_y, top_l1 - 4], color=LINE, lw=0.8, zorder=2)
        p = FancyBboxPatch((cx - bw / 2, top_l1 - 4), bw, 8, boxstyle="round,pad=0,rounding_size=1.4", facecolor=L1_COLORS[i], edgecolor=L1_COLORS[i], lw=0.6, zorder=3)
        c.ax.add_patch(p)
        _bold(c.ax.text(cx, top_l1, f"{code}  {name}", fontsize=7.6, color="white", ha="center", va="center", zorder=6), "white")
    for k, (i, code, name, l2, head) in enumerate(cols):
        x = xs[k]
        col_c = L1_COLORS[i]
        left = x - CW / 2
        y = y_l2
        sp1 = left + 1.0
        l2_left = left + 2.6
        sp2 = left + 4.6
        l3_left = left + 6.4
        last_l2 = y
        for code2, name2, l3 in l2:
            yy = y
            last_l2 = yy
            c.ax.plot([sp1, l2_left], [yy, yy], color=col_c, lw=0.7, zorder=2)
            p = FancyBboxPatch((l2_left, yy - 2.6), left + CW - l2_left, 5.2, boxstyle="round,pad=0,rounding_size=1.0", facecolor="#eef3f9", edgecolor=col_c, lw=0.7, zorder=3)
            c.ax.add_patch(p)
            _bold(c.ax.text(l2_left + 1.4, yy, f"{code2} {name2}", fontsize=6.4, color=NAVY, ha="left", va="center", zorder=6), NAVY)
            y += RH
            last3 = y
            for item in l3:
                wcode = item.split()[0]
                fill = "white"
                edge = EDGE
                ls = "-"
                lw = 0.5
                if wcode in CR_DEV:
                    fill = CR_FILL
                    edge = CR
                    lw = 0.9
                elif wcode in CR_ADAPT:
                    edge = CR
                    ls = (0, (2.2, 1.4))
                    lw = 0.8
                p = FancyBboxPatch((l3_left, y - 2.4), left + CW - l3_left, 4.8, boxstyle="round,pad=0,rounding_size=0.8", facecolor=fill, edgecolor=edge, lw=lw, ls=ls, zorder=3)
                c.ax.add_patch(p)
                c.ax.text(l3_left + 1.0, y, item, fontsize=5.6, color="#222222", ha="left", va="center", zorder=6)
                c.ax.plot([sp2, l3_left], [y, y], color=EDGE, lw=0.5, zorder=2)
                last3 = y
                y += RH
            c.ax.plot([sp2, sp2], [yy + 2.6, last3], color=EDGE, lw=0.5, zorder=2)
        c.ax.plot([sp1, sp1], [top_l1 + 4, last_l2], color=col_c, lw=0.7, zorder=2)
    ly = H - 6
    lx = 10
    c.ax.add_patch(FancyBboxPatch((lx, ly - 2.2), 9, 4.4, boxstyle="round,pad=0,rounding_size=0.8", facecolor=CR_FILL, edgecolor=CR, lw=0.9, zorder=3))
    c.text(lx + 11, ly, "CR-01 扩展的设计与开发工作包（3.1.2、4.4.4、4.6.1）", size=6.6, ha="left")
    lx2 = lx + 112
    c.ax.add_patch(FancyBboxPatch((lx2, ly - 2.2), 9, 4.4, boxstyle="round,pad=0,rounding_size=0.8", facecolor="white", edgecolor=CR, lw=0.8, ls=(0, (2.2, 1.4)), zorder=3))
    c.text(lx2 + 11, ly, "CR-01 适配或验证的工作包（测试、培训、资料共 7 个）", size=6.6, ha="left")
    c.text(W - 10, ly, "共 7 个一级分支、27 个二级节点、59 个工作包；编码与 V1.0 相同，未新增工作包", size=6.6, ha="right", color="#444444")
    c.save(out, dpi=250)


# ---------------------------------------------------------------- T22 S 曲线
def t22_scurve(out):
    j = json.loads((ROOT / "docs" / "阶段二" / "T22_WBS月度成本基准.json").read_text(encoding="utf-8"))
    new_m = [sum(col) / 100 for col in zip(*j["approved"]["values_cents"])]
    old_m = [sum(col) / 100 for col in zip(*j["original"]["values_cents"])]
    new_c = list(itertools.accumulate(new_m))
    old_c = list(itertools.accumulate(old_m))
    assert abs(new_c[-1] - 494510.06) < 0.01
    assert abs(old_c[-1] - 417375.00) < 0.01
    ends = ["2026-12-31", "2027-01-31", "2027-02-28", "2027-03-31", "2027-04-30", "2027-05-31", "2027-06-11"]
    xd = [mdates.datestr2num("2026-12-01")] + [mdates.datestr2num(s) for s in ends]
    fig, ax = plt.subplots(figsize=(9.6, 5.2), dpi=200)
    fig.subplots_adjust(left=0.09, right=0.80, top=0.95, bottom=0.12)
    _axes_style(ax)
    total = 543961.07
    old_budget = 459112.50
    ax.axhspan(494510.06, total, color="#e8f0d8", zorder=0)
    ax.axhline(total, color=GREEN, lw=1.6, zorder=2)
    ax.axhline(old_budget, color=GRAY, lw=1.0, ls=(0, (4, 3)), zorder=2)
    yo = [0.0] + old_c
    yn = [0.0] + new_c
    ax.plot(xd[:7], yo, color=BLUE, lw=2.2, marker="o", ms=4.5, zorder=4, label="原成本基准（T22 第一版，417,375.00）")
    ax.plot(xd, yn, color=RED, lw=2.4, marker="o", ms=4.5, zorder=5, label="新成本基准（MR-02 批准，494,510.06）")
    st = mdates.datestr2num("2027-02-19")
    ax.axvline(st, color="#555555", lw=1.0, ls=(0, (2, 2)), zorder=1)
    ax.scatter([st], [178501.56], s=36, color=GREEN, zorder=6, label="状态日实际成本 AC 178,501.56")
    ax.scatter([st], [155218.75], s=36, color="#f39c12", marker="D", zorder=6, label="状态日挣值 EV 155,218.75")
    ax.text(st + 1.5, 12000, "状态日\n2027-02-19", fontsize=8, color="#444444", va="bottom")
    for x, y in list(zip(xd[1:], new_c))[3:]:
        ax.text(x, y + 9000, f"{y / 10000:.2f}", fontsize=7.4, color=RED, ha="right" if x > xd[-2] - 1 else "center", va="bottom")
    for x, y in zip(xd[1:7], old_c):
        if y < 200000:
            continue
        ax.text(x + 2, y - 9000, f"{y / 10000:.2f}", fontsize=7.4, color=BLUE, ha="left", va="top")
    xr = xd[-1] + 6
    ax.set_xlim(mdates.datestr2num("2026-11-24"), mdates.datestr2num("2027-06-20"))
    ax.set_ylim(0, 580000)

    def rlab(y, s, col):
        ax.annotate(s, xy=(ax.get_xlim()[1], y), xytext=(ax.get_xlim()[1] + 4, y), fontsize=8.4, color=col, va="center", annotation_clip=False)

    rlab(total, "总预算 543,961.07", GREEN)
    rlab(494510.06, "新成本基准 494,510.06", RED)
    rlab(old_budget, "原总预算 459,112.50", GRAY)
    rlab(417375.00, "原成本基准 417,375.00", BLUE)
    ax.text(mdates.datestr2num("2026-12-08"), (494510.06 + total) / 2, "管理储备 49,451.01（发起人批准方可动用）", fontsize=8, color="#3d6b1f", va="center")
    ax.xaxis.set_major_locator(mdates.MonthLocator())
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y-%m"))
    ax.yaxis.set_major_formatter(ticker.FuncFormatter(lambda v, p: f"{v / 10000:.0f}"))
    ax.set_ylabel("累计金额（万元）", fontsize=9)
    ax.legend(loc="lower right", fontsize=8, frameon=True, framealpha=0.95, edgecolor="#dddddd")
    fig.savefig(out, dpi=200, facecolor="white")
    plt.close(fig)


# ---------------------------------------------------------------- T38
CAUSES = ["OCR 与字段", "匹配与规则", "权限与审计", "导入校验", "界面反馈"]
CAUSE_N = [20, 12, 8, 6, 4]
MONTHS = ["2026-12", "2027-01", "2027-02", "2027-03", "2027-04", "2027-05", "2027-06"]
MONTH_N = [4, 8, 15, 12, 6, 4, 1]


def t38_pareto(out):
    fig, ax = plt.subplots(figsize=(9.6, 3.9), dpi=200)
    fig.subplots_adjust(left=0.08, right=0.92, top=0.86, bottom=0.12)
    _axes_style(ax)
    cols = [RED, "#e67e22", "#5d8fc9", "#8fb3dc", "#b8cde6"]
    xs = range(len(CAUSES))
    ax.bar(xs, CAUSE_N, width=0.55, color=cols, edgecolor="white", zorder=3)
    for x, n in zip(xs, CAUSE_N):
        _bold(ax.text(x + 0.31, n + 0.4, str(n), ha="left", va="bottom", fontsize=10.5, color="#333333", zorder=4), "#333333")
    ax.set_xticks(list(xs))
    ax.set_xticklabels(CAUSES, fontsize=10)
    ax.set_ylim(0, 25)
    ax.set_ylabel("新增问题数（个）", fontsize=9)
    ax2 = ax.twinx()
    cum = np.cumsum(CAUSE_N) / 50 * 100
    ax2.plot(list(xs), cum, color=NAVY, lw=1.8, marker="o", ms=5, zorder=5)
    ax2.axhline(80, color=GRAY, lw=0.9, ls=(0, (4, 3)))
    for x, v in zip(xs, cum):
        ax2.text(x - 0.08, v + 3, f"{v:.0f}%", ha="right", fontsize=9, color=NAVY)
    ax2.set_ylim(0, 112)
    ax2.yaxis.set_major_formatter(ticker.FuncFormatter(lambda v, p: f"{v:.0f}%"))
    ax2.set_yticks([0, 20, 40, 60, 80, 100])
    ax2.tick_params(labelsize=FS_TICK)
    for s in ("top",):
        ax2.spines[s].set_visible(False)
    ax2.set_ylabel("累计占比", fontsize=9)
    ax.axvspan(-0.45, 2.45, color="#fdf0e6", zorder=0)
    ax.text(1.0, 23.6, "重点改进区：前三类合计 80%", fontsize=8.5, color="#a04000", ha="center")
    fig.savefig(out, dpi=200, facecolor="white")
    plt.close(fig)


def t38_hist(out):
    fig, ax = plt.subplots(figsize=(9.6, 3.7), dpi=200)
    fig.subplots_adjust(left=0.08, right=0.97, top=0.92, bottom=0.12)
    _axes_style(ax)
    cols = [BLUE] * 7
    cols[2] = RED
    ax.bar(range(7), MONTH_N, width=0.62, color=cols, edgecolor="white", zorder=3)
    for x, n in enumerate(MONTH_N):
        ax.text(x, n + 0.3, str(n), ha="center", va="bottom", fontsize=10, color=NAVY)
    ax.set_xticks(range(7))
    ax.set_xticklabels(MONTHS, fontsize=9.5)
    ax.set_ylim(0, 17.5)
    ax.set_ylabel("新增问题数（个）", fontsize=9)
    ax.axvline(1.65, color="#555555", lw=0.9, ls=(0, (2, 2)))
    ax.text(1.68, 16.6, "状态日 2027-02-19", fontsize=8, color="#444444")
    fig.savefig(out, dpi=200, facecolor="white")
    plt.close(fig)


def t38_control(out):
    cbar = sum(MONTH_N) / len(MONTH_N)
    ucl = cbar + 3 * cbar ** 0.5
    lcl = max(0.0, cbar - 3 * cbar ** 0.5)
    fig, ax = plt.subplots(figsize=(9.6, 3.9), dpi=200)
    fig.subplots_adjust(left=0.08, right=0.84, top=0.92, bottom=0.12)
    _axes_style(ax)
    ax.grid(False)
    xs = range(7)
    ax.axhspan(lcl, ucl, color="#eef5fb", zorder=0)
    ax.axhline(ucl, color=RED, lw=1.4, ls=(0, (5, 3)))
    ax.axhline(cbar, color=GREEN, lw=1.4)
    ax.axhline(lcl, color=RED, lw=1.4, ls=(0, (5, 3)))
    ax.plot(list(xs), MONTH_N, color=NAVY, lw=1.6, marker="o", ms=6, zorder=4)
    for x, n in zip(xs, MONTH_N):
        ax.text(x, n + 0.7, str(n), ha="center", fontsize=9, color=NAVY)
    ax.scatter([2], [15], s=110, facecolor="none", edgecolor="#e67e22", lw=1.6, zorder=5)
    ax.annotate("接近控制上限：查找原因\n（春节前后 OCR 返工、人员交接）", xy=(2.08, 15.1), xytext=(2.6, 17.2), fontsize=8, color="#a04000", arrowprops=dict(arrowstyle="-", color="#e67e22", lw=0.8))
    xm = 6.45
    ax.text(xm, ucl, f"UCL = {ucl:.2f}", fontsize=8.6, color=RED, va="center")
    ax.text(xm, cbar, f"中心线 CL = {cbar:.2f}", fontsize=8.6, color=GREEN, va="center")
    ax.text(xm, lcl + 0.4, f"LCL = 0", fontsize=8.6, color=RED, va="bottom")
    ax.set_xlim(-0.4, 6.4)
    ax.set_ylim(-0.5, 19.5)
    ax.set_xticks(list(xs))
    ax.set_xticklabels(MONTHS, fontsize=9.5)
    ax.set_ylabel("当月新增问题数 c（个）", fontsize=9)
    ax.yaxis.set_major_locator(ticker.MultipleLocator(5))
    fig.savefig(out, dpi=200, facecolor="white")
    plt.close(fig)
    return cbar, ucl


def t38_fishbone(out):
    W = 238
    H = 118
    c = Canvas(W, H)
    y0 = 58
    head_x = 196
    c.ax.plot([8, head_x], [y0, y0], color=NAVY, lw=2.2, zorder=2)
    c.ax.add_patch(Polygon([(head_x, y0 - 3.4), (head_x + 6, y0), (head_x, y0 + 3.4)], closed=True, color=NAVY, zorder=3))
    c.box(head_x + 21, y0, 32, 22, "R01 OCR 识别\n质量不达标", fill=HIGH, edge=RED, size=10, lw=1.0)
    c.text(head_x + 21, y0 + 16.5, "Q-1 字段准确率 < 95%\n或 Q-2 < 98%", size=7.6, color=RED)
    bones = [
        ("票据与样本", True, ["模糊、倾斜、反光票据", "版式多、印章遮挡", "样本缺少低质量票据"]),
        ("方法", True, ["预处理（纠偏、去噪）不足", "字段校验规则不全", "置信度阈值设置不当"]),
        ("模型与工具", True, ["OCR 服务版本或参数变化", "未按票据类型调用接口", "API 超时后未重试"]),
        ("人员", False, ["标注口径不一致", "人工核对经验不足", "关键岗位交接（R06）"]),
        ("环境", False, ["扫描分辨率不足", "拍照光线与角度差", "测试与生产配置不一致"]),
        ("测量", False, ["修正前 / 后口径混用", "样本版本未冻结", "以抽样代替全量统计"]),
    ]
    xs = [74, 134, 194 - 4]
    cols = ["#4a6fa5", "#7a6aa8", "#b5653a", "#4a8f7b", "#5b8a3a", "#a8556b"]
    for k, (name, upper, items) in enumerate(bones):
        xi = xs[k % 3]
        sign = -1 if upper else 1
        y_end = y0 + sign * 42
        x_end = xi - 24
        col = cols[k]
        c.ax.plot([x_end, xi], [y_end, y0], color=col, lw=1.4, zorder=2)
        c.box(x_end - 2, y_end + sign * 5.5, 32, 8.4, name, fill=col, edge=col, size=10)
        c.ax.texts[-1].set_color("white")
        _bold(c.ax.texts[-1], "white")
        for m, it in enumerate(items):
            t = (m + 1) / (len(items) + 1)
            yy = y_end + (y0 - y_end) * t
            xx = x_end + (xi - x_end) * t
            c.ax.plot([xx - 44, xx], [yy, yy], color=col, lw=0.6, zorder=2)
            c.text(xx - 44, yy - 2.2, it, size=8.2, ha="left", va="center", color="#222222")
    c.text(8, H - 3, "依据：T24 表 11-1 R01、T38 附件一 Q-1 / Q-2；5.3.2 前用 200 张样本复测验证改进效果。", size=7.6, ha="left", color="#555555")
    c.save(out, dpi=260)


def t38_flow(out):
    W = 186
    H = 92
    c = Canvas(W, H)
    bw = 34
    bh = 14
    sz = 9.2
    xs = [27, 71, 115, 159]
    y1 = 16
    y2 = 50
    c.box(xs[0], y1, bw, bh, "发现", "测试 / 任何人", fill=PERSON, size=sz)
    c.box(xs[1], y1, bw, bh, "登记", "测试工程师", fill=PERSON, size=sz)
    c.box(xs[2], y1, bw, bh, "分派", "项目经理 / 技术负责人", fill=PERSON, size=sz)
    c.box(xs[3], y1, bw, bh, "定位", "开发岗位", fill=SYSTEM, size=sz)
    c.box(xs[3], y2, bw, bh, "修复自测", "开发岗位", fill=SYSTEM, size=sz)
    c.box(xs[2], y2, bw, bh, "提交构建", "开发岗位", fill=SYSTEM, size=sz)
    c.box(xs[1], y2, bw, bh, "独立回归", "测试工程师 / QA2", fill=AI, size=sz)
    for a_, b_ in zip(xs[:-1], xs[1:]):
        c.path([(a_ + bw / 2, y1), (b_ - bw / 2, y1)])
    c.path([(xs[3] + 6, y1 + bh / 2), (xs[3] + 6, y2 - bh / 2)])
    c.path([(xs[3] - bw / 2, y2), (xs[2] + bw / 2, y2)])
    c.path([(xs[2] - bw / 2, y2), (xs[1] + bw / 2, y2)])
    c.diamond(xs[0], y2, "回归通过？", w=30, h=12)
    c.ax.texts[-1].set_fontsize(sz)
    c.path([(xs[1] - bw / 2, y2), (xs[0] + 15, y2)])
    c.box(xs[0], y2 + 24, 30, 10, "关闭", fill="#d5ecd9", edge=GREEN, size=sz)
    c.path([(xs[0], y2 + 6), (xs[0], y2 + 19)], label="是", lpos=(xs[0] + 4, y2 + 12))
    c.ax.texts[-1].set_fontsize(8.4)
    c.path([(xs[0], y2 - 6), (xs[0], y1 + 17), (xs[3] - 8, y1 + 17), (xs[3] - 8, y1 + bh / 2)], color=RED, label="否：重新打开，回到定位", lpos=(xs[1] + 22, y1 + 14.6))
    c.ax.texts[-1].set_fontsize(8.4)
    c.ax.texts[-1].set_color(RED)
    c.text(52, y2 + 19, "关闭时记录修复版本、测试证据和确认人；\n修复提交者不得关闭自己的缺陷。", size=8.2, ha="left", color="#333333")
    c.text(52, y2 + 33, "范围、参数或验收标准变化导致的问题 → 转变更控制（CR），不按缺陷处理", size=8.2, ha="left", color="#a04000")
    c.save(out, dpi=260)


# ---------------------------------------------------------------- T40 威尔逊
def t40_wilson(out):
    fig, ax = plt.subplots(figsize=(7.6, 6.4), dpi=200)
    fig.subplots_adjust(left=0.10, right=0.96, top=0.93, bottom=0.10)
    ax.set_xlim(-10, 10)
    ax.set_ylim(-10, 10)
    quad = [
        (-10, 0, "#e3edf7", "分析型", "低果断 · 低回应", "重视数据和依据"),
        (0, 0, "#f9e0dc", "驾驭型", "高果断 · 低回应", "重视结果和效率"),
        (-10, -10, "#e2f1e4", "亲切型", "低果断 · 高回应", "重视关系和协作"),
        (0, -10, "#fbf0d4", "表现型", "高果断 · 高回应", "重视认可和感染力"),
    ]
    for x0, y0, col, name, sub, desc in quad:
        ax.add_patch(Rectangle((x0, y0), 10, 10, facecolor=col, edgecolor="white", lw=2))
        tx = x0 + 0.6
        ty = y0 + 9.3
        _bold(ax.text(tx, ty, name, fontsize=13, color=NAVY, va="top"), NAVY)
        ax.text(tx, ty - 1.5, sub + "\n" + desc, fontsize=8.4, color="#444444", va="top", linespacing=1.5)
    ax.axhline(0, color=NAVY, lw=1.2)
    ax.axvline(0, color=NAVY, lw=1.2)
    people = [
        (-5.2, 2.6, "B 刘毅辉", "INTJ", BLUE),
        (3.2, 6.2, "C 吴梓民", "INTJ-T", RED),
        (6.8, 4.4, "D 邓皓天", "ENTJ-A", RED),
        (-4.6, -6.0, "项目经理 张雨杰", "INFP-T", GREEN),
    ]
    for x, y, name, mbti, col in people:
        ax.scatter([x], [y], s=220, color=col, edgecolor="white", lw=1.5, zorder=5)
        _bold(ax.text(x, y - 0.95, name, fontsize=9.5, ha="center", va="top", color="#222222", zorder=6), "#222222")
        ax.text(x, y - 2.0, f"MBTI {mbti}", fontsize=8, ha="center", va="top", color="#444444", zorder=6)
    ax.text(5.0, -5.6, "（本组无成员）", fontsize=9.5, ha="center", color="#8a6d1d")
    ax.set_xticks([])
    ax.set_yticks([])
    for s in ax.spines.values():
        s.set_visible(False)
    ax.annotate("", xy=(10, -10.6), xytext=(-10, -10.6), annotation_clip=False, arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.2))
    ax.text(0, -11.4, "果断性：问（低）→ 说（高）", fontsize=9.5, ha="center", va="top", color=NAVY)
    ax.annotate("", xy=(-10.6, -10), xytext=(-10.6, 10), annotation_clip=False, arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.2))
    ax.text(-11.3, 0, "回应性：控制情绪（低）→ 表露情绪（高）", fontsize=9.5, rotation=270, ha="right", va="center", color=NAVY)
    ax.text(10, 10.4, "点位只表示所在象限（本人自评，无分值）", fontsize=7.8, ha="right", color="#666666")
    fig.savefig(out, dpi=200, facecolor="white")
    plt.close(fig)


# ---------------------------------------------------------------- T24
def t24_org(out):
    W = 226
    H = 150
    c = Canvas(W, H)
    NEW_FILL = "#fdeee4"
    sz = 9.6
    bh = 15
    c.box(70, 10, 60, bh, "项目发起人", "甲方财务部负责人", fill=PERSON, size=sz)
    c.box(156, 10, 60, bh, "承建方项目管理部经理", "项目经理的职能上级", fill=SYSTEM, size=sz)
    c.ax.plot([70, 70, 156, 156], [17.5, 24, 24, 17.5], color=LINE, lw=0.8)
    c.ax.plot([113, 113], [24, 31], color=LINE, lw=0.8)
    c.box(113, 38.5, 46, bh, "项目经理", "张雨杰（全职）", fill=NAVY, edge=NAVY, size=sz)
    for t in c.ax.texts[-2:]:
        t.set_color("white")
    c.box(194, 38.5, 54, bh, "甲方财务业务代表", "需求与验收对接", fill="white", size=sz, dashed=True)
    c.path([(136, 38.5), (167, 38.5)], dashed=True, head=False)
    bus = 53
    c.ax.plot([113, 113], [46, bus], color=LINE, lw=0.8)
    c.ax.plot([31, 199], [bus, bus], color=LINE, lw=0.8)
    for x in (31, 113, 199):
        c.ax.plot([x, x], [bus, 58], color=LINE, lw=0.8)
    c.box(31, 65.5, 50, bh, "需求分析师", "吴梓民", fill=PERSON, size=sz)
    c.box(113, 65.5, 66, bh, "开发组", "组长：技术负责人 邓皓天", fill=SYSTEM, size=sz)
    c.box(199, 65.5, 50, bh, "测试工程师", "吴梓民（不隶属开发组）", fill=PERSON, size=sz)
    bus2 = 81
    c.ax.plot([113, 113], [73, bus2], color=LINE, lw=0.8)
    devs = [(28, "后端开发工程师", "邓皓天（技术负责人）"), (78, "后端开发（二）", "刘毅辉"), (128, "前端开发工程师", "刘毅辉"), (178, "AI 算法工程师", "邓皓天")]
    c.ax.plot([28, 178], [bus2, bus2], color=LINE, lw=0.8)
    for x, t, b in devs:
        c.ax.plot([x, x], [bus2, 86], color=LINE, lw=0.8)
        c.box(x, 93.5, 46, bh, t, b, fill=AI, size=sz)
    sup = [(28, "后端补充（一）"), (78, "后端补充（二）"), (128, "前端补充工程师")]
    for x, t in sup:
        c.ax.plot([x, x], [101, 108], color=CR, lw=0.8, ls=(0, (3, 2)))
        c.box(x, 115.5, 46, bh, t, "研发部派出", fill=NEW_FILL, edge=CR, size=sz, dashed=True)
    c.ax.plot([210, 210], [73, 108], color=CR, lw=0.8, ls=(0, (3, 2)))
    c.box(204, 115.5, 40, bh, "借调测试 QA2", "测试与质量部", fill=NEW_FILL, edge=CR, size=sz, dashed=True)
    ly = H - 16
    c.ax.plot([8, 20], [ly, ly], color=LINE, lw=0.8)
    c.text(22, ly, "汇报关系", size=8.6, ha="left")
    c.ax.plot([52, 64], [ly, ly], color=LINE, lw=0.8, ls=(0, (3, 2)))
    c.text(66, ly, "业务对接（非汇报）", size=8.6, ha="left")
    c.ax.add_patch(FancyBboxPatch((112, ly - 2.4), 10, 4.8, boxstyle="round,pad=0,rounding_size=0.8", facecolor=NEW_FILL, edgecolor=CR, lw=0.8, ls=(0, (3, 2))))
    c.text(124, ly, "第 2 版新增临时人员，补充工程师向技术负责人汇报", size=8.6, ha="left")
    c.text(8, ly + 8, "平衡矩阵型：项目经理全职负责；开发、算法、测试人员由职能部门按阶段派出，项目结束后回部门。", size=8.2, ha="left", color="#555555")
    c.save(out, dpi=260)


def t24_change(out):
    W = 250
    H = 96
    c = Canvas(W, H)
    y = 24
    steps = [("① 提出", "任何干系人\n填写变更请求"), ("② 登记", "项目经理编号\nCR-xx / MR-xx"), ("③ 影响评估", "范围、进度、成本\n质量、风险"), ("④ 审批", "按表 12-1 分级"), ("⑤ 实施", "更新基线文件\n并升版本号"), ("⑥ 验证关闭", "核对交付与基线\n通知干系人")]
    fills = [PERSON, PERSON, SYSTEM, DECIDE, SYSTEM, "#d5ecd9"]
    bw = 32
    gap = 8.6
    x = 10 + bw / 2
    cx = []
    for (t, b), f in zip(steps, fills):
        c.box(x, y, bw, 17, t, b, fill=f, size=10)
        cx.append(x)
        x += bw + gap
    for a, b in zip(cx[:-1], cx[1:]):
        c.path([(a + bw / 2, y), (b - bw / 2, y)])
    ax_ = cx[3]
    c.path([(ax_, y + 8.5), (ax_, y + 16)], color=RED)
    c.box(ax_, y + 21.5, 44, 10, "不批准：驳回并通知提出人", fill="#fbe3e0", edge=RED, size=9)
    c.path([(cx[2], y - 8.5), (cx[2], y - 15), (cx[0], y - 15), (cx[0], y - 8.5)], color=GRAY, dashed=True, label="资料不全：退回补充", lpos=((cx[0] + cx[2]) / 2, y - 17.6))
    c.ax.texts[-1].set_fontsize(8.6)
    ty = 63
    rows = [("一级", "影响 ≤ 1 人天", "项目经理", "1 个工作日"), ("二级", "1–3 人天，或调整单个工作包范围", "变更控制小组", "2 个工作日"), ("三级", "> 3 人天，或涉及必须功能、基准、里程碑", "项目经理与甲方书面批准", "5 个工作日")]
    colx = [14, 32, 146, 210]
    c.text(colx[0], ty - 8, "④ 审批分级", size=9.6, bold=True, color=NAVY, ha="left")
    for k, r in enumerate(rows):
        yy = ty + k * 9.4
        c.ax.add_patch(Rectangle((10, yy - 4.3), W - 20, 8.6, facecolor=["#eef5fb", "#fdf6e3", "#fbe8e4"][k], edgecolor="none", zorder=1))
        for xx, s in zip(colx, r):
            c.text(xx, yy, s, size=8.8, ha="left")
    c.text(W - 10, ty - 8, "例：CR-01 两级审核为三级变更，2026-11-22 批准", size=8.6, ha="right", color="#a04000")
    c.save(out, dpi=230)


def t24_matrix(out):
    pts = [("R01", 9000, 20), ("R04", 9000, 20), ("R02", 9000, 25), ("R03", 12000, 25), ("R05", 7500, 10), ("R06", 7500, 20), ("R07", 9000, 35), ("R08", 6000, 15), ("R09", 3000, 20), ("R12", 4500, 20), ("R13", 9000, 30), ("R14", 6000, 25), ("R15", 3000, 20)]
    fig, ax = plt.subplots(figsize=(7.6, 5.0), dpi=200)
    fig.subplots_adjust(left=0.10, right=0.97, top=0.97, bottom=0.11)
    xs = np.linspace(2, 14, 300)
    ax.fill_between(xs, 0, np.minimum(100 / xs, 45), color=LOW, zorder=0)
    ax.fill_between(xs, np.minimum(100 / xs, 45), np.minimum(250 / xs, 45), color=MID, zorder=0)
    ax.fill_between(xs, np.minimum(250 / xs, 45), 45, color=HIGH, zorder=0)
    ax.plot(xs, 250 / xs, color=RED, lw=1.2)
    ax.plot(xs, 100 / xs, color="#c9a227", lw=1.2, ls=(0, (4, 3)))
    groups = {}
    for n, c_, p in pts:
        groups.setdefault((c_, p), []).append(n)
    for (c_, p), names in groups.items():
        emv = c_ * p / 100
        col = RED if emv >= 2500 else ("#b7950b" if emv >= 1000 else GREEN)
        if "R06" in names:
            ax.scatter([c_ / 1000], [p], s=70, marker="s", color=RED, edgecolor="white", zorder=5)
        else:
            ax.scatter([c_ / 1000], [p], s=55, color=col, edgecolor="white", zorder=5)
        ax.text(c_ / 1000 + 0.18, p + 0.8, "、".join(names), fontsize=8.6, color="#222222", zorder=6)
    ax.text(13.7, 42, "高：EMV ≥ 2,500", fontsize=9, color=RED, ha="right")
    ax.text(13.7, 13.5, "中：1,000 ≤ EMV < 2,500", fontsize=9, color="#8a6d1d", ha="right")
    ax.text(13.7, 3, "低：EMV < 1,000", fontsize=9, color=GREEN, ha="right")
    ax.scatter([], [], s=55, marker="s", color=RED, label="工期影响 ≥ 5 个工作日（按规则直接定为高）")
    ax.scatter([], [], s=45, color="#888888", label="工期影响 < 5 个工作日（颜色按 EMV 分级）")
    ax.legend(loc="upper left", fontsize=8, frameon=True, framealpha=0.9)
    ax.set_xlim(2, 14)
    ax.set_ylim(0, 45)
    ax.yaxis.set_major_formatter(ticker.FuncFormatter(lambda v, p: f"{v:.0f}%"))
    ax.set_xlabel("成本影响（千元）", fontsize=9)
    ax.set_ylabel("发生概率", fontsize=9)
    ax.tick_params(labelsize=FS_TICK)
    fig.savefig(out, dpi=200, facecolor="white")
    plt.close(fig)


# ---------------------------------------------------------------- T45
def t45_rbs(out):
    W = 250
    H = 96
    c = Canvas(W, H)
    c.box(W / 2, 10, 60, 11, "项目风险 RBS", fill=NAVY, edge=NAVY, size=11.5)
    c.ax.texts[-1].set_color("white")
    _bold(c.ax.texts[-1], "white")
    cats = [("业务与合规", ["R05 规则再变化", "R08 安全评审", "R09 用户参与", "R11 数据安全"]),
            ("技术与质量", ["R01 OCR 质量", "R02 模型输出", "R03 异常误报", "R07 接口返工", "R14 两级审核"]),
            ("组织与资源", ["R06 人员交接", "R12 QA2 到岗", "R13 补人磨合"]),
            ("项目管理", ["R10 关键链延误", "R15 回归容量"]),
            ("外部采购", ["R04 API 故障/超额", "R16 云资源延续", "R17 退出与移交"])]
    cols = ["#4a8f7b", "#b5653a", "#4a6fa5", "#7a6aa8", "#a8556b"]
    bw = 44
    gap = 4
    x0 = (W - (5 * bw + 4 * gap)) / 2 + bw / 2
    xs = [x0 + k * (bw + gap) for k in range(5)]
    c.ax.plot([W / 2, W / 2], [15, 21], color=LINE, lw=0.8)
    c.ax.plot([xs[0], xs[-1]], [21, 21], color=LINE, lw=0.8)
    for x, (name, items), col in zip(xs, cats, cols):
        c.ax.plot([x, x], [21, 26], color=LINE, lw=0.8)
        c.box(x, 30.5, bw, 10, name, fill=col, edge=col, size=10.5)
        c.ax.texts[-1].set_color("white")
        _bold(c.ax.texts[-1], "white")
        top = 38
        hh = 8.4 * len(items) + 4
        c.ax.add_patch(FancyBboxPatch((x - bw / 2, top), bw, hh, boxstyle="round,pad=0,rounding_size=1.2", facecolor="#f7f9fb", edgecolor=col, lw=0.7, zorder=2))
        c.ax.plot([x, x], [35, top], color=col, lw=0.8)
        for k, it in enumerate(items):
            c.text(x - bw / 2 + 3, top + 6 + k * 8.4, it, size=9.6, ha="left")
    c.text(10, H - 6, "按主要来源归类；跨类影响通过风险编号关联，不重复累计同一损失。R16、R17 为阶段三新增。", size=8.6, ha="left", color="#555555")
    c.save(out, dpi=230)


def t45_matrix(out):
    probs = [35, 30, 25, 20, 15, 10, 5]
    costs = [3000, 4500, 6000, 7500, 9000, 12000]
    risks = {(35, 9000): "R07", (30, 9000): "R13", (25, 6000): "R14", (25, 9000): "R02", (25, 12000): "R03", (20, 3000): "R09、R15", (20, 4500): "R12", (20, 7500): "R06*", (20, 9000): "R01、R04", (15, 4500): "R17", (15, 6000): "R08", (10, 7500): "R05"}
    fig, ax = plt.subplots(figsize=(9.6, 5.6), dpi=200)
    fig.subplots_adjust(left=0.08, right=0.72, top=0.90, bottom=0.10)
    for i, p in enumerate(probs):
        for j, cst in enumerate(costs):
            emv = p * cst / 100
            col = HIGH if emv >= 2500 else (MID if emv >= 1000 else LOW)
            lvl = "高" if emv >= 2500 else ("中" if emv >= 1000 else "低")
            ax.add_patch(Rectangle((j, len(probs) - 1 - i), 1, 1, facecolor=col, edgecolor="white", lw=2))
            ax.text(j + 0.08, len(probs) - 1 - i + 0.86, f"{emv:,.0f}（{lvl}）", fontsize=7.6, va="top", color="#555555")
            r = risks.get((p, cst))
            if r:
                _bold(ax.text(j + 0.5, len(probs) - 1 - i + 0.36, r, fontsize=10, ha="center", va="center", color=NAVY), NAVY)
    ax.set_xlim(0, len(costs))
    ax.set_ylim(0, len(probs))
    ax.set_xticks([k + 0.5 for k in range(len(costs))])
    ax.set_xticklabels([f"{v:,}" for v in costs], fontsize=9)
    ax.set_yticks([len(probs) - 1 - i + 0.5 for i in range(len(probs))])
    ax.set_yticklabels([f"{p}%" for p in probs], fontsize=9)
    ax.xaxis.tick_top()
    ax.xaxis.set_label_position("top")
    ax.set_xlabel("成本影响（元）", fontsize=9.5)
    ax.set_ylabel("发生概率", fontsize=9.5)
    ax.tick_params(length=0)
    for s in ax.spines.values():
        s.set_visible(False)
    note = ("单元格：期望损失 EMV（元）与等级\n"
            "高：EMV ≥ 2,500 或工期影响 ≥ 5 日\n"
            "中：1,000 ≤ EMV < 2,500\n"
            "低：EMV < 1,000\n\n"
            "* R06 在成本中区，因工期影响\n  5 日按高风险管理\n\n"
            "不在格内的 3 项：\n"
            "R10 关键链延误：汇总进度风险，\n  无单独成本影响，按高管理\n"
            "R11 数据安全：未货币化，\n  走安全红线（规避）\n"
            "R16 云资源延续：20% × 2,600\n  = 520 元，低；2,600 元不在\n  列档内")
    fig.text(0.745, 0.90, note, fontsize=8.4, va="top", color="#333333", linespacing=1.45)
    fig.savefig(out, dpi=200, facecolor="white")
    plt.close(fig)


# ---------------------------------------------------------------- T39
def _t39_data():
    path = ROOT / "tools" / "phase2_pm" / "build_t39.py"
    code = path.read_text(encoding="utf-8")
    head = code[:code.index("# ---------- 五、图")]
    ns = {"__file__": str(path), "__name__": "t39data"}
    exec(compile(head, str(path), "exec"), ns)
    return ns


ROLE_COL = {"PM": "#1f3a5f", "BA": "#7a6aa8", "B1": "#2e6db4", "B2": "#5d8fc9", "FE": "#e67e22", "AI": "#c0392b", "QA": "#1e8c3a", "QA2": "#7fc28f", "B1_POOL": "#9fbfe3", "B2_POOL": "#c9dbef", "FE_POOL": "#f6c08e"}


def t39_hist(out, ns):
    months = ns["months"]
    mpm = ns["mpm"]
    fig, ax = plt.subplots(figsize=(9.6, 5.4), dpi=200)
    _axes_style(ax)
    bottom = [0.0] * len(months)
    for r in ns["ROLE_ORDER"]:
        vals = [mpm[r][m] for m in months]
        hatch = "///" if r.endswith("_POOL") or r == "QA2" else None
        ax.bar(ns["month_label"], vals, bottom=bottom, color=ROLE_COL[r], edgecolor="white", lw=0.6, hatch=hatch, label=ns["ROLE_NAME"][r], width=0.62, zorder=3)
        bottom = [b + v for b, v in zip(bottom, vals)]
    for x, tot in zip(ns["month_label"], bottom):
        ax.text(x, tot + 0.06, f"{tot:.2f}", ha="center", va="bottom", fontsize=9, color=NAVY)
    ax.set_ylabel("月平均等效全职人数（人月 / 月）", fontsize=9)
    ax.set_xlabel("月份（2027-06 只排至 6 月 11 日）；斜线为第 2 版新增临时人员", fontsize=9)
    ax.set_ylim(0, max(bottom) * 1.18)
    ax.legend(loc="upper left", fontsize=8, ncol=2, frameon=False)
    ax.axvline(2.09, color="#555555", linestyle=(0, (2, 2)), linewidth=0.9)
    ax.text(2.13, max(bottom) * 1.1, "状态日 2027-02-19", fontsize=8, color="#444444")
    fig.tight_layout()
    fig.savefig(out, dpi=200, facecolor="white")
    plt.close(fig)


def t39_compare(out, ns):
    months = ns["months"]
    orig_pd = [43.68, 50.64, 41.56, 55.54, 29.08, 24.50, 0.0]
    new_pd = [ns["month_total_pd"][m] for m in months]
    grand = ns["grand"]
    fig, ax = plt.subplots(figsize=(9.6, 4.2), dpi=200)
    _axes_style(ax)
    xs = list(range(len(months)))
    ax.bar([x - 0.18 for x in xs], orig_pd, width=0.36, color="#9fbfe3", edgecolor="white", label="原基准（T24 v1.0 表 4-2，245 人天）", zorder=3)
    ax.bar([x + 0.18 for x in xs], new_pd, width=0.36, color=RED, edgecolor="white", label=f"更新基准（本计划，{grand:.2f} 人天）", zorder=3)
    for x, a_, b_ in zip(xs, orig_pd, new_pd):
        ax.text(x - 0.18, a_ + 1, f"{a_:.1f}", ha="center", fontsize=8, color=BLUE)
        ax.text(x + 0.18, b_ + 1, f"{b_:.1f}", ha="center", fontsize=8, color=RED)
    ax.set_xticks(xs)
    ax.set_xticklabels(ns["month_label"])
    ax.set_ylabel("期望人天", fontsize=9)
    ax.set_ylim(0, max(new_pd) * 1.2)
    ax.legend(loc="upper right", fontsize=8, frameon=False)
    fig.tight_layout()
    fig.savefig(out, dpi=200, facecolor="white")
    plt.close(fig)


def all_figures(outdir):
    o = Path(outdir)
    o.mkdir(parents=True, exist_ok=True)
    res = {}
    t13_tree(o / "T13_WBS树状图.png")
    t22_scurve(o / "T22_累计成本基准S曲线.png")
    t38_fishbone(o / "T38_因果图.png")
    t38_control(o / "T38_控制图.png")
    t38_flow(o / "T38_问题处理流程图.png")
    t38_pareto(o / "T38_帕累托图.png")
    t38_hist(o / "T38_月度直方图.png")
    t40_wilson(o / "T40_威尔逊四象限图.png")
    t24_org(o / "T24_项目组织结构图.png")
    t24_change(o / "T24_变更控制流程图.png")
    t24_matrix(o / "T24_概率影响矩阵.png")
    t45_rbs(o / "T45_RBS.png")
    t45_matrix(o / "T45_概率成本影响矩阵.png")
    ns = _t39_data()
    t39_hist(o / "T39_资源直方图.png", ns)
    t39_compare(o / "T39_人天对比.png", ns)
    return o


if __name__ == "__main__":
    all_figures(sys.argv[1])
    print("ok")
