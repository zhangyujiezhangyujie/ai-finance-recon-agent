import sys
import datetime as dt
import textwrap
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import logging
logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)

out = sys.argv[1]
plt.rcParams["font.family"] = "WenQuanYi Zen Hei"
plt.rcParams["axes.unicode_minus"] = False


def D(s):
    return dt.date.fromisoformat(s)


def N(d):
    return mdates.date2num(d)


def pchip(xs, ys, xq):
    xs = np.asarray(xs, float)
    ys = np.asarray(ys, float)
    h = np.diff(xs)
    dl = np.diff(ys) / h
    m = np.zeros_like(ys)
    for i in range(1, len(xs) - 1):
        if dl[i - 1] * dl[i] > 0:
            w1 = 2 * h[i] + h[i - 1]
            w2 = h[i] + 2 * h[i - 1]
            m[i] = (w1 + w2) / (w1 / dl[i - 1] + w2 / dl[i])
    m[0] = max(0.0, (3 * dl[0] - m[1]) / 2)
    m[-1] = max(0.0, (3 * dl[-1] - m[-2]) / 2)
    out_v = []
    for x in xq:
        i = int(np.clip(np.searchsorted(xs, x) - 1, 0, len(xs) - 2))
        t = (x - xs[i]) / h[i]
        out_v.append((2 * t**3 - 3 * t**2 + 1) * ys[i]
                     + (t**3 - 2 * t**2 + t) * h[i] * m[i]
                     + (-2 * t**3 + 3 * t**2) * ys[i + 1]
                     + (t**3 - t**2) * h[i] * m[i + 1])
    return np.array(out_v)


BAC = 417375.00
MR0 = 41737.50
PV_S = 194023.44
EV_S = 155218.75
AC_S = 178501.56
EAC = 479981.25
NEW_BAC = 494510.06
START = D("2026-12-01")
STATUS = D("2027-02-19")
END_PLAN = D("2027-05-31")
END_NEW = D("2027-06-11")
END_EST = D("2027-07-13")

# original PV key points (T29/T22 monthly cumulative + status date)
pv_pts = [
    (START, 0.0),
    (D("2026-12-31"), 74045.32),
    (D("2027-01-29"), 157169.56),
    (STATUS, PV_S),
    (D("2027-03-31"), 321848.40),
    (D("2027-04-30"), 374166.48),
    (END_PLAN, BAC),
]
x_pv = np.arange(N(START), N(END_PLAN) + 0.01, 0.5)
y_pv = pchip([N(p[0]) for p in pv_pts], [p[1] for p in pv_pts], x_pv)

# new approved baseline PV (T22 V2.2), from status date
nb_pts = [
    (STATUS, PV_S),
    (D("2027-03-31"), 374528.73),
    (D("2027-04-30"), 439945.17),
    (D("2027-05-31"), 482917.67),
    (END_NEW, NEW_BAC),
]
x_nb = np.arange(N(STATUS), N(END_NEW) + 0.01, 0.5)
y_nb = pchip([N(p[0]) for p in nb_pts], [p[1] for p in nb_pts], x_nb)

# EV / AC actual to status date: EV = 0.8 PV, AC = 1.15 EV
x_act = x_pv[x_pv <= N(STATUS) + 1e-9]
y_pv_act = y_pv[: len(x_act)]
y_ev = y_pv_act * 0.8
y_ac = y_ev * 1.15

# forecasts: remaining shape of original PV stretched from (status..05-31) to (status..07-13)
x_f = np.arange(N(STATUS), N(END_EST) + 0.01, 0.5)
frac = (x_f - N(STATUS)) / (N(END_EST) - N(STATUS))
x_map = N(STATUS) + frac * (N(END_PLAN) - N(STATUS))
g = (np.interp(x_map, x_pv, y_pv) - PV_S) / (BAC - PV_S)
y_ev_f = EV_S + (BAC - EV_S) * g
y_ac_f = AC_S + (EAC - AC_S) * g

C_PV = "#C0392B"
C_EV = "#2E6DB4"
C_AC = "#1E8C3A"
C_NB = "#8E44AD"
C_K = "#444444"

fig, ax = plt.subplots(figsize=(15, 8.6), dpi=160)
fig.subplots_adjust(left=0.08, right=0.83, top=0.91, bottom=0.24)
x0 = N(D("2026-11-25"))
x1 = N(D("2027-07-25"))

# management reserve layer
ax.fill_between([x0, x1], BAC, BAC + MR0, color="#E6EDCC", lw=0, zorder=0)
ax.hlines([BAC, BAC + MR0], x0, x1, color=C_K, lw=1.4, zorder=1)
ax.text(N(D("2027-01-10")), BAC + MR0 / 2, "MR 管理储备", fontsize=13, fontweight="bold",
        va="center", color="#333333")

# vertical lines
VTOP = 512000
for xd, col, txt, ha in ((STATUS, "#C0392B", "状态日\n2027-02-19", "center"), (END_PLAN, C_K, "原计划完工\n2027-05-31", "right"), (END_NEW, C_NB, "批准完工（T35）\n2027-06-11", "left"), (END_EST, C_K, "不压缩外推完工\n2027-07-13", "left")):
    ax.vlines(N(xd), 0, VTOP, color=col, lw=2.0, linestyles=(0, (5, 4)), zorder=1)
    dx = {"center": 0, "right": 1.5, "left": -1.5}[ha]
    ax.text(N(xd) + dx, VTOP + 3000, txt, fontsize=11, color=col, ha=ha, va="bottom", linespacing=1.3)

# curves
LS_F = (0, (4, 2.5))
ax.plot(x_pv, y_pv, color=C_PV, lw=3.4, zorder=4, label="PV 计划值（原基准）")
ax.plot(x_nb, y_nb, color=C_NB, lw=2.6, ls=(0, (1, 1.6)), zorder=3, label="PV 计划值（MR-02 新基准，至 06-11）")
ax.plot(x_act, y_ac, color=C_AC, lw=3.4, zorder=5, label="AC 实际成本")
ax.plot(x_act, y_ev, color=C_EV, lw=3.4, zorder=5, label="EV 挣值")
ax.plot(x_f, y_ac_f, color=C_AC, lw=3.4, ls=LS_F, zorder=5, label="AC 预测（至 EAC）")
ax.plot(x_f, y_ev_f, color=C_EV, lw=3.4, ls=LS_F, zorder=5, label="EV 预测（至 BAC）")

# SV / CV at status date
def bracket(y_a, y_b, col, dx, text):
    xs = N(STATUS) + dx
    ax.annotate("", xy=(xs, y_a), xytext=(xs, y_b),
                arrowprops=dict(arrowstyle="<|-|>", color=col, lw=2, mutation_scale=14,
                                shrinkA=0, shrinkB=0), zorder=7)
    ax.hlines([y_a, y_b], min(xs, N(STATUS)), max(xs, N(STATUS)), color=col, lw=1.2, zorder=7)
    ty = (y_a + y_b) / 2 if dx > 0 else y_b + 16000
    ax.text(xs + (-2 if dx < 0 else 2), ty, text, color=col, fontsize=15,
            fontweight="bold", ha="right" if dx < 0 else "left", va="center", zorder=8,
)

bracket(EV_S, PV_S, C_PV, -9, "SV")
bracket(EV_S, AC_S, C_AC, 9, "CV")

# right-side BAC / EAC / VAC
def rlabel(y, text, col):
    ax.annotate(text, xy=(x1, y), xytext=(x1 + 5, y), fontsize=13, fontweight="bold",
                color=col, va="center", annotation_clip=False,
                arrowprops=dict(arrowstyle="-", color=col, lw=1.2))
rlabel(BAC, "BAC", C_PV)
rlabel(EAC, "EAC", C_AC)
xv = x1 + 22
ax.annotate("", xy=(xv, BAC), xytext=(xv, EAC), annotation_clip=False,
            arrowprops=dict(arrowstyle="<|-|>", color=C_K, lw=1.6, mutation_scale=14,
                            shrinkA=0, shrinkB=0))
ax.text(xv + 3, (BAC + EAC) / 2, "VAC", fontsize=13, fontweight="bold", color=C_K,
        va="center", clip_on=False)

# axes
ax.set_xlim(x0, x1)
ax.set_ylim(0, 570000)
ax.xaxis.set_major_locator(mdates.MonthLocator())
ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y-%m"))
ax.tick_params(axis="x", labelsize=12)
ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, p: f"{v/10000:.0f}"))
ax.set_ylabel("累计金额（万元）", fontsize=12)
ax.set_xlabel("时间", fontsize=12)
for s in ("top", "right"):
    ax.spines[s].set_visible(False)
ax.spines["left"].set_linewidth(2)
ax.spines["bottom"].set_linewidth(2)
ax.set_title("挣值分析图（状态日 2027-02-19）", fontsize=18, fontweight="bold", pad=16)
ax.legend(loc="upper left", fontsize=11, frameon=True, framealpha=0.95,
          bbox_to_anchor=(0.01, 0.75), handlelength=4)

note = ("PV 194,023.44　EV 155,218.75　AC 178,501.56　SV = EV-PV = -38,804.69（SPI 0.80）　CV = EV-AC = -23,282.81（CPI 0.87）\n"
        "BAC 417,375.00　EAC = BAC÷CPI = 479,981.25　VAC = BAC-EAC = -62,606.25　MR 41,737.50　不压缩外推完工 = 119÷SPI ≈ 149 工作日 → 2027-07-13（单位：元）\n"
        "紫色点线为 MR-02 批准新基准 PV（BAC 494,510.06，06-11 完工，含 CR-01 与组合 1 赶工/测试费用）；EV、AC 状态日前为实绩，虚线为按 SPI、CPI 外推的预测。\n"
        "07-13 是不采取压缩时的外推，批准的更新基准完工日为 06-11。")
fig.text(0.08, 0.025, note, fontsize=10.5, color="#333333", va="bottom", linespacing=1.7)
fig.savefig(out, dpi=160)
print("ok")
