"""T49 绩效报告挣值图：原基准口径，截至报告日 2027-02-19（MR-02 新基准当时待批，不画）。数据同 T29 V2.9。"""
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
PV_S = 194023.44
EV_S = 155218.75
AC_S = 178501.56
EAC = 479981.25
START = D("2026-12-01")
WEEK0 = D("2027-02-15")
STATUS = D("2027-02-19")
END_PLAN = D("2027-05-31")
END_EST = D("2027-07-13")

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
x_act = x_pv[x_pv <= N(STATUS) + 1e-9]
y_ev = y_pv[: len(x_act)] * 0.8
y_ac = y_ev * 1.15
x_f = np.arange(N(STATUS), N(END_EST) + 0.01, 0.5)
frac = (x_f - N(STATUS)) / (N(END_EST) - N(STATUS))
x_map = N(STATUS) + frac * (N(END_PLAN) - N(STATUS))
g = (np.interp(x_map, x_pv, y_pv) - PV_S) / (BAC - PV_S)
y_ev_f = EV_S + (BAC - EV_S) * g
y_ac_f = AC_S + (EAC - AC_S) * g

C_PV = "#C0392B"
C_EV = "#2E6DB4"
C_AC = "#1E8C3A"
C_K = "#444444"

fig, ax = plt.subplots(figsize=(10, 5.6), dpi=200)
fig.subplots_adjust(left=0.09, right=0.88, top=0.90, bottom=0.11)
x0 = N(D("2026-11-25"))
x1 = N(D("2027-07-25"))
ax.axvspan(N(WEEK0), N(STATUS), color="#F6D7A7", lw=0, zorder=0)
ax.text(N(WEEK0) - 1, 455000, "报告周\n02-15 至 02-19", fontsize=10, color="#8A5A00", ha="right", va="center", linespacing=1.3)
for xd, col, txt in ((STATUS, C_PV, "状态日 02-19"), (END_PLAN, C_K, "原计划完工 05-31"), (END_EST, C_K, "外推完工 07-13")):
    ax.vlines(N(xd), 0, 500000, color=col, lw=1.4, linestyles=(0, (5, 4)), zorder=1)
    ax.text(N(xd), 505000, txt, fontsize=10, color=col, ha="center", va="bottom")
LS_F = (0, (4, 2.5))
ax.plot(x_pv, y_pv, color=C_PV, lw=2.6, zorder=4, label="PV 计划值（原基准）")
ax.plot(x_act, y_ev, color=C_EV, lw=2.6, zorder=5, label="EV 挣值")
ax.plot(x_act, y_ac, color=C_AC, lw=2.6, zorder=5, label="AC 实际成本")
ax.plot(x_f, y_ev_f, color=C_EV, lw=2.4, ls=LS_F, zorder=5, label="EV 预测（至 BAC）")
ax.plot(x_f, y_ac_f, color=C_AC, lw=2.4, ls=LS_F, zorder=5, label="AC 预测（至 EAC）")


def bracket(y_a, y_b, col, dx, text):
    xs = N(STATUS) + dx
    ax.annotate("", xy=(xs, y_a), xytext=(xs, y_b), arrowprops=dict(arrowstyle="<|-|>", color=col, lw=1.6, mutation_scale=11, shrinkA=0, shrinkB=0), zorder=7)
    ax.hlines([y_a, y_b], min(xs, N(STATUS)), max(xs, N(STATUS)), color=col, lw=1.0, zorder=7)
    ax.text(xs + (-1.5 if dx < 0 else 1.5), (y_a + y_b) / 2, text, color=col, fontsize=12, fontweight="bold", ha="right" if dx < 0 else "left", va="center", zorder=8)


bracket(EV_S, PV_S, C_PV, -16, "SV")
bracket(EV_S, AC_S, C_AC, 12, "CV")


def rlabel(y, text, col):
    ax.annotate(text, xy=(x1, y), xytext=(x1 + 4, y), fontsize=11, fontweight="bold", color=col, va="center", annotation_clip=False, arrowprops=dict(arrowstyle="-", color=col, lw=1.0))


rlabel(BAC, "BAC", C_PV)
rlabel(EAC, "EAC", C_AC)
ax.set_xlim(x0, x1)
ax.set_ylim(0, 540000)
ax.xaxis.set_major_locator(mdates.MonthLocator())
ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y-%m"))
ax.tick_params(labelsize=10)
ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, p: f"{v/10000:.0f}"))
ax.set_ylabel("累计金额（万元）", fontsize=10.5)
for s in ("top", "right"):
    ax.spines[s].set_visible(False)
ax.set_title("挣值分析图（报告日 2027-02-19，原基准口径）", fontsize=13, fontweight="bold", pad=22)
ax.legend(loc="upper left", fontsize=9.5, frameon=True, framealpha=0.95, bbox_to_anchor=(0.01, 0.80), handlelength=3.5)
fig.savefig(out, dpi=200)
print("ok")
