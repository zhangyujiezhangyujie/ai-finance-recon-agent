"""T52 最终项目报告图 6-1：预算计划与实际对比（原基准、MR-02 更新基准、决算）。数字取自 T02 v3.2 F 部分、G10。"""
import sys
import logging
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
plt.rcParams["font.family"] = "WenQuanYi Zen Hei"
out = sys.argv[1]

BASE0 = 417375.00
MR0 = 41737.50
BASE1 = 494510.06
MR1 = 49451.01
AC_S = 178501.56
FINAL = 493491.31
AFTER = round(FINAL - AC_S, 2)
assert AFTER == 314989.75
assert round(BASE0 + MR0, 2) == 459112.50
assert round(BASE1 + MR1, 2) == 543961.07

C_BASE = "#257de0"
C_MR = "#a9cdf5"
C_ACT1 = "#f47230"
C_ACT2 = "#f9b48f"
C_TXT = "#222222"

rows = ["原基准\n（阶段一）", "更新基准\n（MR-02 批准）", "实际决算"]
y = [2, 1, 0]
fig, ax = plt.subplots(figsize=(10, 4.6), dpi=200)
fig.subplots_adjust(left=0.15, right=0.97, top=0.84, bottom=0.2)
h = 0.52
gap = 1200
ax.barh(y[0], BASE0 - gap, height=h, color=C_BASE)
ax.barh(y[0], MR0 - gap, left=BASE0, height=h, color=C_MR)
ax.barh(y[1], BASE1 - gap, height=h, color=C_BASE, label="成本基准")
ax.barh(y[1], MR1 - gap, left=BASE1, height=h, color=C_MR, label="管理储备")
ax.barh(y[2], AC_S - gap, height=h, color=C_ACT1, label="状态日前实际成本（至 2027-02-19）")
ax.barh(y[2], AFTER - gap, left=AC_S, height=h, color=C_ACT2, label="状态日后实际成本（至 2027-06-11）")


def inside(x, yy, text, color="white"):
    ax.text(x, yy, text, ha="center", va="center", fontsize=10, color=color)


inside(BASE0 / 2, y[0], "成本基准 417,375.00")
inside(BASE1 / 2, y[1], "成本基准 494,510.06")
inside(AC_S / 2, y[2], "178,501.56")
inside(AC_S + AFTER / 2, y[2], "314,989.75", C_TXT)
ax.text(BASE0 + MR0 + 6000, y[0], "总预算 459,112.50", va="center", fontsize=10.5, color=C_TXT)
ax.text(BASE1 + MR1 + 6000, y[1], "总预算 543,961.07", va="center", fontsize=10.5, color=C_TXT)
ax.text(FINAL + 12000, y[2], "决算 493,491.31", va="center", fontsize=10.5, fontweight="bold", color=C_TXT)
ax.vlines(BASE1, -0.45, 1.3, color="#555555", lw=1.2, linestyles=(0, (4, 3)))
ax.text(BASE1, -0.55, "比更新成本基准少 1,018.75（未用 CR-01 应急）", ha="center", va="top", fontsize=9.5, color="#555555")
ax.set_yticks(y)
ax.set_yticklabels(rows, fontsize=10.5)
ax.set_xlim(0, 640000)
ax.set_ylim(-0.85, 2.45)
ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, p: f"{v/10000:.0f}"))
ax.set_xlabel("金额（万元）", fontsize=10)
for s in ("top", "right", "left"):
    ax.spines[s].set_visible(False)
ax.tick_params(axis="y", length=0)
ax.grid(axis="x", color="#e5e5e5", lw=0.8)
ax.set_axisbelow(True)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.2), ncol=4, fontsize=9, frameon=False, handlelength=1.6)
fig.savefig(out, dpi=200)
print("ok")
