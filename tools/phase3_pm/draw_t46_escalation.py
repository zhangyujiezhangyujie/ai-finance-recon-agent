"""T46 沟通管理计划图 6-1：问题升级路径（按 T46 第 6 节文字绘制）。"""
import sys
import logging
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
plt.rcParams["font.family"] = "WenQuanYi Zen Hei"
out = sys.argv[1]

C_N = "#257de0"
C_NF = "#e8f1fc"
C_S = "#f47230"
C_SF = "#fdeee6"
C_K = "#333333"

fig, ax = plt.subplots(figsize=(10, 5.2), dpi=200)
fig.subplots_adjust(left=0.01, right=0.99, top=0.99, bottom=0.01)
ax.set_xlim(0, 100)
ax.set_ylim(0, 52)
ax.axis("off")


def box(x, y, w, h, text, ec, fc, bold=False):
    ax.add_patch(FancyBboxPatch((x - w / 2, y - h / 2), w, h, boxstyle="round,pad=0.3,rounding_size=1.2", ec=ec, fc=fc, lw=1.6))
    ax.text(x, y, text, ha="center", va="center", fontsize=10, color=C_K, linespacing=1.4, fontweight="bold" if bold else "normal")


def arrow(x0, y0, x1, y1, col, text=None, tx=None, ty=None, ha="center"):
    ax.annotate("", xy=(x1, y1), xytext=(x0, y0), arrowprops=dict(arrowstyle="-|>", color=col, lw=1.5, mutation_scale=13, shrinkA=0, shrinkB=0))
    if text:
        ax.text(tx, ty, text, ha=ha, va="center", fontsize=9, color=col, linespacing=1.3)


ax.text(1, 50, "一般问题", fontsize=11, fontweight="bold", color=C_N, va="center")
box(11, 34, 18, 8, "问题相关人员\n直接沟通并登记", C_N, C_NF)
box(39, 34, 14, 8, "项目经理协调", C_N, C_NF, bold=True)
arrow(20.3, 34, 31.7, 34, C_N, "24 小时内未解决\n或跨工作包依赖", 26, 39)
box(66, 44, 20, 7, "项目经理与\n职能部门经理协商", C_N, C_NF)
box(91, 44, 14, 7, "承建方总经理", C_N, C_NF, bold=True)
box(73, 24, 30, 8, "项目发起人与甲方预算审批人\n书面决策", C_N, C_NF, bold=True)
arrow(46.3, 36, 55.7, 44, C_N, "跨部门资源冲突", 49, 43.5, "right")
arrow(76.3, 44, 83.7, 44, C_N, "不能解决", 80, 47.5)
arrow(46.3, 32, 57.7, 24, C_N, "涉及总预算、总工期、\n范围基准或甲方审批", 50, 24.5, "right")

ax.plot([0.5, 99.5], [16, 16], color="#bbbbbb", lw=1, ls=(0, (4, 3)))
ax.text(1, 13.5, "安全事件", fontsize=11, fontweight="bold", color=C_S, va="center")
box(14, 6, 24, 8, "数据泄露、越权访问\n或真实财务数据误传", C_S, C_SF)
box(48, 6, 26, 8, "立即停止相关操作\n通知技术负责人和项目经理", C_S, C_SF)
box(84, 6, 24, 8, "甲方 IT / 信息安全部门", C_S, C_SF, bold=True)
arrow(26.3, 6, 34.7, 6, C_S, "立即", 30.5, 9.3)
arrow(61.3, 6, 71.7, 6, C_S, "当日升级", 66.5, 9.3)
fig.savefig(out, dpi=200)
print("ok")
