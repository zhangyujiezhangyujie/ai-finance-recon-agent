"""T03 SWOT 思维导图式分析图（彩色，按项目经理 12-02 要求）。用法：python3 t03_swot_figure.py out.png"""
import sys
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.patches import FancyBboxPatch
from matplotlib.path import Path
from matplotlib.patches import PathPatch

FONT = '/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc'
font_manager.fontManager.addfont(FONT)
plt.rcParams['font.family'] = font_manager.FontProperties(fname=FONT).get_name()

BR = [
    # (title, side, items)
    ('1. 优势 Strengths', 'R', ['1.1 业务痛点具体，\n核对路径明确',
                               '1.2 OCR、规则、AI、\n人工复核分工清晰',
                               '1.3 关键金额由规则计算，\n审核依据可追溯',
                               '1.4 交付可拆分为\n明确模块和验收成果']),
    ('2. 劣势 Weaknesses', 'R', ['2.1 缺少经授权的\n真实票据样本',
                                '2.2 识别效果与人工节省\n比例尚无实测',
                                '2.3 票据模板和异常规则\n仍需甲方确认',
                                '2.4 API 调用与运维\n成本待核实']),
    ('3. 机会 Opportunities', 'R', ['3.1 字段抽取、规则配置\n组件可沉淀复用',
                                   '3.2 可向业务相似的\n制造企业推广',
                                   '3.3 电子票据与线上报销\n普及，数字化空间大']),
    ('5. 应对策略 Strategies', 'L', ['5.1 SO 以受控 Web 原型\n切入制造企业对账',
                                    '5.2 WO 先用虚构样本\n验证，再与甲方实测',
                                    '5.3 ST 金额走规则、AI 只作\n解释，人工复核把关',
                                    '5.4 WT 权限分级、模拟数据\n先行，安全评审后接入']),
    ('4. 威胁 Threats', 'L', ['4.1 模糊、倾斜票据\n降低识别质量',
                             '4.2 误报影响财务\n人员信任',
                             '4.3 财务数据敏感，\n须授权和安全审查',
                             '4.4 通用费控 SaaS\n功能已较成熟',
                             '4.5 成本收益估值偏差\n影响双方决策']),
]

W, H = 33.4, 14.6
fig, ax = plt.subplots(figsize=(W, H), dpi=170)
ax.set_xlim(0, W); ax.set_ylim(0, H); ax.axis('off')


def box(cx, cy, w, h, text, size, lw, bold=False, fc='white', ec='black', tc='black'):
    ax.add_patch(FancyBboxPatch((cx - w / 2, cy - h / 2), w, h,
                                boxstyle='round,pad=0.02,rounding_size=0.12',
                                fc=fc, ec=ec, lw=lw))
    ax.text(cx, cy, text, ha='center', va='center', fontsize=size,
            fontweight='bold' if bold else 'normal', color=tc, linespacing=1.25)


def curve(x0, y0, x1, y1, lw):
    mx = (x0 + x1) / 2
    p = Path([(x0, y0), (mx, y0), (mx, y1), (x1, y1)],
             [Path.MOVETO, Path.CURVE4, Path.CURVE4, Path.CURVE4])
    ax.add_patch(PathPatch(p, fc='none', ec='#9AA5A0', lw=lw))


CX, CY, CW, CH = W / 2, H / 2, 5.2, 2.5
LEAF_W, LEAF_H, GAP = 5.4, 1.0, 0.18
BW, BH = 5.4, 0.95


def side_layout(branches, side):
    n_leaf = sum(len(b[2]) for b in branches)
    total = n_leaf * LEAF_H + (n_leaf - 1) * GAP + (len(branches) - 1) * 0.45
    y = CY + total / 2
    bx = CX + (6.4 if side == "R" else -6.4)
    lx = CX + (13.6 if side == "R" else -13.6)
    for title, _, items in branches:
        ys = []
        for it in items:
            yc = y - LEAF_H / 2
            ys.append(yc)
            box(lx, yc, LEAF_W, LEAF_H, it, 21, 1.0, fc='#E4EFD6', ec='#B9CDA0', tc='#333333')
            y -= LEAF_H + GAP
        y -= 0.45 - GAP
        by = (ys[0] + ys[-1]) / 2
        box(bx, by, BW, BH, title, 25, 0, True, fc='#E2734A', ec='#E2734A', tc='white')
        sx = CX + (CW / 2 if side == 'R' else -CW / 2)
        curve(sx, CY, bx - (BW / 2 if side == 'R' else -BW / 2), by, 1.6)
        for yc in ys:
            curve(bx + (BW / 2 if side == 'R' else -BW / 2), by,
                  lx - (LEAF_W / 2 if side == 'R' else -LEAF_W / 2), yc, 0.8)


side_layout([b for b in BR if b[1] == 'R'], 'R')
side_layout([b for b in BR if b[1] == 'L'], 'L')
box(CX, CY, CW, CH, 'SWOT 分析\nAI 财务票据整理与\n异常对账智能体', 27, 0, True, fc='#4E9F78', ec='#4E9F78', tc='white')
fig.savefig(sys.argv[1], bbox_inches='tight', facecolor='white')
