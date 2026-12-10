"""T11 SRS 配图：图 2-1 系统组件图、图 3-1 端到端业务泳道图（含 CR-01 固定两级审核）。

内容取自 T11 v2.1 表 2-2 角色、表 2-3 运行环境、表 2-4 职责边界、表 3-1 端到端流程、FR-7 及附录 D，
技术栈取自《项目概述（组内版）》。彩色版，项目经理 2026-12-10 同意配图使用彩色。

用法：python3 tools/phase2_pm/srs_figures.py 输出目录
"""
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")

from matplotlib import font_manager
from matplotlib import patheffects
from matplotlib import pyplot as plt
from matplotlib.patches import FancyArrowPatch
from matplotlib.patches import FancyBboxPatch
from matplotlib.patches import Polygon
from matplotlib.patches import Rectangle

FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
font_manager.fontManager.addfont(FONT)
plt.rcParams["font.family"] = font_manager.FontProperties(fname=FONT).get_name()

NAVY = "#1f3a5f"
LINE = "#4a6078"
EDGE = "#8aa1b8"
PERSON = "#eaf1f8"
SYSTEM = "#e6f2ea"
AI = "#fbf1dc"
DECIDE = "#fdecc8"
CR = "#e07a3f"
LANE_A = "#f6f9fc"
LANE_B = "#eef3f8"


class Canvas:
    def __init__(self, w, h):
        self.fig = plt.figure(figsize=(w / 25.4, h / 25.4))
        ax = self.fig.add_axes([0, 0, 1, 1])
        ax.set_xlim(0, w)
        ax.set_ylim(h, 0)
        ax.axis("off")
        self.ax = ax

    def text(self, x, y, s, size=7, bold=False, color="black", ha="center", va="center", z=6):
        t = self.ax.text(x, y, s, fontsize=size, ha=ha, va=va, color=color, zorder=z, linespacing=1.35)
        if bold:
            t.set_path_effects([patheffects.withStroke(linewidth=size * 0.05, foreground=color)])
        return t

    def box(self, x, y, w, h, title, body=None, fill=PERSON, edge=EDGE, size=7, lw=0.6, tag=None, dashed=False):
        p = FancyBboxPatch((x - w / 2, y - h / 2), w, h, boxstyle="round,pad=0,rounding_size=1.6", facecolor=fill, edgecolor=edge, lw=lw, zorder=3, ls=(0, (3, 2)) if dashed else "-")
        self.ax.add_patch(p)
        if body:
            self.text(x, y - h / 2 + 3.4, title, size=size, bold=True, color=NAVY)
            self.text(x, y + 2.2, body, size=size - 0.8)
        else:
            self.text(x, y, title, size=size)
        if tag:
            tw = 2.1 * len(tag) + 2
            self.ax.add_patch(FancyBboxPatch((x + w / 2 - tw - 0.8, y - h / 2 - 2.2), tw, 3.6, boxstyle="round,pad=0,rounding_size=1", facecolor=CR, edgecolor=CR, lw=0, zorder=4))
            self.text(x + w / 2 - tw / 2 - 0.8, y - h / 2 - 0.4, tag, size=5.2, color="white", z=7)
        return dict(x=x, y=y, w=w, h=h)

    def diamond(self, x, y, s, w=24, h=8):
        self.ax.add_patch(Polygon([(x - w / 2, y), (x - w / 2 + 3, y - h / 2), (x + w / 2 - 3, y - h / 2), (x + w / 2, y), (x + w / 2 - 3, y + h / 2), (x - w / 2 + 3, y + h / 2)], closed=True, facecolor=DECIDE, edgecolor="#c9a45c", lw=0.6, zorder=3))
        self.text(x, y, s, size=6.4)
        return dict(x=x, y=y, w=w, h=h)

    def start(self, x, y):
        self.ax.add_patch(plt.Circle((x, y), 2.2, color=NAVY, zorder=4))

    def end(self, x, y):
        self.ax.add_patch(plt.Circle((x, y), 2.6, facecolor="white", edgecolor=NAVY, lw=0.8, zorder=4))
        self.ax.add_patch(plt.Circle((x, y), 1.6, color=NAVY, zorder=5))

    def path(self, pts, color=LINE, lw=0.7, dashed=False, label=None, lpos=None, head=True):
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        self.ax.plot(xs[:-1] + [xs[-1]], ys[:-1] + [ys[-1]], color=color, lw=lw, zorder=2, ls=(0, (3, 2)) if dashed else "-", solid_joinstyle="miter")
        if head:
            a = pts[-2]
            b = pts[-1]
            self.ax.add_patch(FancyArrowPatch(a, b, arrowstyle="-|>,head_length=0.55,head_width=0.28", mutation_scale=8, color=color, lw=0, zorder=4, shrinkA=0, shrinkB=0))
        if label:
            lx, ly = lpos
            self.text(lx, ly, label, size=5.8, color=NAVY, z=7)

    def save(self, out, dpi=220):
        self.fig.savefig(out, dpi=dpi, facecolor="white")
        plt.close(self.fig)


def swimlane(out, title=True):
    W = 300
    H = 330
    c = Canvas(W, H)
    lanes = ["财务人员", "系统（程序与规则引擎）", "AI 服务（OCR · 大模型）", "财务初审员", "财务主管复核员"]
    fills = [PERSON, SYSTEM, AI, PERSON, PERSON]
    x0 = 6
    lw = (W - 12) / len(lanes)
    top = 18
    bottom = H - 16
    if title:
        c.text(W / 2, 8, "图 3-1　端到端业务泳道图（含 CR-01 固定两级审核）", size=10, bold=True, color=NAVY)
    cx = []
    for i, name in enumerate(lanes):
        x = x0 + i * lw
        c.ax.add_patch(Rectangle((x, top), lw, bottom - top, facecolor=LANE_A if i % 2 == 0 else LANE_B, edgecolor="#b8c6d4", lw=0.5, zorder=0))
        c.ax.add_patch(Rectangle((x, top), lw, 9, facecolor=fills[i], edgecolor="#b8c6d4", lw=0.5, zorder=1))
        c.text(x + lw / 2, top + 4.5, name, size=7.4, bold=True, color=NAVY)
        cx.append(x + lw / 2)
    F, S, A, P, M = cx
    bw = 50
    # ① 收票
    c.start(F, 33)
    b1 = c.box(F, 46, bw, 13, "① 收票", "上传发票 PDF / 图片\n导入报销单、费用台账 Excel", fill=PERSON)
    c.path([(F, 35.2), (F, b1["y"] - 6.5)])
    b2 = c.box(S, 46, bw, 13, "存储原件与校验", "生成票据记录，状态“待识别”\nExcel 表头与逐行校验", fill=SYSTEM)
    c.path([(F + bw / 2, 46), (S - bw / 2, 46)])
    d1 = c.diamond(S, 64, "导入校验通过？")
    c.path([(S, 52.5), (S, 60)])
    c.path([(S - 12, 64), (F, 64), (F, 52.5)], label="否：按错误报告修正后重导", lpos=((F + S) / 2 - 4, 61.5))
    # ② 识别
    b3 = c.box(A, 80, bw, 13, "② 识别", "OCR 识别 + 关键字段抽取\n输出 6 个字段及置信度", fill=AI)
    c.path([(S + 12, 64), (A, 64), (A, 73.5)], label="是", lpos=(S + 16, 61.8))
    d2 = c.diamond(S, 96, "置信度达标？")
    c.path([(A, 86.5), (A, 96), (S + 12, 96)])
    b4 = c.box(F, 96, bw, 13, "核对待核对字段", "修正低置信度字段\n保留修改前后值（留痕）", fill=PERSON)
    c.path([(S - 12, 96), (F + bw / 2, 96)], label="否", lpos=(S - 16, 93.8))
    # ③ 归类
    b5 = c.box(S, 116, bw, 13, "③ 归类", "规则分类（类别字典内）\n未命中时取 AI 建议", fill=SYSTEM)
    c.path([(S, 100), (S, 109.5)], label="是", lpos=(S + 2.6, 104.5))
    c.path([(F, 102.5), (F, 116), (S - bw / 2, 116)])
    b6 = c.box(A, 116, bw, 13, "分类建议（建议实现）", "大模型在字典内给出类别\n不可用时跳过，主流程不中断", fill=AI, dashed=True)
    c.path([(S + bw / 2, 114), (A - bw / 2, 114)], dashed=True)
    c.path([(A - bw / 2, 118), (S + bw / 2, 118)], dashed=True)
    # ④ 对账
    b7 = c.box(F, 136, bw, 11, "④ 发起对账", None, fill=PERSON)
    c.path([(S, 122.5), (S, 128), (F, 128), (F, 130.5)])
    b8 = c.box(S, 150, bw, 13, "三方匹配与差异计算", "发票 · 报销单 · 费用记录\n金额由程序计算，保存批次快照", fill=SYSTEM)
    c.path([(F, 141.5), (F, 150), (S - bw / 2, 150)])
    # ⑤ 判异
    b9 = c.box(S, 170, bw, 13, "⑤ 判异", "五类规则检测\n生成异常证据链", fill=SYSTEM)
    c.path([(S, 156.5), (S, 163.5)])
    b10 = c.box(A, 170, bw, 13, "异常等级与 AI 说明", "引用程序算出的数值解释\n不做金额运算、不下结论", fill=AI)
    c.path([(S + bw / 2, 170), (A - bw / 2, 170)])
    d3 = c.diamond(S, 188, "存在疑似异常？")
    c.path([(A, 176.5), (A, 180.5), (S, 180.5)], head=False)
    c.path([(S, 176.5), (S, 184)])
    # ⑥ 审核（CR-01）
    b11 = c.box(P, 206, bw, 15, "⑥ 初审", "查看证据并填写理由\n建议确认异常 / 建议判定正常", fill=PERSON, edge=CR, lw=0.9, tag="CR-01")
    c.path([(S + 12, 188), (P, 188), (P, 198.5)], label="是", lpos=(S + 16, 185.8))
    d4 = c.diamond(P, 226, "需补充材料？")
    c.path([(P, 213.5), (P, 222)])
    b12 = c.box(M, 244, bw, 15, "⑥ 主管复核", "复核当轮初审意见与证据快照\n同一账号不得复核本人初审", fill=PERSON, edge=CR, lw=0.9, tag="CR-01")
    c.path([(P + 12, 226), (M, 226), (M, 236.5)], label="否：提交，进入待复核", lpos=(P + 30, 223.6))
    d5 = c.diamond(M, 264, "需补充材料？")
    c.path([(M, 251.5), (M, 260)])
    b13 = c.box(F, 236, bw, 15, "补充材料后重提", "退回原因与补充项保留\n创建新轮次，回到待初审", fill=PERSON, edge=CR, lw=0.9)
    c.path([(P - 12, 226), (F + 10, 226), (F + 10, 228.5)], label="是：退回", lpos=((F + P) / 2 + 18, 223.6))
    c.path([(M - 12, 264), (F + 14, 264), (F + 14, 243.5)], label="是：退回", lpos=((F + M) / 2 + 30, 261.6))
    c.path([(F - 10, 228.5), (F - 10, 200), (P - bw / 2, 200)])
    b14 = c.box(M, 284, bw, 13, "提交最终结论", "确认异常 / 判定正常\n与初审不一致时写改判原因", fill=PERSON, edge=CR, lw=0.9)
    c.path([(M, 268), (M, 277.5)], label="否", lpos=(M + 2.6, 272.5))
    b15 = c.box(S, 284, bw, 13, "结案与留痕", "状态置“已完成”\n保存两级意见、轮次、操作日志", fill=SYSTEM)
    c.path([(M - bw / 2, 284), (S + bw / 2, 284)])
    # ⑦ 出报
    b16 = c.box(S, 303, bw, 11, "⑦ 统计与导出报表（建议实现）", None, fill=SYSTEM, dashed=True)
    c.path([(S, 290.5), (S, 297.5)])
    c.path([(S - 12, 188), (S - 27, 188), (S - 27, 303), (S - bw / 2, 303)], label="否", lpos=(S - 16, 185.8))
    c.end(S, 314)
    c.path([(S, 308.5), (S, 311.4)])
    c.text(W / 2, H - 8, "规则：禁止跳级审核；初审意见不结案，主管复核生效后才结案；大模型 API 不可用时跳过虚线步骤，上传、识别、对账、审核主流程照常运行。", size=6.2, color=NAVY)
    c.save(out)


def components(out, title=True):
    W = 300
    H = 200
    c = Canvas(W, H)
    if title:
        c.text(W / 2, 8, "图 2-1　系统组件图（B/S 架构 Web 原型）", size=10, bold=True, color=NAVY)
    # 用户层
    users = ["财务人员", "财务初审员", "财务主管复核员", "系统管理员", "管理层（只读）"]
    for i, u in enumerate(users):
        c.box(40 + i * 55, 22, 44, 9, u, None, fill="white", edge=EDGE, size=6.6)
    c.text(10, 22, "用户", size=6.6, color=NAVY, ha="left")
    # 前端
    fe = c.box(150, 46, 270, 20, "前端 Web　Vue 3 + Vite + Element Plus + ECharts", "票据上传与查询 · 待核对字段 · 对账与异常列表 · 两级审核工作台 · 报表图表", fill=PERSON, size=7.4)
    for i in range(5):
        c.path([(40 + i * 55, 26.5), (40 + i * 55, 35.5)])
    c.text(150 + 2, 61, "HTTPS / REST", size=5.8, color=NAVY, ha="left")
    c.path([(150, 56), (150, 70)])
    # 后端
    c.ax.add_patch(FancyBboxPatch((15, 70), 175, 66, boxstyle="round,pad=0,rounding_size=2", facecolor=SYSTEM, edgecolor=EDGE, lw=0.7, zorder=1))
    c.text(102, 75.5, "业务后端　Spring Boot · Java 17（金额、差异一律在此计算）", size=7.4, bold=True, color=NAVY)
    mods = [
        ("S1 认证与权限", "角色 · 部门 · 轮次校验"),
        ("M1 票据与导入", "上传 · 归档 · Excel 校验"),
        ("M3 分类规则", "类别字典 · 规则优先"),
        ("M4 对账引擎", "三方匹配 · 差异 · 快照"),
        ("M5 异常检测", "五类规则 · 证据链"),
        ("M5.3 两级审核流程", "状态机 · 初审 → 复核"),
        ("M6 统计导出", "图表数据 · Excel"),
        ("审计日志", "只读 · 可检索导出"),
    ]
    for i, (t, b) in enumerate(mods):
        col = i % 4
        row = i // 4
        bx = 37 + col * 43
        by = 93 + row * 27
        cr = "CR-01" if t.startswith("M5.3") else None
        c.box(bx, by, 39, 18, t, b, fill="white", edge=CR if cr else EDGE, size=6.4, lw=0.9 if cr else 0.6, tag=cr)
    # AI 服务
    c.ax.add_patch(FancyBboxPatch((205, 70), 85, 66, boxstyle="round,pad=0,rounding_size=2", facecolor=AI, edgecolor="#d4b27a", lw=0.7, zorder=1))
    c.text(247.5, 75.5, "AI 服务　Python 3.10 + FastAPI", size=7.4, bold=True, color=NAVY)
    c.box(247.5, 90, 70, 12, "OCR 调用与字段抽取", None, fill="white", edge="#d4b27a", size=6.6)
    c.box(247.5, 106, 70, 12, "分类建议（字典内）", None, fill="white", edge="#d4b27a", size=6.6)
    c.box(247.5, 122, 70, 12, "异常说明与月度说明生成", None, fill="white", edge="#d4b27a", size=6.6)
    c.path([(190, 98), (205, 98)])
    c.path([(205, 108), (190, 108)])
    c.text(197.5, 94.5, "内部 HTTP", size=5.4, color=NAVY)
    # 外部依赖
    c.box(225, 156, 46, 15, "PaddleOCR", "本地部署 · 文字识别", fill="white", edge="#d4b27a", size=6.6)
    c.box(272, 156, 40, 15, "大模型 API", "外部调用 · 可降级", fill="white", edge="#d4b27a", size=6.6, dashed=True)
    c.path([(225, 136), (225, 148.5)])
    c.path([(272, 136), (272, 148.5)], dashed=True)
    c.text(274, 142.5, "不可用时主流程照常", size=5.2, color=NAVY, ha="left")
    # 存储
    def cyl(x, y, w, h, t, b):
        c.ax.add_patch(Rectangle((x - w / 2, y - h / 2), w, h, facecolor=PERSON, edgecolor=EDGE, lw=0.6, zorder=3))
        from matplotlib.patches import Ellipse
        c.ax.add_patch(Ellipse((x, y - h / 2), w, 4, facecolor=PERSON, edgecolor=EDGE, lw=0.6, zorder=4))
        c.ax.add_patch(Ellipse((x, y + h / 2), w, 4, facecolor=PERSON, edgecolor=EDGE, lw=0.6, zorder=2))
        c.text(x, y - 1, t, size=6.8, bold=True, color=NAVY)
        c.text(x, y + 4, b, size=5.8)
    cyl(55, 162, 66, 16, "MySQL 8", "票据 · 费用记录 · 对账批次 · 审核意见 · 日志")
    cyl(135, 162, 56, 16, "文件存储", "票据原件 PDF / 图片 · Excel")
    c.box(183, 162, 30, 14, "备份与监控", "WBS 6.1.2", fill="white", edge=EDGE, size=6.4, dashed=True)
    c.path([(55, 136), (55, 152)])
    c.path([(135, 136), (135, 152)])
    c.text(57, 144, "读写", size=5.6, color=NAVY, ha="left")
    c.text(137, 144, "存取原件", size=5.6, color=NAVY, ha="left")
    c.path([(168, 162), (163.5, 162)], dashed=True)
    c.text(W / 2, H - 12, "职责边界：OCR 只识别文字；大模型只做理解、分类建议和说明，不做金额运算、不改财务记录；最终结论由财务主管复核员给出。", size=6.2, color=NAVY)
    c.text(W / 2, H - 6, "开发分工：前端 刘毅辉　后端 邓皓天（技术负责人）、刘毅辉　AI 服务 邓皓天　需求与测试 吴梓民", size=6.0, color=NAVY)
    c.save(out)


if __name__ == "__main__":
    out = Path(sys.argv[1])
    out.mkdir(parents=True, exist_ok=True)
    swimlane(out / "T11_图3-1_业务泳道图.png")
    components(out / "T11_图2-1_系统组件图.png")
    print(sorted(p.name for p in out.glob("T11_*.png")))
