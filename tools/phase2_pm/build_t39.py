"""生成 T39 资源管理计划（项目经理主笔），数据取自 D 的活动资源估算 JSON。"""
import json
import sys
from collections import defaultdict
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from docx import Document

sys.path.insert(0, str(Path(__file__).parent))
from docgen import Doc
from docgen import money
from docgen import num

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "docs" / "阶段二"
TMP = ROOT / "tmp" / "t39"
TMP.mkdir(parents=True, exist_ok=True)

font_manager.fontManager.addfont("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc")
plt.rcParams["font.family"] = "WenQuanYi Zen Hei"
plt.rcParams["axes.unicode_minus"] = False

data = json.loads((OUT / "T39_D活动资源估算.json").read_text(encoding="utf-8"))
months = data["months"]
month_label = ["2026-12", "2027-01", "2027-02", "2027-03", "2027-04", "2027-05", "2027-06"]
md = data["calendar_workdays"]
mpd = data["monthly_persondays"]
mpm = data["monthly_personmonths"]
acts = data["activities"]
remaining = data["remaining_activities"]
peaks = data["remaining_period_peak_FTE"]

ROLE_ORDER = ["PM", "BA", "B1", "B2", "FE", "AI", "QA", "QA2", "B1_POOL", "B2_POOL", "FE_POOL"]
ROLE_NAME = {
    "PM": "项目经理",
    "BA": "需求分析师",
    "B1": "后端开发（技术负责人）",
    "B2": "后端开发（二）",
    "FE": "前端开发",
    "AI": "AI 算法",
    "QA": "测试工程师",
    "QA2": "借调测试 QA2",
    "B1_POOL": "后端补充工程师（一）",
    "B2_POOL": "后端补充工程师（二）",
    "FE_POOL": "前端补充工程师",
}
RACI_COL = {
    "PM": "项目经理",
    "BA": "需求分析",
    "B1": "技术负责人",
    "B2": "后端（二）",
    "FE": "前端开发",
    "AI": "AI 算法",
    "QA": "测试",
    "QA2": "测试",
}
POOL_OF = {"B1": "B1_POOL", "B2": "B2_POOL", "FE": "FE_POOL"}

# ---------- 一、按岗位汇总工作量来源 ----------
src = defaultdict(lambda: {"base": 0.0, "cr": 0.0, "crash": 0.0, "rework": 0.0, "n": 0})
for a in acts:
    if a["role"] == "EXT":
        continue
    key = "cr" if a["source"] == "CR-01增量" else "base"
    src[a["role"]][key] += a["base_persondays"]
    src[a["role"]]["crash"] += a["crash_added_persondays"]
    src[a["role"]]["rework"] += a["QA2_rework_persondays"]
    src[a["role"]]["n"] += 1
src["PM"]["base"] += 25.0
total_src = {k: sum(v[k] for v in src.values()) for k in ["base", "cr", "crash", "rework"]}
grand = sum(total_src.values())
assert abs(total_src["base"] - 245) < 1e-6
assert abs(grand - data["finance_reconciliation"]["effort_total_persondays"]) < 1e-6

# ---------- 二、按执行资源汇总（主岗与补人） ----------
exec_total = {r: sum(mpd[r].values()) for r in ROLE_ORDER}
assert abs(sum(exec_total.values()) - grand) < 1e-6
month_total_pd = {m: sum(mpd[r][m] for r in ROLE_ORDER) for m in months}
month_total_pm = {m: month_total_pd[m] / md[m] for m in months}
peak_month = max(months, key=lambda m: month_total_pd[m])

# ---------- 三、剩余活动窗口（入场与释放） ----------
win = defaultdict(list)
for a in remaining:
    if a["role"] == "EXT":
        continue
    win[a["role"]].append(a)
    if a["required_supplement_people"]:
        win[POOL_OF[a["role"]]].append(a)


def first_last(role):
    lst = win[role]
    return min(a["start"] for a in lst), max(a["finish"] for a in lst)


def remain_pd(role):
    if role.endswith("_POOL"):
        return sum(a["supplement_assigned_persondays"] for a in win[role])
    return sum(a["core_assigned_persondays"] for a in win[role])


# ---------- 四、RACI 一致性 ----------
raci = Document(str(ROOT / "T17_职责分工表.docx")).tables[3]
heads = [c.text for c in raci.rows[0].cells]
raci_r = {}
raci_a = {}
for row in raci.rows[1:]:
    cells = [c.text.strip() for c in row.cells]
    if cells[0].count(".") != 2:
        continue
    raci_r[cells[0]] = {heads[i] for i, v in enumerate(cells) if i >= 3 and "R" in v}
    raci_a[cells[0]] = [heads[i] for i, v in enumerate(cells) if i >= 3 and "A" in v]
raci_ok = 0
raci_bad = []
for a in remaining:
    if a["role"] == "EXT":
        continue
    col = RACI_COL[a["role"]]
    if col in raci_r.get(a["wbs"], set()):
        raci_ok += 1
    else:
        raci_bad.append(a["activity_id"])
n_remaining = len([a for a in remaining if a["role"] != "EXT"])
n_cr = len([a for a in remaining if a["source"] == "CR-01增量"])
assert not raci_bad, raci_bad

# ---------- 五、图 ----------
hatches = ["", "///", "\\\\\\", "xxx", "...", "---", "|||", "ooo", "+++", "", ""]
grays = ["#000000", "#ffffff", "#ffffff", "#ffffff", "#ffffff", "#ffffff", "#ffffff", "#bfbfbf", "#7f7f7f", "#d9d9d9", "#595959"]
fig, ax = plt.subplots(figsize=(9.6, 5.4), dpi=200)
bottom = [0.0] * len(months)
for i, r in enumerate(ROLE_ORDER):
    vals = [mpm[r][m] for m in months]
    ax.bar(month_label, vals, bottom=bottom, color=grays[i], edgecolor="black", hatch=hatches[i], linewidth=0.6, label=ROLE_NAME[r], width=0.62)
    bottom = [b + v for b, v in zip(bottom, vals)]
for x, tot in zip(month_label, bottom):
    ax.text(x, tot + 0.06, f"{tot:.2f}", ha="center", va="bottom", fontsize=9)
ax.set_ylabel("月平均等效全职人数（人月 / 月）")
ax.set_xlabel("月份（2027-06 只排至 6 月 11 日）")
ax.set_ylim(0, max(bottom) * 1.18)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.legend(loc="upper left", fontsize=8, ncol=2, frameon=False)
ax.axvline(2.09, color="black", linestyle=":", linewidth=0.8)
ax.text(2.13, max(bottom) * 1.1, "状态日 2027-02-19", fontsize=8)
fig.tight_layout()
fig1 = TMP / "t39_histogram.png"
fig.savefig(fig1)
plt.close(fig)

orig_pd = [43.68, 50.64, 41.56, 55.54, 29.08, 24.50, 0.0]
new_pd = [month_total_pd[m] for m in months]
fig, ax = plt.subplots(figsize=(9.6, 4.2), dpi=200)
xs = list(range(len(months)))
ax.bar([x - 0.18 for x in xs], orig_pd, width=0.36, color="white", edgecolor="black", hatch="///", label="原基准（T24 v1.0 表 4-2，245 人天）")
ax.bar([x + 0.18 for x in xs], new_pd, width=0.36, color="#808080", edgecolor="black", label=f"更新基准（本计划，{grand:.2f} 人天）")
for x, a_, b_ in zip(xs, orig_pd, new_pd):
    ax.text(x - 0.18, a_ + 1, f"{a_:.1f}", ha="center", fontsize=8)
    ax.text(x + 0.18, b_ + 1, f"{b_:.1f}", ha="center", fontsize=8)
ax.set_xticks(xs)
ax.set_xticklabels(month_label)
ax.set_ylabel("期望人天")
ax.set_ylim(0, max(new_pd) * 1.2)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.legend(loc="upper right", fontsize=8, frameon=False)
fig.tight_layout()
fig2 = TMP / "t39_compare.png"
fig.savefig(fig2)
plt.close(fig)

# ---------- 六、文档 ----------
doc = Doc("资源管理计划")
doc.title("资源管理计划", [
    "项目名称：AI财务票据整理与异常对账智能体",
    "文档编号：T39　｜　版本：v1.0　｜　日期：2026-11-29　｜　模拟生效日：2027-02-22",
    "编制人：项目经理 张雨杰（主笔）；成员 D 邓皓天（活动资源估算）　｜　批准人：甲方项目发起人",
])

doc.h1("一、文档说明")
doc.p("本计划说明项目在状态日 2027-02-19 之后如何获得、培养、管理和释放人力资源，并给出按活动估算的岗位人天和资源直方图。它是《软件项目管理计划》（T24 v2.0）第四章的展开，资源数字只取自已批准的 T35 更新进度基准、T21 / T22 成本 v2.x 和 D 的活动资源估算，不另设一套数字。")
doc.p("本计划覆盖项目全周期 2026-12-01 至 2027-06-11（127 个工作日）。状态日前的投入只作为预算期望权重列示，不代表实际出勤；状态日后的 61 项剩余活动（含 CR-01 的 8 项）按批准排程落实到人。")
doc.table(("表 1-1", "编制依据"), ["编号", "文档", "版本", "本计划引用的内容"], [
    ["T02", "项目假设表", "v2.5", "C1–C3 团队与单价；B3、B4 日历（含端午节 2027-06-09）；F10 进度目标；F13 预算"],
    ["T05 / T06", "团队章程 / 组织架构图", "v1.3 / v1.1", "平衡矩阵职权划分、人员派出与替换、冲突处理"],
    ["T17", "职责分工表", "v1.0", "工作包级 RACI，核对执行岗位"],
    ["T15 / T16", "活动清单 / AOA 网络图", "V2.1", "61 项剩余活动的岗位、PERT 工期、ES / EF 和关键路径"],
    ["T35 及附件", "进度压缩与更新基准甘特图；执行事项确认单", "V1.1 / v1.1", "组合 1 赶工补人、借调 QA2 到岗条件、35 项赶工活动追加人天"],
    ["T21 / T22", "成本估计 / 成本预算", "V2.1 / V2.2", "人工 440,208.50 元；新成本基准 494,510.06 元"],
    ["T39 附", "D 活动资源估算（docx + json）", "V0.1", "逐活动岗位、人天、所需人数；岗位 × 月份人天与人月"],
    ["T38", "质量管理计划", "v0.1", "QA2 分批回归 28 / 19 / 7 及测试环境要求"],
    ["课程模板", "staffing management plan、activity resource requirements、resource histogram", "—", "章节结构与直方图口径"],
], widths=[1.3, 3.2, 1.4, 5.2])

doc.h1("二、版本记录")
doc.table(None, ["版本", "日期", "修改内容", "修改人"], [
    ["v1.0", "2026-11-29", "初稿。采用 D 的活动资源估算 V0.1，落实三类赶工补人和 QA2 的来源、到岗与离场日期，编制资源直方图、培养与释放计划，核对 RACI、甘特图和成本人天", "项目经理"],
], widths=[1, 1.5, 6.5, 1.5])

doc.h1("三、资源需求")
doc.h2("3.1 估算口径")
doc.items([
    "人天表示有效投入，工期表示活动跨度，两者分列。综合单价 1,500 元 / 人天（假设表 C3），已含工资、社保和管理费。",
    "每项活动主岗 1 人；压缩后主岗 1 人干不完的工作量与赶工追加人天一起计入“同岗补人”，不把超负荷藏在主岗里。补人数按活动期间平均负荷向上取整。",
    "月度人月 = 当月期望人天 ÷ 当月完整工作日数，表示月平均等效全职人数，用于直方图；不是在册人数。2027-06 分母用全月 21 个工作日，项目只排到 6 月 11 日。",
    "7 个岗位按独立人员排程，同一扮演者兼任的两个岗位不合并容量（T06 4.2）。不采用周末加班（假设表 B3）。",
])
doc.h2("3.2 按岗位的工作量来源")
doc.p("全周期期望投入合计 " + num(grand, 4) + " 人天。其中原基准 245 人天（含 1.3.1 持续跟踪 25 人天），CR-01 增量 13.5833 人天，组合 1 赶工追加 33.8550 人天，QA2 回归返工 1.0333 人天。")
rows = []
for r in ["PM", "BA", "B1", "B2", "FE", "AI", "QA", "QA2"]:
    v = src[r]
    tot = v["base"] + v["cr"] + v["crash"] + v["rework"]
    rows.append([ROLE_NAME[r], num(v["base"], 2), num(v["cr"], 2), num(v["crash"], 2), num(v["rework"], 2), num(tot, 2)])
rows.append(["合计", num(total_src["base"], 2), num(total_src["cr"], 2), num(total_src["crash"], 2), num(total_src["rework"], 2), num(grand, 2)])
doc.table(("表 3-1", "按岗位的期望人天来源"), ["岗位", "原基准", "CR-01 增量", "赶工追加", "回归返工", "合计"], rows, widths=[3, 1.4, 1.4, 1.4, 1.4, 1.4], align="lrrrrr", bold_rows=(len(rows),))
doc.p("说明：项目经理原基准含 1.3.1 持续跟踪 25 人天，延期 8 个工作日不追加（T35、T21）。测试工程师原基准 35.83 人天中的 5.17 人天（5.3.1-A 回归）转由 QA2 执行，列在 QA2 行，不重复计费。")
doc.p("人工核对：" + num(grand, 4) + " 人天 × 1,500 元 = " + money(grand * 1500) + " 元；加 MR-02 批准的 QA2 返工 1 元精度差（精确值 1,550 元，按 1,551 元批准），等于 T21 V2.1 人工 440,208.50 元（原 367,500 + CR-01 20,375 + 赶工与返工 52,333.50）。")

doc.h2("3.3 剩余活动资源需求")
doc.p(f"状态日后剩余 {n_remaining} 项活动（含 CR-01 的 {n_cr} 项；另有甲方确认活动不计承建方人工）。按岗位汇总如下，逐活动的 WBS 编码、名称、基础人天、赶工与返工追加、所需人数和起止日期见 T39 附《D 活动资源估算》第四章。")
rows = []
for r in ["PM", "BA", "B1", "B2", "FE", "AI", "QA", "QA2"]:
    lst = win[r]
    need_sup = len([a for a in lst if a["required_supplement_people"]])
    rem = sum(a["remaining_expected_persondays"] for a in lst)
    f, l = first_last(r)
    rows.append([ROLE_NAME[r], str(len(lst)), str(need_sup), num(rem, 2), f"{f} 至 {l}", "1 人" + (" + 同岗补人 1 人" if need_sup else "")])
doc.table(("表 3-2", "剩余活动资源需求（按岗位）"), ["岗位", "活动数", "需补人活动", "剩余期望人天", "首末活动日期", "执行定员"], rows, widths=[2.6, 1, 1.2, 1.4, 3, 2.4], align="lcccll")
doc.p("需补人活动共 35 项，与 T35 的 35 项赶工活动一一对应：前端 17 项、后端（二）10 项、技术负责人 8 项。三类补人各自的活动在时间上不重叠，因此每类只需 1 名补充工程师，在相邻活动之间复用。")

doc.h2("3.4 非人力资源")
doc.table(("表 3-3", "非人力资源需求"), ["资源", "数量与时间", "费用来源", "负责人"], [
    ["测试实例", "现有 2 个；4 月 14 日前划出 1 个作回归专用环境，供 QA2 使用至 5 月 10 日", "原云服务预算，不增加费用（T35 附 4-1）", "技术负责人"],
    ["测试账号", "财务人员、初审员、主管复核员、管理员四类；缺陷库读写、代码仓库只读", "无", "技术负责人"],
    ["云服务器、数据库、存储备份与监控", "按月使用至 2027-06-11", "原其他直接费用 30,000 元；6 月部分在原额度内控制，超额另行报批（T21）", "后端（二）"],
    ["OCR、大模型 API", "2027-01 至 05 按量，设调用上限", "原其他直接费用", "AI 算法"],
    ["补充人员工位与开发环境", "3 名补充工程师入场当日开通代码仓库、开发分支和测试数据只读权限", "承建方现有设备，不计入项目", "技术负责人"],
], widths=[2.6, 4, 3.4, 1.5])

doc.h1("四、资源直方图")
doc.p(f"图 4-1 按月份叠加 11 类资源的月平均等效全职人数。全周期峰值在 {peak_month}，当月期望投入 {month_total_pd[peak_month]:.2f} 人天、约 {month_total_pm[peak_month]:.2f} 个等效全职人员，主要来自开发赶工：主岗和三类补人同时在岗。4 月以测试为主，5 月以 UAT、上线和培训为主，6 月只剩交付与收尾。")
doc.image(fig1, 16, ("图 4-1", "资源直方图（岗位 × 月份，月平均等效全职人数）"))
rows = []
for r in ROLE_ORDER:
    rows.append([ROLE_NAME[r]] + [num(mpm[r][m], 2) for m in months] + [num(exec_total[r], 2)])
rows.append(["月合计（人月）"] + [num(month_total_pm[m], 2) for m in months] + [num(grand, 2)])
rows.append(["月合计（人天）"] + [num(month_total_pd[m], 2) for m in months] + [""])
rows.append(["当月工作日"] + [str(md[m]) for m in months] + [""])
doc.table(("表 4-1", "岗位 × 月份投入（人月；末列为全周期人天）"), ["资源"] + month_label + ["人天合计"], rows, widths=[2.8] + [1] * 7 + [1.2], font=8, align="l" + "r" * 8, bold_rows=(len(rows) - 2, len(rows) - 1))
doc.p("图 4-2 对比原基准和更新基准的月度人天。更新后 3 月投入比原基准多约 " + f"{month_total_pd['2027-03'] - 55.54:.0f}" + " 人天，这是赶工与 CR-01 开发增量集中的结果；1、2 月低于原基准，反映状态日前后端（二）关键链延误和 OCR 返工（R06、R01），原计划在这两个月完成的工作顺延到 3 月以后。")
doc.image(fig2, 16, ("图 4-2", "原基准与更新基准月度人天对比"))
doc.p("负荷检查：状态日后各主岗的单日峰值负荷不超过 1.003 个全职人员（超出部分只来自工期保留两位小数的舍入），三类补人峰值约 0.83，QA2 为 1.0（T39 附第五章）。不存在需要另行加人或调整排程的资源过载。")
doc.table(("表 4-2", "状态日后单日峰值负荷（等效全职人数）"), ["资源", "峰值", "资源", "峰值"], [
    [ROLE_NAME["PM"], num(peaks["PM"], 3), ROLE_NAME["QA"], num(peaks["QA"], 3)],
    [ROLE_NAME["BA"], num(peaks["BA"], 3), ROLE_NAME["QA2"], num(peaks["QA2"], 3)],
    [ROLE_NAME["B1"], num(peaks["B1"], 3), ROLE_NAME["B1_POOL"], num(peaks["B1_POOL"], 3)],
    [ROLE_NAME["B2"], num(peaks["B2"], 3), ROLE_NAME["B2_POOL"], num(peaks["B2_POOL"], 3)],
    [ROLE_NAME["FE"], num(peaks["FE"], 3), ROLE_NAME["FE_POOL"], num(peaks["FE_POOL"], 3)],
    [ROLE_NAME["AI"], num(peaks["AI"], 3), "", ""],
], widths=[3, 1.2, 3, 1.2], align="lrlr")

doc.h1("五、资源获取")
doc.p("按平衡矩阵的职权划分（T06 3.3）：项目经理提出岗位、人数和到岗日，职能部门经理指派具体人员。原 7 个岗位继续由各职能部门派出；组合 1 新增的 4 名人员由项目经理于 2026-11-29 向研发部和测试与质量部提出，模拟生效日 2027-02-22。")
f_fe, l_fe = first_last("FE_POOL")
f_b2, l_b2 = first_last("B2_POOL")
f_b1, l_b1 = first_last("B1_POOL")
f_q2, l_q2 = first_last("QA2")
doc.table(("表 5-1", "新增资源获取计划"), ["资源", "来源与指派", "入场日", "离场日", "计划人天", "工作内容"], [
    [ROLE_NAME["FE_POOL"], "研发部前端组指派 1 名", "2027-02-22", l_fe, num(remain_pd("FE_POOL"), 2), "与前端主岗并行完成 17 项界面联调赶工（含 CR01-04）"],
    [ROLE_NAME["B2_POOL"], "研发部后端组指派 1 名", "2027-02-22", l_b2, num(remain_pd("B2_POOL"), 2), "与后端（二）并行完成 10 项赶工（含 CR01-02、6.1.1、6.1.2、6.3.1）；4 月无任务，回部门待命"],
    [ROLE_NAME["B1_POOL"], "研发部后端组指派 1 名，熟悉对账规则引擎", f_b1, l_b1, num(remain_pd("B1_POOL"), 2), "与技术负责人并行完成 8 项赶工（4.3.x、4.4.x、CR01-03、7.2.1）"],
    ["借调测试 QA2", "测试与质量部借调 1 名（T35 附 4-1 已确认）", f_q2, "2027-05-10（MS4）", num(remain_pd("QA2"), 2), "5.3.1-A 功能与缺陷回归，按 28 / 19 / 7 分批"],
], widths=[2.3, 2.6, 1.5, 1.6, 1.1, 4], font=8.5)
doc.p("说明：补充工程师的首个赶工活动分别从 " + f"{f_fe}、{f_b2}、{f_b1}" + " 开始，入场日比首个活动提前或同日，留出半天交接。新增人员的人工已含在 T35 赶工追加 50,782.50 元和 QA2 返工 1,551 元中，由 MR-02 批准，不另增预算。")
doc.p("获取规则：")
doc.items([
    "项目经理在入场日前 5 个工作日向部门经理确认人员姓名和技能；技能要求为同岗位、熟悉本项目技术栈（后端补充工程师（一）须熟悉规则引擎）。",
    "到岗延误 1 个工作日，项目经理当天与部门经理协调替补；延误超过 3 个工作日，报项目发起人（T20 第六章、MR-02 第五节）。QA2 晚到 3 个工作日，项目结束将推迟到 2027-06-14（T35 附 4-1）。",
    "部门经理需要提前调回人员时，须与项目经理协商并提供同岗替补；协商无果上报承建方总经理（T06 第六节）。",
])

doc.h1("六、团队培养")
doc.h2("6.1 新增人员入场培训")
doc.p("赶工的主要风险是新人磨合导致效率下降（布鲁克斯定律）。为此入场培训压缩在半天内，由主岗带教，培训时间计入主岗所在活动的工期，不另计人天。")
doc.table(("表 6-1", "入场培训内容"), ["内容", "讲解人", "依据", "对象"], [
    ["项目目标、更新基准和本人负责的活动清单", "项目经理", "T35、T39 附", "全部新增人员"],
    ["编码规范、分支与合并规则、接口契约（code / message / data）", "技术负责人", "T24 12.2、3.3.1 设计", "3 名补充工程师"],
    ["CR-01 两级审核规则：初审、主管复核、退回重提、同账号不得复核", "需求分析师", "T30、SRS v2.1 FR-7", "3 名补充工程师、QA2"],
    ["测试数据与权限：只用虚构数据，回归专用环境，缺陷登记字段", "测试工程师", "T35 附第四、五章，T38 第四章", "QA2"],
    ["沟通机制：站会、周例会、预警与升级路径", "项目经理", "T05、T06", "全部新增人员"],
], widths=[5, 1.6, 2.6, 2.2])
doc.h2("6.2 团队建设")
doc.items([
    "按《团队性格评估》（T40）的 MBTI 与威尔逊社交风格结果安排结对：补充工程师与主岗结对时，兼顾沟通偏好，减少磨合时间。",
    "每个里程碑评审通过后，在周例会上点名表扬按期完成关键活动的成员，并记入项目绩效评价；本项目不设现金奖励预算。",
    "延期期间（2027-06-01 至 06-11）只保留交付与收尾工作，不安排新开发任务，避免成员疲劳。",
])

doc.h1("七、团队管理")
doc.h2("7.1 职责分配")
doc.p(f"工作包级 RACI 沿用《职责分工表》（T17）v1.0，不新增 A。核对结果：{n_remaining} 项剩余活动的执行岗位在 T17 对应工作包中均为 R，{raci_ok} / {n_remaining} 一致。新增人员在所属岗位的 R 之下工作，由该岗位主岗对其成果负责：")
doc.table(("表 7-1", "新增人员的职责归属"), ["新增资源", "挂靠的 RACI 岗位", "涉及工作包", "成果确认人"], [
    [ROLE_NAME["FE_POOL"], "前端开发（R）", "4.1.2–4.5.2 各 -F 活动、3.1.2 / 4.4.4（CR01-04）", "前端开发主岗；包的 A 为技术负责人"],
    [ROLE_NAME["B2_POOL"], "后端（二）（R）", "4.1.2、4.2.x、4.5.x、4.6.1、6.1.x、6.3.1", "后端（二）主岗；包的 A 为技术负责人"],
    [ROLE_NAME["B1_POOL"], "技术负责人（R）", "4.3.x、4.4.1、4.4.2、4.4.4、7.2.1", "技术负责人"],
    ["借调测试 QA2", "测试（R）", "5.3.1 功能与缺陷回归", "测试工程师（5.3.1 的 A）"],
], widths=[2.5, 2.2, 4.2, 3])
doc.h2("7.2 绩效评价与激励")
doc.items([
    "每周一例会核对每人上周计划人天、实际人天和完成活动，偏差超过 20% 的说明原因。",
    "项目经理在离场前 2 个工作日给新增人员出具书面评价，交其部门经理；原 7 个岗位在 1.4.1 管理收尾时统一评价（T05、T06 3.3）。",
    "评价维度：按期完成率、缺陷回归通过率、协作与沟通，三项各占三分之一，满分 100 分。",
])
doc.h2("7.3 冲突处理")
doc.p("沿用团队章程的三级处理：当事人沟通 → 项目经理 24 小时内协调 → 部门经理或项目发起人裁决。主岗与补充工程师对同一模块的实现意见不一致时，由技术负责人当天决定。")
doc.h2("7.4 资源释放计划")
rows = []
for r in ["AI", "FE", "FE_POOL", "QA2", "B2", "B2_POOL", "QA", "B1", "B1_POOL", "BA", "PM"]:
    f, l = first_last(r)
    after = "回职能部门" if r not in ("PM",) else "项目结束"
    if r == "QA2":
        l = "2027-05-10"
        after = "MS4 后回测试与质量部"
    rows.append([ROLE_NAME[r], f, l, after])
doc.table(("表 7-2", "状态日后资源释放"), ["资源", "剩余首个活动开始", "最后活动完成", "释放去向"], rows, widths=[3, 2.2, 2.2, 3.6], align="lccl")
doc.p("释放前须完成工作交接：代码已合并并通过评审，未关闭缺陷已转给主岗，文档已归档。离场后需要返工的，由主岗负责，不再调回新增人员。")

doc.h1("八、资源控制")
doc.table(("表 8-1", "资源监控与预警"), ["监控内容", "频率", "预警条件", "处理"], [
    ["新增人员到岗", "入场日当天", "未到岗", "项目经理当天协调；超过 3 个工作日报项目发起人"],
    ["岗位实际人天", "每周", "单岗位累计偏差超过计划 10%", "分析原因，必要时在同岗主岗与补人之间调剂"],
    ["关键路径活动资源", "每日站会", "关键活动主岗或补人缺勤 1 天", "当天由同岗另一人顶替；无法顶替时按 T24 第六章纠偏"],
    ["QA2 回归进度", "每周", "预测完成超过第 97.91 个工作日", "当日反馈项目经理和 D，由 D 拆分重排（T35 附第五章）"],
    ["人工成本", "每月", "累计人工超过 T22 当月基准 5%", "按 T24 第七章处理；动用管理储备须项目发起人批准"],
], widths=[2.4, 1.4, 3.4, 4.2])

doc.h1("九、一致性核对")
doc.table(("表 9-1", "与相关文档的核对"), ["核对项", "本计划", "对照文档", "结论"], [
    ["剩余活动的岗位", f"{n_remaining} 项活动的执行岗位", "T17 v1.0 对应工作包的 R", f"{raci_ok} / {n_remaining} 一致"],
    ["赶工补人活动", "35 项需补人", "T35 V1.1 赶工活动 35 项", "一致"],
    ["活动日期", "T39 附逐活动起止日期", "T15 / T16 V2.1、T35 更新基准", "一致，取自同一交接数据"],
    ["人天与人工", num(grand, 4) + " 人天 + 1 元精度差", "T21 V2.1 人工 440,208.50 元", "一致"],
    ["QA2", f"{f_q2} 入场，6.20 人天", "T35 附 4-1：4-15 入场，6.20 人天", "一致"],
    ["1.3.1 持续跟踪", "25 人天不追加", "T21 V2.1、T35 V1.1", "一致"],
    ["月度投入与资金", "岗位 × 月份人天", "T22 V2.2 WBS × 月份资金", "口径不同，不要求逐格相等；全周期人工总额一致"],
], widths=[2.2, 3, 3.6, 2.6])

doc.h1("十、待落实事项")
doc.table(None, ["事项", "责任人", "期限（模拟日期）"], [
    ["三名补充工程师的姓名与技能确认", "项目经理、研发部经理", "2027-02-22 前"],
    ["回归专用测试实例与四类测试账号", "技术负责人", "2027-04-14 前"],
    ["QA2 第三批回归工时与复用证据清单签认", "测试工程师（C）、D", "2027-04-15 前"],
    ["T40 性格评估结果用于结对安排", "项目经理", "T40 完成后"],
], widths=[5, 3, 3])

doc.save(OUT / "T39_资源管理计划.docx")
print("grand", grand, "peak", peak_month, month_total_pd[peak_month], "raci", raci_ok, n_remaining)
print({m: round(month_total_pd[m], 2) for m in months})
for r in ROLE_ORDER:
    if win[r]:
        print(r, first_last(r), round(remain_pd(r), 3))
