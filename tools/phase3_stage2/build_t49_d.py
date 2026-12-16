from pathlib import Path
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction
from io import BytesIO
import hashlib
import json
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.section import WD_SECTION_START, WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / 'docs/阶段三'
DATE = '2026-12-16'
CODE = 'T49附（成员D）'


def font(run, size=11, bold=False):
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '宋体')


def p(doc, text, size=11, bold=False):
    para = doc.add_paragraph()
    para.paragraph_format.space_after = Pt(5)
    para.paragraph_format.line_spacing = 1.08
    font(para.add_run(text), size, bold)
    return para


def h(doc, text):
    para = p(doc, text, 12, True)
    para.paragraph_format.keep_with_next = True
    para.paragraph_format.space_before = Pt(7)
    return para


def table(doc, headers, rows, widths, size=9.5):
    t = doc.add_table(rows=1, cols=len(headers))
    t.autofit = False
    for col, w in zip(t.columns, widths):
        col.width = Inches(w)
    for i, vals in enumerate([headers] + rows):
        row = t.rows[0] if i == 0 else t.add_row()
        row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
        if i == 0:
            row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
        for cell, val, w in zip(row.cells, vals, widths):
            cell.width = Inches(w)
            cell.vertical_alignment = 0
            tcpr = cell._tc.get_or_add_tcPr()
            borders = OxmlElement('w:tcBorders')
            for side in ['top', 'left', 'bottom', 'right']:
                el = OxmlElement('w:' + side)
                el.set(qn('w:val'), 'single')
                el.set(qn('w:sz'), '4')
                el.set(qn('w:color'), '000000')
                borders.append(el)
            tcpr.append(borders)
            para = cell.paragraphs[0]
            para.paragraph_format.space_before = Pt(2)
            para.paragraph_format.space_after = Pt(2)
            para.paragraph_format.line_spacing = 1.05
            para.paragraph_format.keep_with_next = i == 0
            font(para.add_run(str(val)), size, i == 0)
    return t


def yuan(cents):
    return f'{cents / 100:,.2f}'


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    source = json.loads((ROOT / 'docs/阶段二/D阶段1交接数据.json').read_text(encoding='utf-8'))
    daily = source['daily_pv']
    previous = next(x for x in daily if x['workday'] == 47)
    week = [x for x in daily if 48 <= x['workday'] <= 52]
    assert [x['date'] for x in week] == ['2027-02-15', '2027-02-16', '2027-02-17', '2027-02-18', '2027-02-19']
    assert previous['cumulative_pv_cents'] == 17688864
    assert week[-1]['cumulative_pv_cents'] == 19402344
    assert sum(x['pv_cents'] for x in week) == 1713480
    assert week[-1]['cumulative_pv_cents'] - previous['cumulative_pv_cents'] == 1713480
    cents = dict(PV=19402344, EV=15521875, AC=17850156, BAC=41737500, original_total_budget=45911250)
    cents['SV'] = cents['EV'] - cents['PV']
    cents['CV'] = cents['EV'] - cents['AC']
    assert cents['SV'] == -3880469 and cents['CV'] == -2328281
    cents['EAC'] = int(Fraction(cents['BAC']) * Fraction(23, 20))
    cents['ETC'] = cents['EAC'] - cents['AC']
    cents['VAC'] = cents['BAC'] - cents['EAC']
    assert cents['EAC'] == 47998125 and cents['ETC'] == 30147969 and cents['VAC'] == -6260625
    assert cents['EAC'] - cents['original_total_budget'] == 2086875
    assumed = Document(ROOT / 'docs/项目假设表.docx')
    atext = '\n'.join(c.text for t in assumed.tables for row in t.rows for c in row.cells)
    for v in ['194,023.44', '155,218.75', '178,501.56', '17,134.80', '2027-02-15', '2027-02-19']:
        assert v in atext
    baseline = {a['id']: a for a in source['baseline_activities']}
    actual = []
    actualdoc = Document(ROOT / 'docs/阶段二/T28附_状态日活动实际进度方案.docx')
    for t in actualdoc.tables:
        for row in t.rows:
            cells = [c.text for c in row.cells]
            if len(cells) == 11 and cells[0] in baseline:
                actual.append(cells)
    assert len(actual) == 38
    counts = {s: sum(c[6] == s for c in actual) for s in ['已完成', '进行中', '未开始']}
    assert counts == {'已完成': 28, '进行中': 2, '未开始': 8}
    completed_this_week = [c for c in actual if c[6] == '已完成' and c[5] in ['2/15','2/16','2/17','2/18','2/19']]
    assert not completed_this_week
    activity_ev = sum(Decimal(c[9].replace(',', '')) for c in actual)
    assert activity_ev == Decimal('120042.50')

    chartdoc = Document(ROOT / 'docs/阶段二/T28_跟踪甘特图.docx')
    assert len(chartdoc.inline_shapes) == 2
    images = []
    for i, shape in enumerate(chartdoc.inline_shapes):
        rid = shape._inline.xpath('.//a:blip')[0].get(qn('r:embed'))
        data = chartdoc.part.related_parts[rid].blob
        dest = OUT / f'T49附_T28跟踪甘特图_第{i+1}页.png'
        dest.write_bytes(data)
        images.append(dest)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11)
    sec.top_margin = sec.bottom_margin = Inches(.72)
    sec.left_margin = sec.right_margin = Inches(.8)
    for name in ['Normal', 'Title', 'Heading 1']:
        style = doc.styles[name]
        style.font.name = 'Times New Roman'
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '宋体')
    ft = sec.footer.paragraphs[0]
    ft.alignment = 2
    font(ft.add_run(CODE + '　V0.1　　第 '), 9)
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), 'PAGE')
    ft._p.append(fld)
    font(ft.add_run(' 页'), 9)
    p(doc, 'T49 周绩效报告数据交接', 18, True)
    p(doc, 'AI财务票据整理与异常对账智能体', 12, True)
    p(doc, 'T49附　V0.1　编制：邓皓天（成员 D）　编制日期：' + DATE)
    p(doc, '供成员 B 按 T46 第4节编制 T49，由项目经理审核发布。报告周期：2027-02-15至02-19（第48–52个工作日）；模拟报告日：2027-02-19。')
    table(doc, ['版本', '日期', '修订人', '主要变更'], [['V0.1', DATE, '邓皓天', '完成阶段2数据交接：累计指标、逐日PV、活动进展、风险与待决事项及T28原图。']], [.65,.9,1,4.35])
    h(doc, '一、报告截面与取数口径')
    p(doc, '本交接采用项目假设表v3.2 F1–F7、F12、F14及G1/G6/G7，数值为课程模拟设定。偏差相对原成本基准BAC 417,375.00元和原进度基准119个工作日计算。T19现行V0.5、T28 V2.5的重绘没有改变原排程。')
    p(doc, '报告日处理方案尚在报批：CR-01、MR-01、T35压缩方案、MR-02均按G7列“待批准”，模拟2027-02-22起生效。当前已存在的批准版文件用于核对申请测算，不能把批准结果、更新基准执行或最终验收写成02-19已发生事实。')
    h(doc, '二、本周PV与累计值核对（元）')
    table(doc, ['日期', '工作日', '当日PV', '累计PV'], [[x['date'],x['workday'],yuan(x['pv_cents']),yuan(x['cumulative_pv_cents'])] for x in [previous]+week], [1.55,.7,1.65,3])
    p(doc, '本周PV＝194,023.44－176,888.64＝17,134.80元，与5个工作日PV求和一致。02-05至02-13春节停工，周末及调休周末按项目日历不工作，故周初比较点为02-04（第47个工作日）。')
    table(doc, ['字段', '本周增量', '报告日累计', '填报规则'], [['PV','17,134.80','194,023.44','可由逐日计划精确取得'],['EV','未单独计量','155,218.75','只列累计；不按SPI反推周增量'],['AC','未单独计量','178,501.56','只列累计；不按CPI或人数反推']], [.65,1.3,1.5,3.45])
    p(doc, 'EV/AC周增量缺少02-04累计实绩及分日成本记录；T28的日期与状态日完成率不能恢复该截面。依据G6和T46第4/5节，采用“仅列累计”的完整填报方式，空缺不记为0。', 10)

    doc.add_page_break()
    h(doc, '三、可直接引用的累计绩效指标')
    table(doc, ['指标', '数值', '公式或解释'], [
        ['PV','194,023.44元','第52工作日逐日计划累计，含状态日'],
        ['EV','155,218.75元','采用假设表F4；整体进度SPI设定为0.80'],
        ['AC','178,501.56元','采用F5；实际成本比已完成工作的挣值高15%'],
        ['SV','−38,804.69元','EV－PV；为价值偏差，不能直接换算延期天数'],
        ['CV','−23,282.81元','EV－AC'],
        ['SPI','0.80','EV÷PV，显示2位小数'],
        ['CPI','0.8696（约0.87）','精确设定20/23；显示4位小数'],
        ['原BAC','417,375.00元','原成本基准；不含管理储备'],
        ['EAC','479,981.25元','BAC÷(20/23)，状态日原口径外推'],
        ['ETC','301,479.69元','EAC－AC'],
        ['VAC','−62,606.25元','BAC－EAC'],
        ['TCPI（原BAC）','1.0975（约1.10）','(BAC－EV)÷(BAC－AC)'],
        ['原总预算','459,112.50元','原成本基准＋原管理储备41,737.50元'],
        ['EAC超原总预算','20,868.75元','479,981.25－459,112.50'],
        ['工期外推EACt','148.75≈149工作日','119÷0.80，预计2027-07-13完成'],
    ], [1.35,1.7,3.85])
    p(doc, '判断：进度与成本均未达预期，每投入1元仅产生约0.87元挣值。EAC、ETC、VAC采用原范围和历史绩效外推，不含尚待批准的CR-01及赶工追加，不能与后续方案EAC相加。以上指标复核T29 V2.9；比率按原精确设定计算，金额四舍五入至分。')
    h(doc, '活动级EV的0.68元差异')
    p(doc, 'T28附38项活动EV合计120,042.50元，加支持工作16,369.97元和其他费用11,414.26元，再含5%储备后为155,218.07元；与F4相差0.68元，源于活动完成比例取整数。T49统一引用155,218.75元，不擅自改写假设表。')

    doc.add_page_break()
    h(doc, '四、报告周进展、障碍与下周建议')
    p(doc, '状态日81项网络活动：28项已完成、2项进行中、8项应开未开、43项尚未到原计划开始日；1.3.1持续支持工作另列。MS0、MS1、MS2已按原计划完成。上述是累计快照；按T28实际完成日期，本周未见整项活动新增完工记录，本周工作主要为续做及返工。')
    table(doc, ['活动/对象', '本周及截至02-19已核实记录', '责任岗位'], [
        ['4.1.3-S 台账导入服务','后端（二）02-15、16仍未返岗；02-17、18修复4.1.1-S联调缺陷，02-19续做导入；状态日完成68%，尚余32%。','后端（二）'],
        ['4.1.5-S 字段抽取校验','OCR自测关键字段约90%，低于Q-2的98%；返工中，状态日完成45%，尚余55%；没有周初完成率，不能声称本周新增45%。','AI算法'],
        ['4.1.1-S 上传存储服务','整项于01-27完成；02-17、18为联调缺陷修复，不能重复算作本周整项完工。','后端（二）'],
        ['未启动链条','4.1.2-S/F、4.1.3-F、6.1.1-A、4.2.1-S/F、4.1.5-F、4.2.2-S共8项应开未开。','相关开发岗位'],
    ], [1.6,4.25,1.05])
    p(doc, '顺利事项：前三个里程碑及需求、计划、设计和测试样本准备累计已完成，状态资料可追溯。未达预期事项：后端（二）关键链累计落后13工作日、OCR返工和接口等待，导致SPI 0.80、CPI约0.87。不能写“当前未超原总预算所以成本正常”。')
    h(doc, '下周（02-22至02-26）计划建议，待项目经理确认')
    table(doc, ['建议行动', '前提及验证'], [
        ['项目经理组织CR-01、储备、压缩与追加预算决策','先取得书面决定，再按批准版排程。不能以本附件代替批准或承诺所有阻塞项下周完工。'],
        ['后端（二）推进4.1.3-S余下工作，AI岗推进4.1.5-S返工','以剩余量、测试及原需求标准核验；OCR低置信度保留人工核对，不降低Q-2验收标准。'],
        ['D复核依赖、资源和费用，B据批准结果更新后续周报','后续活动按批准的CR-01设计与资源顺序推进，不能直接照搬未压缩的旧预测日期。'],
    ], [2.6,4.3])

    doc.add_page_break()
    h(doc, '五、风险、变更及需决策事项（02-19截面）')
    table(doc, ['对象', '本周状态与建议', '责任/审批'], [
        ['R01 OCR质量','已发生：返工且关键字段约90%，低于98%。持续记录修复和复测；不能按未来测试结果填“已解决”。','AI岗处理；测试验证；项目经理跟踪'],
        ['R06 人员与交接','已发生：累计缺勤6工作日和联调返工影响关键链；主岗/替补安排需落实。','项目经理协调；D复核排程'],
        ['CR-01 两级审核','待批准。增量测算13.5833人天、人工20,375元，应急1,018.75元；合计21,393.75元。','项目经理与甲方书面审批'],
        ['MR-01 管理储备申请','待批准。原应急19,875元已用完；超出部分3,407.81元拟转入成本基准。原管理储备41,737.50元，批准后才形成余额38,329.69元。','项目发起人'],
        ['T35 压缩及MR-02','待批准。候选组合1预计127工作日、06-11结束，较原窗口延期8工作日；赶工和测试追加52,333.50元。','项目发起人批准进度；甲方批准预算'],
    ], [1.35,4.25,1.3])
    p(doc, '待批方案资金影响供决策引用：MR-01后基准420,782.81＋CR-01含应急21,393.75＋赶工与测试52,333.50＝494,510.06元；拟恢复10%管理储备49,451.01元，拟总预算543,961.07元，申请追加84,848.57元。以上是申请方案，报告日不能替代原BAC，也不能表述为已批准余额。', 10)
    h(doc, '六、B填报T46周报字段的对应位置')
    table(doc, ['T46字段', '本交接位置/使用方式'], [
        ['日期与周期','首页：课程编制日12-16、模拟报告日02-19、报告周及工作日序号。'],
        ['本期完成与下期计划；顺利/未达预期','第四节；将累计快照、已记录周内动作和待确认的下周建议分别表述。'],
        ['绩效指标','第二、三节及配套JSON；EV/AC周增量为null并注明只列累计。'],
        ['问题、建议与变更','第五节；CR/MR/基准申请统一“待批准”，不提前引用02-22后的结论。'],
        ['图表与依据','附图1、2为当前T28 V2.5内嵌原图，另交同字节PNG；截图不替代审批记录。'],
    ], [2.05,4.85])
    p(doc, '依据：项目假设表v3.2 F1–F7/F12/F14/G1/G6/G7；T46 V1.0第4/5节；T28 V2.5及其状态日活动附表v1.0；T29 V2.9；D阶段1交接JSON逐日PV。T35 V1.5、MR-01/MR-02及D阶段2交接JSON仅用于核对待批方案的测算值。')
    p(doc, '成员D交接内容已齐备；成员B据此形成T49正式周报，项目经理审核发布。T48由C主笔、B补商务，T50由项目经理统稿；本交接不代写这两项。', 10)

    sec = doc.add_section(WD_SECTION_START.NEW_PAGE)
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width = Inches(16.54)
    sec.page_height = Inches(11.69)
    sec.top_margin = sec.bottom_margin = Inches(.4)
    sec.left_margin = sec.right_margin = Inches(.65)
    for i, image in enumerate(images):
        if i:
            doc.add_page_break()
        h(doc, f'附图{i+1}　T28 V2.5状态日跟踪甘特图原图（第{i+1}/2页）')
        p(doc, '从现行T28文档内提取，未改绘、未改实际进度；状态日2027-02-19。', 10)
        doc.add_picture(str(image), width=Inches(13.6))
    dest = OUT / 'T49附_进度与成本数据_成员D.docx'
    doc.save(dest)

    inputs = ['docs/项目假设表.docx','docs/阶段三/T46_沟通管理计划.docx','docs/阶段二/T28_跟踪甘特图.docx','docs/阶段二/T28附_状态日活动实际进度方案.docx','docs/T29_挣值分析.docx','docs/阶段二/D阶段1交接数据.json','docs/阶段二/D阶段2交接数据.json']
    payload = dict(
        version='V0.1', compiled_date=DATE, compiler='邓皓天（成员D）', recipient='成员B',
        reporting_period=dict(start='2027-02-15',end='2027-02-19',workdays=[48,49,50,51,52],status_date='2027-02-19',previous_workday='2027-02-04'),
        baseline=dict(BAC_cents=41737500,total_budget_cents=45911250,workdays=119),
        cumulative_metrics_cents=cents,
        ratios=dict(SPI='0.80',CPI_exact='20/23',CPI_display='0.8696',TCPI_BAC_display='1.0975'),
        duration_forecast=dict(exact_workdays='148.75',rounded_workdays=149,finish='2027-07-13'),
        week=dict(PV_cents=1713480,EV_cents=None,AC_cents=None,missing_reason='无周初累计EV/AC及分日成本记录，依据G6和T46只列状态日累计值',daily_pv=week),
        prior_cumulative_pv_cents=17688864,activity_counts=counts,not_yet_due=43,completed_this_week=[],
        in_progress=[dict(id=c[0],percent=c[7],note=c[10]) for c in actual if c[6]=='进行中'],
        approval_status_at_report_date={k:'待批准' for k in ['CR-01','MR-01','T35组合1','MR-02']},
        proposed_plan=dict(cost_baseline_cents=49451006,management_reserve_cents=4945101,total_budget_cents=54396107,additional_budget_cents=8484857,finish='2027-06-11',workdays=127,effective_after_approval='2027-02-22'),
        image_files=[str(x.relative_to(ROOT)) for x in images],
        source_sha256={x:hashlib.sha256((ROOT/x).read_bytes()).hexdigest() for x in inputs},
        monetary_unit='integer cents; display yuan',
    )
    (OUT/'T49附_绩效数据_成员D.json').write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
    print(dest)
    print('PASS: daily PV, official EVM, 38 activity statuses, integer-cent arithmetic and report-date approval cutoff.')


if __name__ == '__main__':
    main()
