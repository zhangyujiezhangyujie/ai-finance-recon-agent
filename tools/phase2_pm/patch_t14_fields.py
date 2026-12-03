"""T14 WBS 字典 v2.0：补齐 8 个条目的统一 17 字段。

1.3.1、1.3.2、4.1.4、4.3.2 补“变更影响”行，2.1.1、2.3.1 补“备注”行。
内容取自各条目原有描述、人力投入和备注，数字不变；版本号不变，修订表加行。
用法：python3 patch_t14_fields.py <docx>
"""
import copy
import sys

import docx


def set_cell_text(cell, text):
    paras = cell.paragraphs
    for extra in paras[1:]:
        extra._element.getparent().remove(extra._element)
    runs = paras[0].runs
    for extra in runs[1:]:
        extra._element.getparent().remove(extra._element)
    runs[0].text = text


def find_row(table, label):
    for row in table.rows:
        if row.cells[0].text.strip() == label:
            return row
    return None


def insert_row(table, before_label, after_label, label, text):
    if before_label is not None:
        anchor = find_row(table, before_label)
        new_tr = copy.deepcopy(anchor._tr)
        anchor._tr.addprevious(new_tr)
    else:
        anchor = find_row(table, after_label)
        new_tr = copy.deepcopy(anchor._tr)
        anchor._tr.addnext(new_tr)
    for row in table.rows:
        if row._tr is new_tr:
            set_cell_text(row.cells[0], label)
            set_cell_text(row.cells[1], text)
            return row
    return None


CHANGE_IMPACT = {
    "1.3.1": "CR-01 与组合 1 使跟踪期由原基准 2027-05-31 延至 2027-06-11（多 8 个工作日）；"
             "延期监控在原 25 人天、37,500.00 元内调剂，不追加（T21、T35）。"
             "状态日偏差已由本包触发 MR-01、MR-02 报批。",
    "1.3.2": "CR-01 按三级变更由本包登记、审批和发布，并带动三条基线换版："
             "范围基线 BL-2.0、进度基准 T35 V1.0、成本基准 494,510.06 元。"
             "CR-01 增量工作量计入 CR01-01～08，本包人天与 3,250.00 元直接人力成本不变。",
    "4.1.4": "CR-01 对本包无直接增量。状态日已全部完成；OCR 返工属于 4.1.5，本包保留历史成本。",
    "4.3.2": "CR-01 对本包无直接增量。工期按组合 1 批准的赶工排程，原 PERT 基础人工 8,000 元保持，"
             "赶工追加人工另由 T21/T22 列计。",
}

NEW_REMARK = {
    "4.1.4": "OCR 调用费用属于其他直接成本，由 T21 计入，不在本包直接人力成本内。",
    "4.3.2": "按 T35 附执行事项确认单，金额容差 0.01 元、高等级阈值 500 元已确认，相关待确认事项已关闭。"
             "FR-5-07 为建议实现，现批准组合 1 保留范围。日期容差、销售方相似规则见配套建议稿，"
             "待 C 复核及项目经理确认后由 C 回写 SRS。",
}


def main():
    path = sys.argv[1]
    d = docx.Document(path)
    for t in d.tables:
        if t.rows[0].cells[0].text.strip() != "字段":
            continue
        code = t.rows[1].cells[1].text.strip().split(" ")[0]
        has_impact = find_row(t, "变更影响") is not None
        has_remark = find_row(t, "备注") is not None
        if code in CHANGE_IMPACT and not has_impact:
            insert_row(t, "备注", None, "变更影响", CHANGE_IMPACT[code])
            if code in NEW_REMARK:
                set_cell_text(find_row(t, "备注").cells[1], NEW_REMARK[code])
        if not has_remark:
            insert_row(t, None, "变更影响", "备注", "无。")
    ver = d.tables[0]
    new_tr = copy.deepcopy(ver.rows[-1]._tr)
    ver.rows[-1]._tr.addnext(new_tr)
    row = ver.rows[-1]
    set_cell_text(row.cells[0], "v2.0")
    set_cell_text(row.cells[1], "2026-12-03")
    set_cell_text(row.cells[2], "补齐统一字段：1.3.1、1.3.2、4.1.4、4.3.2 补“变更影响”，2.1.1、2.3.1 补“备注”，"
                                "内容取自原条目，数字不变；版本号不变")
    set_cell_text(row.cells[3], "项目经理")
    d.save(path)


main()
