# -*- coding: utf-8 -*-
"""
tests/test_mlc.py
--------------------
【2026-12 新增】MLC 稽核项：用用户提供的《财辅数据稽核模版1201.xlsx》
（里面同时有 "MLC"、"POC"、"Summary" 三个 sheet）+ 辅助系统导出的
《MLC稽核1201.csv》验证端到端流程。

MLC 跟 POC 结构、业务逻辑几乎一模一样（同一个模板里的另一个 sheet，
财辅数据在左、辅助系统数据写在右），区别只是：
  - 组合锚点字段不同：POC 是 WBS+PO NO.+completedtotal+加成率，MLC 是
    WBS+加成率+Contract No.+Income Amount+Cost Amount（POC 的单一金额
    字段 completedtotal，MLC 拆成了 Income Amount / Cost Amount 两个）。
  - 列的位置不同：MLC 财辅侧是 A-I（9列），辅助侧是 K-S（9列，I 和 J
    之间留白）；POC 是 A-H / J-Q。

这里顺带也验证了 core/poc.resolve_poc_detail_sheet() 认得新模板里固定
叫 "POC" 的 sheet（不再是"月度POC稽核-YYYY-MM"这种按月命名），以及
sample_data/月度POC稽核-2026-10.xlsx 这份旧样例文件（按月命名）依旧能
正常解析——新旧两种命名方式都要能用。
"""
from __future__ import annotations

import pathlib
import sys

import openpyxl
import pandas as pd
import pytest

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))

from core.audit_engine import run_audit_item  # noqa: E402
from core.config import load_audit_items  # noqa: E402
from core.loaders import detect_item_for_file, read_detail_sap_side, standardize_aux_columns  # noqa: E402
from core.poc import prepare_mlc_frames, resolve_poc_detail_sheet  # noqa: E402
from core.report_writer import find_summary_row, write_all  # noqa: E402

ROOT = pathlib.Path(__file__).resolve().parent.parent
TEMPLATE = ROOT / "sample_data" / "财辅数据稽核模版1201.xlsx"
AUX_CSV = ROOT / "sample_data" / "MLC稽核1201.csv"
CONFIG_PATH = ROOT / "config" / "audit_items.yaml"


def _items_by_id():
    return {it.id: it for it in load_audit_items(CONFIG_PATH)}


def _load_finance_data():
    item = _items_by_id()["mlc"]
    return item, read_detail_sap_side(str(TEMPLATE), item)


def _load_aux_data(item):
    raw = pd.read_csv(AUX_CSV, encoding="utf-8-sig", dtype=str)
    return standardize_aux_columns(raw, item.aux_source.column_map)


def test_mlc_sample_is_5_unique_rows_with_composite_anchor():
    item, finance = _load_finance_data()
    assert len(finance) == 5
    assert item.key_fields == ["WBS", "加成率", "Contract No.", "Income Amount", "Cost Amount"]
    assert finance.duplicated(subset=["Contract No."]).sum() == 0


def test_mlc_end_to_end_matches_reference_template():
    """CSV 跟模板里 MLC sheet 左侧的财辅数据是同一批数据（手工核对过，
    数字对得上），走一遍完整流程应该全部一致、没有缺失、没有差异。"""
    item, finance = _load_finance_data()
    aux = _load_aux_data(item)

    finance_prepared, aux_prepared = prepare_mlc_frames(finance, aux)
    result = run_audit_item(item, finance_prepared, aux_prepared)

    assert result.match.sap_count == 5
    assert result.match.aux_count == 5
    assert result.match.matched_count == 5
    assert result.match.sap_only_keys == []
    assert result.match.aux_only_keys == []
    assert result.all_consistent is True
    assert result.mismatch_keys == []

    by_name = {r.field_name: r for r in result.field_results}
    assert by_name["Income Amount"].sap_value == pytest.approx(2704978.34, abs=0.01)
    assert by_name["Income Amount"].aux_value == pytest.approx(2704978.34, abs=0.01)
    assert by_name["Cost Amount"].sap_value == pytest.approx(2273091.03, abs=0.01)
    assert by_name["Cost Amount"].aux_value == pytest.approx(2273091.03, abs=0.01)


def test_mlc_row_level_status_difference_is_not_hidden_by_equal_counts():
    item, finance = _load_finance_data()
    aux = _load_aux_data(item)
    aux.loc[aux.index[0], "收入报账状态"] = "FINISH"

    finance_prepared, aux_prepared = prepare_mlc_frames(finance, aux)
    result = run_audit_item(item, finance_prepared, aux_prepared)

    assert result.match.matched_count == 5
    assert len(result.mismatch_keys) == 1
    assert result.all_consistent is False


def test_mlc_duplicate_anchor_raises_clear_error():
    item, finance = _load_finance_data()
    duplicated = pd.concat([finance, finance.iloc[[0]]], ignore_index=True)
    with pytest.raises(ValueError, match="不唯一"):
        prepare_mlc_frames(duplicated, finance.copy())


def test_mlc_missing_anchor_field_raises_clear_error():
    item, finance = _load_finance_data()
    missing = finance.copy()
    missing.loc[missing.index[0], "WBS"] = None
    with pytest.raises(ValueError, match="缺少匹配锚点"):
        prepare_mlc_frames(missing, finance.copy())


def test_detect_item_for_file_recognizes_mlc_aux_csv():
    item = _items_by_id()["mlc"]
    raw = pd.read_csv(AUX_CSV, encoding="utf-8-sig", dtype=str)
    detected, score = detect_item_for_file(raw, [item], filename="MLC稽核1201.csv")
    assert detected is not None and detected.id == "mlc"
    assert score == len(item.aux_source.match_columns)


def test_write_all_fills_mlc_detail_and_summary_sheets():
    item, finance = _load_finance_data()
    aux = _load_aux_data(item)
    finance_prepared, aux_prepared = prepare_mlc_frames(finance, aux)
    result = run_audit_item(item, finance_prepared, aux_prepared)

    wb = openpyxl.load_workbook(TEMPLATE)
    write_all(wb, {item.id: result})

    ws = wb[item.detail_sheet]
    # K 列（辅助系统 WBS）应该被写满，第一行数字跟财辅侧一致
    assert ws.cell(row=2, column=11).value == "25PTO10002001"  # K列
    assert ws.cell(row=2, column=14).value == pytest.approx(498706.99, abs=0.01)  # N列 Income Amount

    ws_sum = wb["Summary"]
    # Summary 里"MLC"那个块（C列是合并单元格，跨好几行），"Income Amount"
    # 那一行：E列财辅、F列辅助系统——用跟生产代码一样的 find_summary_row()
    # 去定位，而不是逐行裸读 C 列（C 列是合并单元格，裸读会漏掉被合并
    # "吃掉"的那些行）。
    row = find_summary_row(ws_sum, scope_col="C", label_col="D", scope_text="MLC", label_text="Income Amount")
    assert row is not None, "Summary 里应该能找到 MLC 的 Income Amount 这一行"
    assert ws_sum.cell(row, 5).value == pytest.approx(2704978.34, abs=0.01)
    assert ws_sum.cell(row, 6).value == pytest.approx(2704978.34, abs=0.01)
    assert ws_sum.cell(row, 7).value == "一致"


# ----------------------------------------------------------------------------
# resolve_poc_detail_sheet()：新模板固定叫 "POC"、旧模板按月命名，两种都要
# 能正确解析
# ----------------------------------------------------------------------------

def test_resolve_poc_detail_sheet_recognizes_new_fixed_name():
    wb = openpyxl.load_workbook(TEMPLATE, read_only=True)
    try:
        assert resolve_poc_detail_sheet(wb.sheetnames, "财辅数据稽核模版1201.xlsx") == "POC"
    finally:
        wb.close()


def test_resolve_poc_detail_sheet_still_recognizes_old_dated_name():
    old_template = ROOT / "sample_data" / "月度POC稽核-2026-10.xlsx"
    wb = openpyxl.load_workbook(old_template, read_only=True)
    try:
        assert resolve_poc_detail_sheet(wb.sheetnames, "月度POC稽核-2026-10.xlsx") == "月度POC稽核-2026-10"
    finally:
        wb.close()


def test_resolve_poc_detail_sheet_errors_when_both_naming_styles_present():
    with pytest.raises(ValueError, match="同时找到了固定的"):
        resolve_poc_detail_sheet(["POC", "月度POC稽核-2026-10", "Summary"])
