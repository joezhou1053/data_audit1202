# -*- coding: utf-8 -*-
"""POC 月度稽核：使用用户提供的 2026-10 工作簿验证端到端流程。"""
from __future__ import annotations

import pathlib
import sys

import openpyxl
import pandas as pd
import pytest

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))

from core.audit_engine import run_audit_item  # noqa: E402
from core.config import load_audit_items  # noqa: E402
from core.loaders import (  # noqa: E402
    detect_item_for_file, read_detail_sap_side, standardize_aux_columns
)
from core.poc import prepare_poc_frames, resolve_poc_detail_sheet  # noqa: E402
from core.report_writer import write_all  # noqa: E402

ROOT = pathlib.Path(__file__).resolve().parent.parent
POC_TEMPLATE = ROOT / "sample_data" / "月度POC稽核-2026-10.xlsx"
CONFIG_PATH = ROOT / "config" / "audit_items.yaml"


def _poc_item():
    return next(it for it in load_audit_items(CONFIG_PATH) if it.id == "poc")


def _load_finance_data(item):
    # POC 模板左侧 A:H 是财辅系统数据。
    # 【2026-12 更新】config/audit_items.yaml 里 poc 的 detail_sheet 默认值
    # 已经改成了新模板固定的 "POC"（app.py 实际运行时会用
    # core/poc.resolve_poc_detail_sheet() 动态算出真正该用的 sheet 名，
    # 覆盖掉这个默认值——见该函数和 config 里的注释）。这份样例文件
    # （sample_data/月度POC稽核-2026-10.xlsx）是旧模板按月命名的 sheet，
    # 这里手动模拟 app.py 的动态解析结果，把 item.detail_sheet 改成这份
    # 样例文件里实际的 sheet 名，不依赖 config 默认值跟哪份样例文件匹配。
    item.detail_sheet = "月度POC稽核-2026-10"
    return read_detail_sap_side(str(POC_TEMPLATE), item)


def test_poc_october_sample_is_354_unique_detail_rows():
    item = _poc_item()
    finance = _load_finance_data(item)
    # 本月样例 WBS 重复较多，必须把 PO、金额和加成率一起纳入组合锚点。
    assert len(finance) == 354
    assert finance["WBS"].nunique() == 175
    assert item.key_fields == ["WBS", "PO NO.", "completedtotal", "加成率"]
    assert finance.duplicated(subset=item.key_fields).sum() == 0

    finance, auxiliary = prepare_poc_frames(finance, finance.copy())
    result = run_audit_item(item, finance, auxiliary)

    assert result.match.sap_count == 354
    assert result.match.aux_count == 354
    assert result.match.matched_count == 354
    assert result.match.sap_only_keys == []
    assert result.match.aux_only_keys == []
    by_name = {r.field_name: r for r in result.field_results}
    assert by_name["completedtotal"].sap_value == pytest.approx(12500192.48, abs=0.01)
    assert by_name["completedtotal"].aux_value == pytest.approx(12500192.48, abs=0.01)
    assert result.all_consistent is True
    assert result.mismatch_keys == []


def test_poc_row_level_status_difference_is_not_hidden_by_equal_counts():
    item = _poc_item()
    finance = _load_finance_data(item)
    auxiliary = finance.copy()
    auxiliary.loc[auxiliary.index[0], "收入报账状态"] = "PROCESSING"

    finance, auxiliary = prepare_poc_frames(finance, auxiliary)
    result = run_audit_item(item, finance, auxiliary)

    assert result.match.matched_count == 354
    assert len(result.mismatch_keys) == 1
    # 报账状态的非空条数仍相等，但逐行内容不同，Summary 对应字段也必须判不一致。
    status_result = next(r for r in result.field_results if r.field_name == "收入报账状态")
    assert status_result.consistent is False
    assert result.all_consistent is False


def test_poc_amount_difference_is_detected_as_missing_and_extra_anchor():
    item = _poc_item()
    finance = _load_finance_data(item)
    auxiliary = finance.copy()
    auxiliary.loc[auxiliary.index[0], "completedtotal"] += 100.00

    finance, auxiliary = prepare_poc_frames(finance, auxiliary)
    result = run_audit_item(item, finance, auxiliary)

    assert result.match.matched_count == 353
    assert len(result.match.sap_only_keys) == 1
    assert len(result.match.aux_only_keys) == 1
    amount_result = next(r for r in result.field_results if r.field_name == "completedtotal")
    assert amount_result.consistent is False
    assert result.all_consistent is False



def test_poc_auxiliary_export_headers_are_detected_mapped_and_matched():
    item = _poc_item()
    finance = _load_finance_data(item)

    # 模拟用户提供的辅助系统真实导出列名（与财辅模板字段名不同）。
    raw_auxiliary = pd.DataFrame({
        "projcode": finance["WBS"],
        "addrate": finance["加成率"],
        "PO NO.": finance["PO NO."],
        "completedtotal": finance["completedtotal"],
        "rfpreferencenocost": finance["成本报账单号"],
        "rfpbillstatuscost": finance["成本报账状态"],
        "rfpreferencenorevenue": finance["收入报账单号"],
        "rfpbillstatusrevenue": finance["收入报账状态"],
    })

    items = [it for it in load_audit_items(CONFIG_PATH) if it.mode == "split"]
    detected, score = detect_item_for_file(
        raw_auxiliary, items, filename="辅助系统POC_2026-10.csv"
    )
    assert detected is not None
    assert detected.id == "poc"
    assert score == 8

    standardized = standardize_aux_columns(raw_auxiliary, item.aux_source.column_map)
    assert set(standardized.columns) == {fc.name for fc in item.fields}
    assert standardized.loc[0, "WBS"] == finance.loc[0, "WBS"]
    assert standardized.loc[0, "加成率"] == finance.loc[0, "加成率"]
    assert standardized.loc[0, "成本报账单号"] == finance.loc[0, "成本报账单号"]
    assert standardized.loc[0, "收入报账状态"] == finance.loc[0, "收入报账状态"]

    finance_prepared, auxiliary_prepared = prepare_poc_frames(finance, standardized)
    result = run_audit_item(item, finance_prepared, auxiliary_prepared)
    assert result.match.matched_count == 354
    assert result.all_consistent is True

def test_poc_monthly_sheet_resolver_uses_filename_and_rejects_ambiguity():
    sheets = ["Summary", "月度POC稽核-2026-10", "月度POC稽核-2026-11"]
    assert resolve_poc_detail_sheet(sheets, "月度POC稽核-2026-11.xlsx") == "月度POC稽核-2026-11"
    with pytest.raises(ValueError, match="多个 POC 月度明细 sheet"):
        resolve_poc_detail_sheet(sheets, "poc-workbook.xlsx")
    assert resolve_poc_detail_sheet(["Summary", "月度POC稽核-2026-12"]) == "月度POC稽核-2026-12"


def test_poc_rejects_duplicate_or_missing_match_anchor():
    item = _poc_item()
    finance = _load_finance_data(item)

    duplicated = pd.concat([finance, finance.iloc[[0]]], ignore_index=True)
    with pytest.raises(ValueError, match="不唯一"):
        prepare_poc_frames(duplicated, finance.copy())

    missing = finance.copy()
    missing["加成率"] = missing["加成率"].astype("object")
    missing.loc[missing.index[0], "加成率"] = "   "
    with pytest.raises(ValueError, match="缺少匹配锚点"):
        prepare_poc_frames(missing, finance.copy())


def test_poc_write_back_populates_auxiliary_system_side_and_summary():
    item = _poc_item()
    finance = _load_finance_data(item)
    auxiliary = finance.copy()
    auxiliary.loc[auxiliary.index[1], "成本报账状态"] = "PROCESSING"
    finance, auxiliary = prepare_poc_frames(finance, auxiliary)
    result = run_audit_item(item, finance, auxiliary)

    wb = openpyxl.load_workbook(POC_TEMPLATE)
    warnings = write_all(wb, {item.id: result})
    assert warnings == []

    ws = wb[item.detail_sheet]
    # 原始数据的组合锚点在明细表中唯一；财辅数据应写入右侧 J:Q。
    key = (finance.loc[finance.index[1], "WBS"],
           finance.loc[finance.index[1], "加成率"],
           finance.loc[finance.index[1], "PO NO."],
           round(float(finance.loc[finance.index[1], "completedtotal"]), 2))
    target_row = None
    for row in range(2, ws.max_row + 1):
        if (ws.cell(row, 1).value, str(ws.cell(row, 2).value), ws.cell(row, 3).value,
                round(float(ws.cell(row, 4).value), 2)) == (key[0], str(key[1]), key[2], key[3]):
            target_row = row
            break
    assert target_row is not None
    finance_row = finance.loc[finance.index[1]]
    auxiliary_row = auxiliary.loc[auxiliary.index[1]]
    # A:H 财辅数据保持不动；J:Q 写入对应的辅助系统数据。
    for col_idx, field in enumerate(item.fields, start=1):
        assert ws.cell(target_row, col_idx).value == finance_row[field.name]
        assert ws.cell(target_row, col_idx + 9).value == auxiliary_row[field.name]
    assert ws.cell(target_row, 17).value == "PROCESSING"  # Q: 辅助系统成本报账状态
    assert ws.cell(target_row, 18).value == "有差异"  # R: 差异标记

    summary = wb["Summary"]
    # Summary 结果：财辅系统数据写 E，辅助系统数据写 F，结论写 G。
    assert summary["E1"].value == "财辅数据"
    assert summary["F1"].value == "辅助系统数据"
    assert summary["E5"].value == pytest.approx(12500192.48, abs=0.01)
    assert summary["F5"].value == pytest.approx(12500192.48, abs=0.01)
    assert summary["G5"].value == "一致"


def test_poc_rate_is_part_of_match_anchor():
    item = _poc_item()
    finance = _load_finance_data(item)
    auxiliary = finance.copy()
    auxiliary.loc[auxiliary.index[0], "加成率"] = int(auxiliary.loc[auxiliary.index[0], "加成率"]) + 1

    finance, auxiliary = prepare_poc_frames(finance, auxiliary)
    result = run_audit_item(item, finance, auxiliary)

    # 即使 WBS、PO 和金额完全相同，加成率不同也必须拆成两条未匹配记录。
    assert result.match.matched_count == 353
    assert len(result.match.sap_only_keys) == 1
    assert len(result.match.aux_only_keys) == 1
    assert "｜" in result.match.sap_only_keys[0]


def test_poc_rate_normalization_treats_numeric_text_and_decimal_as_same_anchor():
    item = _poc_item()
    finance = _load_finance_data(item)
    auxiliary = finance.copy()
    auxiliary["加成率"] = auxiliary["加成率"].map(lambda v: f"{float(v):.1f}")

    finance, auxiliary = prepare_poc_frames(finance, auxiliary)
    result = run_audit_item(item, finance, auxiliary)

    assert result.match.matched_count == 354
    assert result.all_consistent is True


def test_poc_summary_values_use_finance_in_e_and_auxiliary_in_f():
    item = _poc_item()
    finance = _load_finance_data(item)
    auxiliary = finance.copy()
    auxiliary.loc[auxiliary.index[0], "completedtotal"] += 100.00

    finance, auxiliary = prepare_poc_frames(finance, auxiliary)
    result = run_audit_item(item, finance, auxiliary)

    wb = openpyxl.load_workbook(POC_TEMPLATE)
    warnings = write_all(wb, {item.id: result})
    assert warnings == []

    summary = wb["Summary"]
    # E 列始终汇总模板 A:H 的财辅系统数据，F 列汇总上传文件的辅助系统数据。
    assert summary["E1"].value == "财辅数据"
    assert summary["F1"].value == "辅助系统数据"
    assert summary["E5"].value == pytest.approx(12500192.48, abs=0.01)
    assert summary["F5"].value == pytest.approx(12500292.48, abs=0.01)
    assert summary["G5"].value == "不一致"
