# -*- coding: utf-8 -*-
"""
tests/test_header_direction.py
--------------------------------
【2026-11 新增】验证 core.loaders.resolve_sap_aux_columns() 以及它在
write_detail_sheet / write_summary_sheet / _read_detail_one_side 里的接入：

用户反馈的真实场景：《数据稽核模板》的 PS 表表头原本是 E="辅助数据"、
F="SAP数据"（跟 config/audit_items.yaml 配置的 aux_col="E"/sap_col="F"
一致），但最新一期模板改成了 E="SAP数据"、F="辅助数据"（左右反过来了，
表头文字却还是老老实实写清楚了是哪一侧）——以前的代码完全不看表头、只
认配置里的列字母，这种情况下会把 SAP 的汇总值写进标着"辅助数据"的列、
把辅助系统的汇总值写进标着"SAP数据"的列，稽核结果整个标反。

这里覆盖三类场景：
  1. 汇总表（PS/SAP Summary 这种）：表头顺序跟配置相反时，写入位置要
     跟着表头走，不能跟着配置走。
  2. 明细表：每个字段各自的表头如果写明了"SAP xxx"/"辅助 xxx"，哪怕顺序
     反了，读/写都要按字段各自的表头判断，不能假设全表统一。
  3. 向后兼容：老模板的表头就是纯字段名（没有"SAP"/"辅助"字样）时，
     完全不受影响，行为跟以前一模一样——这是最容易因为这次改动而意外
     破坏的地方，必须专门锁定。
"""
from __future__ import annotations

import pathlib
import sys

import openpyxl
import pandas as pd
import pytest

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))

from core.audit_engine import run_audit_item  # noqa: E402
from core.config import AuditItemConfig, AuxSourceConfig, FieldConfig, SummaryTargetConfig  # noqa: E402
from core.loaders import resolve_sap_aux_columns  # noqa: E402
from core.report_writer import write_all  # noqa: E402


def _make_item(**overrides):
    base = dict(
        id="demo_item",
        name="演示稽核项",
        description="",
        detail_sheet="明细",
        key_field="子项目",
        fields=[
            FieldConfig(name="子项目", sap_col="A", aux_col="E", summary_label="子项目编码", agg="count"),
            FieldConfig(name="总预算", sap_col="C", aux_col="G", summary_label="预算总金额", agg="sum", tolerance=0.01),
        ],
        aux_source=AuxSourceConfig(match_columns=["code", "budget"], column_map={"code": "子项目", "budget": "总预算"}),
        summary=SummaryTargetConfig(
            sheet="汇总", scope_col="A", label_col="B", aux_col="E", sap_col="F", result_col="G",
        ),
    )
    base.update(overrides)
    return AuditItemConfig(**base)


# ----------------------------------------------------------------------------
# 1. resolve_sap_aux_columns() 本身的单元测试
# ----------------------------------------------------------------------------

def test_resolve_sap_aux_columns_swaps_when_header_contradicts_config():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["序号", "稽核范围", "稽核项", "稽核内容", "SAP数据", "辅助数据", "结果"])
    # 配置以为 E=辅助、F=SAP，但表头明明白白写反了，应该按表头纠正过来
    actual_sap, actual_aux = resolve_sap_aux_columns(ws, configured_sap_col="F", configured_aux_col="E")
    assert actual_sap == "E", "表头 E 列写着'SAP数据'，应该识别成 SAP 实际所在列"
    assert actual_aux == "F", "表头 F 列写着'辅助数据'，应该识别成辅助数据实际所在列"


def test_resolve_sap_aux_columns_keeps_config_when_header_matches():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["序号", "稽核范围", "稽核项", "稽核内容", "辅助数据", "SAP数据", "结果"])
    actual_sap, actual_aux = resolve_sap_aux_columns(ws, configured_sap_col="F", configured_aux_col="E")
    assert (actual_sap, actual_aux) == ("F", "E"), "表头方向跟配置一致时不应该瞎改"


def test_resolve_sap_aux_columns_falls_back_to_config_when_header_is_plain():
    wb = openpyxl.Workbook()
    ws = wb.active
    # 老模板表头就是纯字段名，没有"SAP"/"辅助"字样——必须完全相信配置，
    # 不能因为看不懂表头就乱猜
    ws.append(["资本子项目", "描述", "总预算", None, "资本子项目", "描述", "总预算"])
    actual_sap, actual_aux = resolve_sap_aux_columns(ws, configured_sap_col="A", configured_aux_col="E")
    assert (actual_sap, actual_aux) == ("A", "E")


def test_resolve_sap_aux_columns_recognizes_mss_and_caifu_keywords():
    wb = openpyxl.Workbook()
    ws = wb.active
    # POC 稽核项用"财辅数据"称呼 SAP 侧，英文模板里也可能用 "MSS" 指代辅助侧
    ws.append(["辅助系统数据(MSS)", "财辅数据"])
    actual_sap, actual_aux = resolve_sap_aux_columns(ws, configured_sap_col="B", configured_aux_col="A")
    assert (actual_sap, actual_aux) == ("B", "A"), "表头本来就跟配置一致，不应该被误判成需要互换"

    ws2 = wb.create_sheet("sheet2")
    ws2.append(["财辅数据", "辅助系统数据(MSS)"])
    actual_sap, actual_aux = resolve_sap_aux_columns(ws2, configured_sap_col="B", configured_aux_col="A")
    assert (actual_sap, actual_aux) == ("A", "B"), "A列写着财辅(SAP)、B列写着MSS(辅助)，应该按表头互换"


# ----------------------------------------------------------------------------
# 2. 汇总表写入：表头顺序反了，aux/sap 汇总值不能写反
# ----------------------------------------------------------------------------

def test_write_summary_follows_header_direction_even_when_reversed_vs_config():
    """复现用户反馈的真实场景：PS 表头是 E='SAP数据'、F='辅助数据'（跟配置
    aux_col='E'/sap_col='F' 刚好相反），写回结果必须落在表头真正说的那一列，
    而不是配置假设的那一列。"""
    item = _make_item()

    wb = openpyxl.Workbook()
    ws_detail = wb.active
    ws_detail.title = "明细"
    ws_detail.append(["子项目", None, "总预算"])
    ws_detail.append(["X001", None, 100])
    ws_detail.append(["X002", None, 200])

    ws_sum = wb.create_sheet("汇总")
    # 表头顺序跟配置（aux_col=E/sap_col=F）相反：E 是 SAP，F 是辅助
    ws_sum.append(["稽核项", "稽核内容", None, None, "SAP数据", "辅助数据", "结果"])
    ws_sum.append(["演示稽核项", "子项目编码", None, None, None, None, None])
    ws_sum.append(["演示稽核项", "预算总金额", None, None, None, None, None])

    sap_df = pd.DataFrame({"子项目": ["X001", "X002"], "总预算": [100, 200]})
    aux_df = pd.DataFrame({"子项目": ["X001", "X002"], "总预算": [100, 200]})
    result = run_audit_item(item, sap_df, aux_df)

    write_all(wb, {item.id: result})

    # E 列（表头写着"SAP数据"）应该拿到 SAP 汇总值 2；F 列（表头写着
    # "辅助数据"）应该拿到辅助系统汇总值 2——不是反过来。
    assert ws_sum.cell(2, 5).value == 2, "E 列表头是 SAP数据，应该写入 SAP 侧汇总值"
    assert ws_sum.cell(2, 6).value == 2, "F 列表头是 辅助数据，应该写入辅助系统侧汇总值"
    assert ws_sum.cell(3, 5).value == 300
    assert ws_sum.cell(3, 6).value == 300
    assert ws_sum.cell(2, 7).value == "一致"


# ----------------------------------------------------------------------------
# 3. 明细表：每个字段各自按表头判断方向（哪怕字段之间方向不统一）
# ----------------------------------------------------------------------------

def test_detail_sheet_field_level_header_prefix_sap_and_aux_are_read_correctly():
    """对应用户反馈的"资本子项稽核"场景：左边表头写"SAP资本子项目"/"SAP
    描述"/"SAP总预算"，右边写"辅助资本子项目"/"辅助描述"/"辅助总预算"——
    这跟配置的左右顺序（sap_col 在左、aux_col 在右）本来就一致，字段识别
    不应该被"多了 SAP/辅助 前缀文字"干扰，该怎么读还怎么读。"""
    item = _make_item(fields=[
        FieldConfig(name="子项目", sap_col="A", aux_col="E", summary_label="子项目编码", agg="count"),
        FieldConfig(name="描述", sap_col="B", aux_col="F", summary_label="描述", agg="count"),
        FieldConfig(name="总预算", sap_col="C", aux_col="G", summary_label="预算总金额", agg="sum", tolerance=0.01),
    ])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["SAP资本子项目", "SAP描述", "SAP总预算", None,
               "辅助资本子项目", "辅助描述", "辅助总预算"])
    ws.append(["X001", "描述A", 100, None, "X001", "描述A", 100])

    from core.loaders import read_detail_sap_side
    import io
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    sap_df = read_detail_sap_side(buf, item)
    assert list(sap_df["子项目"]) == ["X001"]
    assert list(sap_df["描述"]) == ["描述A"]
    assert list(sap_df["总预算"]) == [100]


def test_detail_sheet_field_level_header_handles_reversed_order_per_field():
    """极端但要兜底的场景：同一张明细表里，有的字段 SAP 在左、有的字段
    反而是辅助在左——每个字段应该各自独立按自己的表头判断，不能"按第一个
    字段的方向整table套用"。"""
    item = _make_item(fields=[
        # "子项目"字段：正常，SAP在A(左)、辅助在E(右)
        FieldConfig(name="子项目", sap_col="A", aux_col="E", summary_label="子项目编码", agg="count"),
        # "总预算"字段：反常，配置里 sap_col=C/aux_col=G，但这张表表头写反了
        FieldConfig(name="总预算", sap_col="C", aux_col="G", summary_label="预算总金额", agg="sum", tolerance=0.01),
    ])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["SAP子项目", None, "辅助总预算", None, "辅助子项目", None, "SAP总预算"])
    ws.append(["X001", None, 999, None, "X001", None, 100])

    import io
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    from core.loaders import read_detail_sap_side, read_detail_aux_side
    sap_df = read_detail_sap_side(buf, item)
    buf.seek(0)
    aux_df = read_detail_aux_side(buf, item)

    assert list(sap_df["子项目"]) == ["X001"]
    assert list(sap_df["总预算"]) == [100], "C列表头写着'辅助总预算'，G列写着'SAP总预算'，SAP侧应该读G列"
    assert list(aux_df["子项目"]) == ["X001"]
    assert list(aux_df["总预算"]) == [999], "辅助侧应该读表头写着'辅助总预算'的C列"


def test_detail_sheet_without_sap_aux_header_prefix_is_unaffected():
    """向后兼容：老模板表头就是纯字段名（比如"资本子项目"/"描述"/"总预算"
    左右重复各一遍，没有"SAP"/"辅助"前缀），行为必须跟改动前完全一样。"""
    item = _make_item(fields=[
        FieldConfig(name="子项目", sap_col="A", aux_col="E", summary_label="子项目编码", agg="count"),
        FieldConfig(name="总预算", sap_col="C", aux_col="G", summary_label="预算总金额", agg="sum", tolerance=0.01),
    ])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["子项目", None, "总预算", None, "子项目", None, "总预算"])
    ws.append(["X001", None, 100, None, None, None, None])

    import io
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    from core.loaders import read_detail_sap_side
    sap_df = read_detail_sap_side(buf, item)
    assert list(sap_df["子项目"]) == ["X001"]
    assert list(sap_df["总预算"]) == [100]
