# -*- coding: utf-8 -*-
"""
tests/test_column_aliases.py
-------------------------------
【2026-11 新增】验证 core.loaders.standardize_aux_columns() 的"别名"支持：
用户反馈"资本主项目"/"成本主项目"实际导出的辅助数据表头是 itemcode/
itemname/investsum（跟"资本子项目"/"成本子项目"的 projcode/projname 不是
一回事——主项目层级用 item 前缀，子项目层级用 proj 前缀），column_map 现在
给"主项目"/"描述"这两个字段各配了两个候选列名（itemcode 和 projcode 都
认），覆盖四类场景：
  1. 只出现新别名（itemcode/itemname）：用它。
  2. 只出现旧别名（projcode/projname，向后兼容老样例数据）：用它。
  3. 两个别名同时出现：报错，不瞎猜。
  4. 两个都不出现：报错，提示缺少哪个字段、候选列名有哪些。
再加上 detect_item_for_file() 用真实的 itemcode 表头也能准确识别到
"资本主项目"/"成本主项目"（而不会因为换了个列名就识别不出来）。
"""
from __future__ import annotations

import pathlib
import sys

import pandas as pd
import pytest

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))

from core.config import load_audit_items  # noqa: E402
from core.loaders import detect_item_for_file, standardize_aux_columns  # noqa: E402

ROOT = pathlib.Path(__file__).resolve().parent.parent
CONFIG_PATH = ROOT / "config" / "audit_items.yaml"


def _items_by_id():
    return {it.id: it for it in load_audit_items(CONFIG_PATH)}


def test_standardize_aux_columns_accepts_new_alias_itemcode():
    item = _items_by_id()["capital_main_project"]
    raw = pd.DataFrame({"itemcode": ["26VIS0007"], "itemname": ["F&T 项目"], "investsum": [1001300]})
    out = standardize_aux_columns(raw, item.aux_source.column_map)
    assert list(out.columns) == ["主项目", "描述", "总预算"] or set(out.columns) == {"主项目", "描述", "总预算"}
    assert out.loc[0, "主项目"] == "26VIS0007"
    assert out.loc[0, "描述"] == "F&T 项目"
    assert out.loc[0, "总预算"] == 1001300


def test_standardize_aux_columns_still_accepts_old_alias_projcode():
    """向后兼容：老样例数据（sample_data/资本主项稽核1019.csv 这类）还是
    projcode/projname，不应该因为新增了 itemcode 别名就失效。"""
    item = _items_by_id()["capital_main_project"]
    raw = pd.DataFrame({"projcode": ["26VIS0007"], "projname": ["F&T 项目"], "investsum": [1001300]})
    out = standardize_aux_columns(raw, item.aux_source.column_map)
    assert out.loc[0, "主项目"] == "26VIS0007"
    assert out.loc[0, "描述"] == "F&T 项目"


def test_standardize_aux_columns_errors_when_both_aliases_present():
    item = _items_by_id()["capital_main_project"]
    raw = pd.DataFrame({
        "itemcode": ["26VIS0007"], "projcode": ["X"],
        "itemname": ["desc"], "investsum": [1],
    })
    with pytest.raises(ValueError, match="同时出现了好几个候选列名"):
        standardize_aux_columns(raw, item.aux_source.column_map)


def test_standardize_aux_columns_errors_when_field_missing_entirely():
    item = _items_by_id()["capital_main_project"]
    raw = pd.DataFrame({"itemname": ["desc"], "investsum": [1]})  # 缺 itemcode/projcode 两个别名
    with pytest.raises(ValueError, match="缺少字段「主项目」"):
        standardize_aux_columns(raw, item.aux_source.column_map)


def test_cost_main_project_also_accepts_itemcode_alias():
    item = _items_by_id()["cost_main_project"]
    raw = pd.DataFrame({"itemcode": ["26PTO10001"], "itemname": ["运维项目"], "investsum": [99969012]})
    out = standardize_aux_columns(raw, item.aux_source.column_map)
    assert out.loc[0, "主项目"] == "26PTO10001"


def test_capital_sub_project_unaffected_still_only_accepts_projcode():
    """资本子项目/成本子项目没有改别名配置，依旧只认 projcode/projname，
    确认这次改动没有误伤没有要求改的稽核项。"""
    item = _items_by_id()["capital_sub_project"]
    raw = pd.DataFrame({"projcode": ["22MIN00060266"], "projname": ["desc"], "investsum": [100]})
    out = standardize_aux_columns(raw, item.aux_source.column_map)
    assert out.loc[0, "子项目"] == "22MIN00060266"


def test_detect_item_for_file_recognizes_new_itemcode_headers():
    """用真实反馈里说的新表头（itemcode/itemname/investsum）模拟一份
    "资本主项目"辅助数据文件，自动识别应该还是能准确选中它（表头重合度
    算分要把新别名也算进去，不能因为换了列名就识别失败）。"""
    items = list(_items_by_id().values())
    raw = pd.DataFrame({"itemcode": ["X"], "itemname": ["Y"], "investsum": [1]})
    detected, score = detect_item_for_file(raw, items, filename="资本主项稽核1125.csv")
    assert detected is not None and detected.id == "capital_main_project"
    assert score == 3
