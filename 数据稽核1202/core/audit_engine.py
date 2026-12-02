# -*- coding: utf-8 -*-
"""
core/audit_engine.py
----------------------
整个工具的"大脑"：把 config（稽核项定义）+ matcher（匹配引擎）串起来，
针对一个稽核项，算出：
  1. 每个字段的汇总值（辅助系统 vs SAP，count 或 sum）、是否一致
  2. 哪些具体条目（行）两边金额/描述对不上，供人工排查

这一层完全不碰 Excel 读写（那是 report_writer.py 的事），也不碰 GUI
（那是 app.py 的事）——纯粹是"数据算出结果"的逻辑，这样以后哪怕 GUI 换掉
（比如从网页换成桌面程序），这部分代码完全不用动。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional

import pandas as pd

from .config import AuditItemConfig, FieldConfig
from .matcher import MatchResult, match_frames, mark_row_consistency, MATCH_BOTH


@dataclass
class FieldAggResult:
    """某一个字段的汇总比对结果，对应汇总表（PS 表 / SAP Summary 表……）里的一行
    （比如"预算总金额"那一行）。"""
    field_name: str      # 内部字段名，如 "总预算"
    summary_label: str    # 汇总表"稽核内容"/"Audit Fields" 列要匹配的文字
    aux_value: float      # 辅助系统侧汇总值 -> 写入汇总表对应列
    sap_value: float       # SAP 侧汇总值 -> 写入汇总表对应列（如果原本就有会跳过不覆盖）
    consistent: bool        # 两边是否一致 -> 决定结果列填"一致/YES"还是"不一致/NO"


@dataclass
class AuditResult:
    """一个稽核项的完整结果。"""
    item: AuditItemConfig
    match: MatchResult                 # 明细对齐结果（含每行数据）
    field_results: List[FieldAggResult]  # 各字段的汇总比对（对应 PS 表几行）
    detail_df: pd.DataFrame            # 标注了逐行一致性的明细表，用于高亮和预览

    @property
    def all_consistent(self) -> bool:
        return all(r.consistent for r in self.field_results)

    @property
    def mismatch_keys(self) -> List[str]:
        """highlight_field 对应的字段（可以是一个，也可以是好几个），逐行
        比对下"只要有任意一个不一致"的主键列表（用于高亮明细表）。
        主键是复合主键（好几个字段拼起来）的情况下，这里返回的是用 "｜" 连接
        起来的组合文字，跟 matcher.match_frames 里 sap_only_keys/aux_only_keys
        的展示方式保持一致。"""
        highlight_fields = self.item.highlight_fields
        if not highlight_fields:
            return []
        cols = [f"consistent_{f}" for f in highlight_fields if f"consistent_{f}" in self.detail_df.columns]
        if not cols:
            return []
        # 任意一个配置的字段不一致，这一行就算"有差异"（逐列取反再做"或"）
        mask = ~self.detail_df[cols].fillna(False).all(axis=1)
        key_fields = self.item.key_fields
        if len(key_fields) == 1:
            return self.detail_df.loc[mask, key_fields[0]].tolist()
        sub = self.detail_df.loc[mask, key_fields]
        # 不用 DataFrame.agg(axis=1) 拼字符串：这个写法在 sub 是空表（0行，
        # 也就是"完全没有差异"）的时候，pandas 会返回一个 DataFrame 而不是
        # 期望的 Series，后面调用 .tolist() 就会报错。用 itertuples 手动
        # 拼接可以避免这个坑，空表时自然返回空列表，不需要特殊判断。
        return ["｜".join(str(v) for v in row) for row in sub.itertuples(index=False)]


def _aggregate(series: pd.Series, method: str) -> float:
    """按配置的汇总方式（count/sum）算一个字段的汇总值。"""
    if method == "count":
        return int(series.notna().sum())
    elif method == "sum":
        return float(pd.to_numeric(series, errors="coerce").fillna(0).sum())
    else:
        raise ValueError(f"不支持的汇总方式：{method}（目前只支持 count / sum）")


def run_audit_item(
    item: AuditItemConfig,
    sap_df: pd.DataFrame,
    aux_df: pd.DataFrame,
) -> AuditResult:
    """
    执行一个稽核项的完整计算。

    参数：
      item   : 这个稽核项的配置（来自 audit_items.yaml）
      sap_df : SAP 侧数据，列名必须已经是 item.fields 里配置的 name
               （比如"子项目"/"描述"/"总预算"），即 loaders.read_sap_sheet
               或者从模板明细表直接读出来的那种
      aux_df : 辅助系统侧数据，列名同样必须已经 standardize 成内部字段名
               （loaders.standardize_aux_columns 的输出）

    返回：AuditResult，里面既有"汇总层面"的一致性结论（给 PS 表用），
          也有"逐行层面"的明细标注（给高亮、给人工排查用）。
    """
    match = match_frames(sap_df, aux_df, item.key_field)
    detail_df = mark_row_consistency(match.merged, item.fields)

    field_results: List[FieldAggResult] = []
    for fc in item.fields:
        sap_col = f"sap_{fc.name}"
        aux_col = f"aux_{fc.name}"
        sap_series = detail_df[sap_col] if sap_col in detail_df.columns else pd.Series(dtype=float)
        aux_series = detail_df[aux_col] if aux_col in detail_df.columns else pd.Series(dtype=float)

        sap_value = _aggregate(sap_series, fc.agg)
        aux_value = _aggregate(aux_series, fc.agg)

        if fc.agg == "count":
            consistent = sap_value == aux_value
        else:
            consistent = abs(sap_value - aux_value) <= fc.tolerance

        # POC 的汇总表不仅要核对条数/金额，还要求字段逐行内容一致。
        # 否则例如 FINISH 改成 PROCESSING，非空条数仍相同，Summary 会误写
        # "一致"。该开关只对显式配置的稽核项生效，不改变旧稽核项（包括
        # Asset Transfer 对日期格式的既有排除策略）。
        row_consistency_col = f"consistent_{fc.name}"
        if item.row_consistency_required and row_consistency_col in detail_df.columns:
            consistent = consistent and bool(detail_df[row_consistency_col].fillna(False).all())

        field_results.append(FieldAggResult(
            field_name=fc.name,
            summary_label=fc.summary_label,
            aux_value=aux_value,
            sap_value=sap_value,
            consistent=consistent,
        ))

    return AuditResult(item=item, match=match, field_results=field_results, detail_df=detail_df)


def run_all(
    items: List[AuditItemConfig],
    sap_data: Dict[str, pd.DataFrame],
    aux_data: Dict[str, pd.DataFrame],
) -> Dict[str, AuditResult]:
    """
    批量跑多个稽核项。

    sap_data / aux_data 都是 {item.id: DataFrame} 的字典——调用方（通常是
    app.py）负责先把每个稽核项要用的 SAP/辅助数据准备好并标准化列名，
    这里只负责"挨个跑一遍 run_audit_item"。

    如果某个 item 在 sap_data 或 aux_data 里没有对应数据（比如用户没上传
    这个稽核项的辅助文件），就跳过，不会报错中断整体流程——其它已经准备好
    数据的稽核项照常运行。
    """
    results: Dict[str, AuditResult] = {}
    for item in items:
        sap_df = sap_data.get(item.id)
        aux_df = aux_data.get(item.id)
        if sap_df is None or aux_df is None:
            continue
        results[item.id] = run_audit_item(item, sap_df, aux_df)
    return results
