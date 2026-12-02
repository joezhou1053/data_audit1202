# -*- coding: utf-8 -*-
"""
core/poc.py
-----------
"财辅类"稽核项（目前是 POC 和 MLC，以后如果再出现同类稽核项也应该加在
这里）专用的数据标准化与组合锚点唯一性校验。

这两个稽核项的共同点：导出数据都没有独立的行项目 ID，只能靠好几个字段
拼成的"组合锚点"去匹配两边的记录（POC 是 WBS+PO NO.+completedtotal+
加成率；MLC 是 WBS+加成率+Contract No.+Income Amount+Cost Amount），
而且这几个字段里有的是数值但来源格式不统一（加成率有时候是 119，有时候
是 119.0 或 "119.00"），有的需要按货币精度取整才能比较（金额）。
`core/matcher.py` 的通用匹配逻辑本身不做这些稽核项专属的数据清洗，也不会
在组合锚点不唯一时报错（它只负责匹配，不负责校验"能不能安全匹配"），
所以需要这个专门的模块，在交给通用匹配逻辑之前先把数据收拾干净、把
"这批数据到底能不能安全地按组合锚点逐行匹配"这件事查清楚——查不清楚就
直接报错，不要让通用匹配逻辑在背后悄悄按错误的对应关系配对。
"""
from __future__ import annotations

from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Dict, Iterable, List, Tuple

import pandas as pd


POC_KEY_FIELDS = ["WBS", "PO NO.", "completedtotal", "加成率"]

# 【2026-12 新增】MLC 的组合锚点：跟 POC 同一套业务体系（WBS+加成率是
# 共有的两个字段），只是把 POC 的单一 completedtotal 拆成了 Income
# Amount / Cost Amount 两个独立金额，再加上 Contract No.（POC 对应的是
# PO NO.）。
MLC_KEY_FIELDS = ["WBS", "加成率", "Contract No.", "Income Amount", "Cost Amount"]


def resolve_poc_detail_sheet(sheet_names: Iterable[str], filename: str = "") -> str:
    """定位 POC 明细 sheet。

    【2026-12 更新】用户反馈最新的《财辅数据稽核模版》已经把 POC 明细
    sheet 固定改名成了 "POC"（不再带年月后缀）。为了同时兼容"新模板固定
    叫 POC"和"旧模板/旧归档文件按月命名"两种情况，按下面优先级依次判断：
      1. 工作簿里有一个固定名叫 "POC" 的 sheet，并且**没有**按月命名的
         候选——新模板的标准情况，直接用它。
      2. 上传文件名本身就是 "月度POC稽核-YYYY-MM" 这种格式，且工作簿里
         刚好有同名 sheet——用文件名精确定位（兼容旧归档文件按月份传错
         sheet 的情况）。
      3. 工作簿里刚好只有一个以 "月度POC稽核-" 开头的 sheet（也没有固定
         的 "POC"）——自动选它（旧模板、文件名对不上的兜底）。
      4. 都分不清——工作簿里同时存在固定的 "POC" 和按月命名的 sheet，或者
         按月命名的候选不止一个——报错，交给用户确认（宁可多问一次，也
         不要悄悄选错月份）。
    """
    names = list(sheet_names)
    dated_candidates = [name for name in names if name.startswith("月度POC稽核-")]
    has_fixed_poc_sheet = "POC" in names

    if has_fixed_poc_sheet and not dated_candidates:
        return "POC"

    stem = Path(filename).stem if filename else ""
    if stem.startswith("月度POC稽核-") and stem in names:
        return stem

    if len(dated_candidates) == 1 and not has_fixed_poc_sheet:
        return dated_candidates[0]

    if has_fixed_poc_sheet and dated_candidates:
        raise ValueError(
            f"工作簿里同时找到了固定的「POC」sheet 和按月命名的 sheet：{dated_candidates}，"
            "分不清该用哪一个——请只保留其中一种命名方式。"
        )
    if not dated_candidates:
        raise ValueError(
            "工作簿中找不到 POC 明细 sheet（应该叫「POC」，或者以「月度POC稽核-」开头）。"
        )
    raise ValueError(
        f"工作簿中找到多个 POC 月度明细 sheet：{dated_candidates}；"
        "请将上传文件名改成对应月份的 sheet 名，或只保留本次要稽核的月份。"
    )


def _normalize_rate_value(value):
    """统一加成率的数值表示，避免 119、119.0、"119.00" 被识别为不同锚点。

    返回 int/float 而不是字符串，确保写回 J:Q 时加成率仍是 Excel 数值。
    不将 1.19 和 119% 等不同表达强行换算，未知单位/格式原样保留，避免
    在没有业务口径确认时把不同的加成率误合并。
    """
    if pd.isna(value):
        return value
    text = str(value).strip()
    if not text:
        return text
    try:
        number = Decimal(text.replace(",", ""))
        if number == number.to_integral_value():
            return int(number)
        return float(number)
    except (InvalidOperation, ValueError):
        return text


def _prepare_finance_anchor_frames(
    label: str,
    key_fields: List[str],
    string_strip_fields: List[str],
    round_fields: Dict[str, int],
    rate_fields: List[str],
    finance_df: pd.DataFrame,
    auxiliary_df: pd.DataFrame,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """标准化两侧明细，并验证当前数据粒度下的组合锚点唯一——POC 和 MLC
    共用的通用逻辑（见本文件开头的模块说明）。

    参数：
      label               : 报错信息里用来标识是哪个稽核项（"POC"/"MLC"）。
      key_fields          : 组合锚点用哪几个字段。
      string_strip_fields : 需要去首尾空格的文本字段（比如编码类字段）。
      round_fields        : 需要按货币精度四舍五入的金额字段，
                            {字段名: 保留几位小数}，避免浮点数精度误差把
                            本该相等的金额判成不相等。
      rate_fields         : 加成率这类"数值但来源格式不统一"的字段，统一
                            数值表示（119、119.0、"119.00" 统一成同一种
                            数值类型），但不做任何单位换算。
    """
    prepared = []
    for side_name, raw_df in (("财辅系统数据", finance_df), ("辅助系统数据", auxiliary_df)):
        missing_columns = [c for c in key_fields if c not in raw_df.columns]
        if missing_columns:
            raise ValueError(
                f"{label}{side_name}缺少主键字段：{missing_columns}；"
                f"当前要求字段为 {key_fields}"
            )

        df = raw_df.copy()
        for col in string_strip_fields:
            df[col] = df[col].apply(
                lambda v: str(v).strip() if pd.notna(v) else v
            )
        for col, ndigits in round_fields.items():
            df[col] = pd.to_numeric(df[col], errors="coerce").round(ndigits)
        for col in rate_fields:
            df[col] = df[col].apply(_normalize_rate_value)

        missing_mask = df[key_fields].isna().any(axis=1)
        for col in string_strip_fields + rate_fields:
            missing_mask |= df[col].apply(
                lambda value: isinstance(value, str) and value.strip() == ""
            )
        if missing_mask.any():
            row_numbers = (df.index[missing_mask].tolist()[:10])
            raise ValueError(
                f"{label}{side_name}有 {int(missing_mask.sum())} 条记录缺少匹配锚点"
                f"（{'、'.join(key_fields)}），DataFrame 行索引示例：{row_numbers}。"
                "请先补齐主键字段再稽核。"
            )

        duplicate_mask = df.duplicated(subset=key_fields, keep=False)
        if duplicate_mask.any():
            samples = (
                df.loc[duplicate_mask, key_fields]
                .drop_duplicates()
                .head(10)
                .to_dict(orient="records")
            )
            raise ValueError(
                f"{label}{side_name}的组合锚点 {' + '.join(key_fields)} 不唯一："
                f"涉及 {int(duplicate_mask.sum())} 条记录。示例：{samples}。"
                "当前导出缺少独立行项目 ID，不能安全地自动逐行匹配；"
                "请确认重复数据是否应先汇总，或提供更细的唯一字段。"
            )
        prepared.append(df)

    return prepared[0], prepared[1]


def prepare_poc_frames(
    finance_df: pd.DataFrame,
    auxiliary_df: pd.DataFrame,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """标准化两侧的 POC 明细，并验证当前数据粒度下的组合主键唯一。

    当前 POC 导出没有独立的行项目 ID。组合锚点使用
    WBS + PO NO. + completedtotal + 加成率，避免同一 WBS/PO/金额下
    不同加成率的明细被误认为同一条记录。completedtotal 按货币精度
    四舍五入到 2 位小数；加成率统一规范化数值表示（如 119、119.0），
    保持 Excel 数值类型且不改变百分比数值本身，避免引入不确定的单位换算。
    """
    return _prepare_finance_anchor_frames(
        label="POC",
        key_fields=POC_KEY_FIELDS,
        string_strip_fields=["WBS", "PO NO."],
        round_fields={"completedtotal": 2},
        rate_fields=["加成率"],
        finance_df=finance_df,
        auxiliary_df=auxiliary_df,
    )


def prepare_mlc_frames(
    finance_df: pd.DataFrame,
    auxiliary_df: pd.DataFrame,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """标准化两侧的 MLC 明细，并验证当前数据粒度下的组合主键唯一。

    【2026-12 新增】MLC 当前导出也没有独立的行项目 ID，道理跟 POC 完全
    一样（见本文件开头的模块说明）。组合锚点用 WBS + 加成率 +
    Contract No. + Income Amount + Cost Amount——比 POC 多纳入了一个
    金额字段，是因为 MLC 把 POC 的单一 completedtotal 拆成了 Income
    Amount / Cost Amount 两个独立金额，两个都应该参与锚点，防止同一个
    WBS+Contract No.+加成率底下，收入和成本金额不同的两条记录被误判成
    同一条。Income Amount / Cost Amount 都按货币精度四舍五入到 2 位
    小数。
    """
    return _prepare_finance_anchor_frames(
        label="MLC",
        key_fields=MLC_KEY_FIELDS,
        string_strip_fields=["WBS", "Contract No."],
        round_fields={"Income Amount": 2, "Cost Amount": 2},
        rate_fields=["加成率"],
        finance_df=finance_df,
        auxiliary_df=auxiliary_df,
    )
