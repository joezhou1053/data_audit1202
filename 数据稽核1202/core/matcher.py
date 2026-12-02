# -*- coding: utf-8 -*-
"""
core/matcher.py
-----------------
通用的"两边数据对一对"引擎，跟任何具体稽核项无关——不管是资本子项目、
成本子项目，还是以后新增的任何类型，只要满足"按一个或几个主键字段匹配、
按若干字段比对"这个模式，都可以复用这里的函数。

核心函数 match_frames()：
  输入：SAP 一侧的 DataFrame、辅助系统一侧的 DataFrame、主键字段名（或字段名
       列表，见下面"关于复合主键"）
  输出：按主键对齐后的合并表（每行代表一个"条目"，同时带有 SAP 和辅助两边
       的字段值），以及匹配状态（两边都有/只有SAP有/只有辅助有）

【2026-10 更新：关于复合主键】
有些数据单靠一个字段没法唯一定位一条记录——比如"EO Data"这类数据，必须把
"Asset Transfer ID + Transaction Type + EO + Document Number"四个字段拼起来
才能保证两边的记录能唯一对上号（单独用其中任何一个字段去匹配，都会出现
"一个值对应好几条记录"的情况，根本分不清哪条该对哪条）。

所以 key_field 现在既可以是一个字符串（老用法，单字段主键），也可以是一个
字符串列表（新用法，复合主键）。内部做法是：把列表里几个字段的值依次拼接
成一个隐藏的"组合主键"（字段之间用一个几乎不可能出现在真实数据里的分隔符
连起来，避免"A"+"BC" 和 "AB"+"C" 被误判成同一个主键的边界情况），再拿这个
组合主键去做跟以前完全一样的外连接（outer join）。两种写法在后续代码里
用起来没有任何区别——合并后，主键列表里的每个字段都会像普通字段一样，
有自己的 sap_<字段名> / aux_<字段名> 两列。

【2026-11 修的一个真实 bug：数字类型主键因为 pandas 的 float64 升格，
匹配不上】以前主键字段统一是直接 `.astype(str)` 转字符串，这在主键是
数字类型（比如 Document Number 这种单据号）又恰好来自一个"整列里有缺失
值"的 CSV 时会出问题——pandas 读 CSV 时，只要一列里有任何一行是空的，
哪怕其它几千行全都是完整的整数，这一整列也会被当成 float64（因为整数类型
没法表示缺失值，必须升格成能表示 NaN 的浮点数），于是 3900307134 这种
整数会变成 3900307134.0。SAP 侧如果这一列是文本格式（字符串
"3900307134"，没有 ".0"），两边直接用 `str()` 比较，会被判定成完全不同
的两个值，导致*整列数据*（不只是那几行真正缺失的）全部匹配不上——真实
案例：11月的 Asset Transfer Data 导出文件（样例见 README）documentno
这一列有4行缺失，pandas 因此把整列读成了 float64，2239 条记录一条都没
匹配上。现在改成了 `clean_key_display_value` / `_match_key_value`
统一处理："恰好是整数值的浮点数"就转成不带 ".0" 的整数字符串；真正缺失
的值（用于匹配的组合主键里）会给一个独一无二的占位字符串，保证两条都
缺主键的记录不会被误判成互相匹配上。
"""
from __future__ import annotations

import uuid
from dataclasses import dataclass
from typing import List, Union

import pandas as pd

from .config import FieldConfig


MATCH_BOTH = "both"            # 两边都有，主键对上了
MATCH_SAP_ONLY = "sap_only"    # 只有 SAP 侧有，辅助系统缺了这一条
MATCH_AUX_ONLY = "aux_only"    # 只有辅助系统有，SAP 侧缺了这一条（理论上少见）

# 拼接复合主键用的分隔符：特意选一个真实业务数据里基本不会出现的字符串，
# 避免不同字段的值在边界处拼接出同一个结果（比如字段A="X"+字段B="YZ"
# 和 字段A="XY"+字段B="Z"，如果直接首尾拼接会变成同一个"XYZ"，加个这种
# 分隔符就不会有这个问题）。
_KEY_SEP = "\u0001|\u0001"


@dataclass
class MatchResult:
    merged: pd.DataFrame          # 按主键对齐后的合并表
    sap_count: int                # SAP 侧原始条数
    aux_count: int                # 辅助系统侧原始条数
    matched_count: int            # 两边都匹配上的条数
    sap_only_keys: List[str]      # 只在 SAP 出现、辅助系统没有的主键（复合
                                   # 主键会显示成用 "｜" 连起来的组合文字）
    aux_only_keys: List[str]      # 只在辅助系统出现、SAP 没有的主键


def _key_fields_of(key_field: Union[str, List[str]]) -> List[str]:
    return [key_field] if isinstance(key_field, str) else list(key_field)


def _is_whole_number_float(v) -> bool:
    return isinstance(v, float) and not pd.isna(v) and v.is_integer()


def unique_missing_key_token() -> str:
    """生成一个独一无二的占位字符串，代表"这条记录缺这个主键字段的值"。
    每次调用都不一样（带随机 UUID），专门用在"需要把一个缺失的主键字段值
    参与字符串比较/拼接，但又不能让多条各自缺失的记录被误判成互相相等"
    的场景——core/matcher.py 的 _match_key_value、core/report_writer.py
    的 _row_key 都用它处理缺失的主键字段（这两处都真实踩过"多条记录因为
    同一个字段缺失、被字面上都变成了同一个值，结果被合并/覆盖成一条"的
    坑，所以单独抽出来共用一份实现，而不是在两个文件里各写一份类似但
    容易不小心改得不一致的逻辑）。"""
    return f"\u0001__MISSING_KEY__\u0001{uuid.uuid4().hex}"


def clean_key_display_value(v):
    """清洗一个主键字段的原始值，用于展示和后续按主键定位记录。

    【2026-11 新增，修的是真实发生过的 bug】专门处理"数字类型的单据号/
    编码，因为同一列里混了少数缺失值，被 pandas 整列升格成了 float64"
    这种情况——比如 Document Number 这种单据号，SAP 侧（Excel 里文本格式
    的单元格）读出来是字符串 "3900307134"；辅助系统侧（CSV）如果这一列
    有哪怕几行是空的，pandas 就会把*整列*（包括其它几千行本来都是完整
    整数的记录）读成 float64，同一个号码变成了浮点数 3900307134.0。两边
    字面上的字符串表示不一样（"3900307134" vs "3900307134.0"），如果直接
    `str()` 转换去比较，会被误判成完全不同的两条记录——真实案例：11月的
    Asset Transfer Data 导出文件里 documentno 这一列有4行缺失，pandas
    因此把整列读成了 float64，结果 2239 条记录全部因为多出来的 ".0" 一条
    都匹配不上（详见 tests/test_matcher.py 里对应的回归测试、以及 README
    第四节相关章节）。

    所以这里：如果值"恰好是整数值的浮点数"，就按整数转字符串，去掉这个
    多余的 ".0"；真正缺失的值（NaN/None）维持 NaN，不转换成字符串
    "nan"——后面 pd.isna() 的判断还要靠它，转成字符串就失效了；其它情况
    维持"直接转字符串、去首尾空格"的原有行为。
    """
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return v
    if _is_whole_number_float(v):
        return str(int(v))
    return str(v).strip()


def _match_key_value(v) -> str:
    """专门给内部合并（merge）用的组合主键值——跟 clean_key_display_value
    做的数字清洗完全一样，唯一的区别是：真正缺失的值这里不能维持 NaN
    （没法拿 NaN 去跟别的字符串拼接、比较），但也**不能**简单地转成字符串
    "nan"——那样会导致"两条记录都缺这个主键字段"被误判成"匹配上了"（哪怕
    这两条记录其它方面毫不相干）。所以缺失值在这里会生成一个独一无二的
    占位字符串（带随机 UUID），保证这种记录绝对不会被匹配逻辑悄悄配对，
    而是老老实实地出现在 sap_only / aux_only 里，提示"这条记录连主键
    本身都没有，需要人工确认"。
    """
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return unique_missing_key_token()
    if _is_whole_number_float(v):
        return str(int(v))
    return str(v).strip()


def _build_match_key(df: pd.DataFrame, key_fields: List[str]) -> pd.Series:
    """拼出内部合并专用的组合主键：每个字段先各自标准化（数字清洗 + 缺失
    值给唯一占位符，见 _match_key_value 的说明），再用分隔符拼起来。"""
    parts = [df[f].apply(_match_key_value) for f in key_fields]
    key = parts[0]
    for p in parts[1:]:
        key = key.str.cat(p, sep=_KEY_SEP)
    return key


def match_frames(
    sap_df: pd.DataFrame,
    aux_df: pd.DataFrame,
    key_field: Union[str, List[str]],
) -> MatchResult:
    """
    按 key_field 把 sap_df 和 aux_df 做外连接（outer join），保证两边各自
    独有的记录也不会被丢掉——哪怕理论上应该是全部能对上的，真实数据里出现
    "对不上"本身就是一种重要的稽核发现，不应该被悄悄忽略。

    key_field 可以是一个字段名字符串（单字段主键），也可以是一个字段名
    列表（复合主键，见模块开头的说明）。

    合并后的列名规则：SAP 侧字段统一加前缀 "sap_"，辅助系统侧字段统一加
    前缀 "aux_"，比如原来两边都有的 "总预算" 字段，合并后会变成
    "sap_总预算" 和 "aux_总预算" 两列，方便逐字段比较。主键涉及的字段也
    不例外，同样会有 sap_<字段名> / aux_<字段名>，不需要额外特殊处理。
    """
    key_fields = _key_fields_of(key_field)

    sap_df = sap_df.copy()
    aux_df = aux_df.copy()

    sap_count = len(sap_df)
    aux_count = len(aux_df)

    # 内部用的隐藏组合主键列，仅用于本次 merge，merge 完就会丢掉，不会
    # 出现在最终结果里。注意：这一步必须用主键字段*原始*的值来算（还没
    # 被下面那段"去掉.0"的清洗动过），因为 _build_match_key 内部自己会
    # 做数字清洗 + 缺失值占位处理，这两步顺序不能颠倒。
    sap_df["_match_key"] = _build_match_key(sap_df, key_fields)
    aux_df["_match_key"] = _build_match_key(aux_df, key_fields)

    # 主键字段本身也统一清洗一遍（去掉多余的 ".0"、去首尾空格），用于后面
    # 展示和按主键定位记录——这里缺失值要维持 NaN，不能转成字符串"nan"
    # （不然后面 pd.isna() 的判断会失效，把"缺失"误判成"有个值叫nan"），
    # 跟上面建 _match_key 时"缺失值给唯一占位符"的处理方式不一样，是故意
    # 分成两步做的（见 clean_key_display_value 和 _match_key_value 的
    # 说明；这也是本次要修的 bug 本身——以前这里直接 `.astype(str)`，
    # 同一个单据号在 SAP 侧和辅助系统侧因为底层数据类型不一样，字面上的
    # 字符串表示会不一样，导致整列数据匹配不上）。
    for f in key_fields:
        sap_df[f] = sap_df[f].apply(clean_key_display_value)
        aux_df[f] = aux_df[f].apply(clean_key_display_value)

    sap_renamed = sap_df.rename(columns={c: f"sap_{c}" for c in sap_df.columns if c != "_match_key"})
    aux_renamed = aux_df.rename(columns={c: f"aux_{c}" for c in aux_df.columns if c != "_match_key"})

    merged = sap_renamed.merge(
        aux_renamed, on="_match_key", how="outer", indicator=True
    )

    status_map = {
        "both": MATCH_BOTH,
        "left_only": MATCH_SAP_ONLY,
        "right_only": MATCH_AUX_ONLY,
    }
    merged["match_status"] = merged["_merge"].map(status_map)
    merged = merged.drop(columns=["_merge", "_match_key"])

    # 补一份"不带前缀"的主键字段列：merge 之后主键字段也被加上了 sap_/aux_
    # 前缀（因为主键字段同时也在 fields 列表里，是个正常字段），但明细表
    # 定位行、展示等逻辑习惯直接用"字段原名"取主键值（不管这条记录是两边
    # 都有、还是只有一边有，只要某一边有值就用那一边的），所以这里用
    # "sap 侧有就用 sap 侧，否则用 aux 侧" 的方式回填一份，跟以前单字段
    # 主键的行为保持完全一致。
    for f in key_fields:
        sap_key_col = f"sap_{f}"
        aux_key_col = f"aux_{f}"
        if sap_key_col in merged.columns and aux_key_col in merged.columns:
            merged[f] = merged[sap_key_col].where(merged[sap_key_col].notna(), merged[aux_key_col])
        elif sap_key_col in merged.columns:
            merged[f] = merged[sap_key_col]
        elif aux_key_col in merged.columns:
            merged[f] = merged[aux_key_col]

    # 展示用的"主键文字"：单字段主键就是那个字段本身的值；复合主键则是
    # 把几个字段的 sap_/aux_ 值用 "｜" 连起来，方便在界面上给人看
    # （不要跟内部真正用来 merge 的 _match_key 混为一谈，那个已经丢掉了）。
    def _display_key(row, prefix):
        vals = [row.get(f"{prefix}_{f}") for f in key_fields]
        if any(v is None or (isinstance(v, float) and pd.isna(v)) for v in vals):
            return None
        return "｜".join(str(v) for v in vals)

    sap_only_mask = merged["match_status"] == MATCH_SAP_ONLY
    aux_only_mask = merged["match_status"] == MATCH_AUX_ONLY

    sap_only_keys = [
        _display_key(row, "sap") for _, row in merged.loc[sap_only_mask].iterrows()
    ]
    aux_only_keys = [
        _display_key(row, "aux") for _, row in merged.loc[aux_only_mask].iterrows()
    ]
    matched_count = int((merged["match_status"] == MATCH_BOTH).sum())

    return MatchResult(
        merged=merged,
        sap_count=sap_count,
        aux_count=aux_count,
        matched_count=matched_count,
        sap_only_keys=sap_only_keys,
        aux_only_keys=aux_only_keys,
    )


def field_is_consistent(sap_val, aux_val, field_cfg: FieldConfig) -> bool:
    """
    判断某个字段的 SAP 值和辅助系统值是否"一致"。

    - 数字类型：相差在 tolerance 以内算一致（处理浮点数/四舍五入误差）
    - 其它类型（比如描述文字）：去空格后完全相等才算一致
    - 只要有一边是缺失值（matched_status 不是 both 导致的 NaN），直接算不一致
    """
    if pd.isna(sap_val) or pd.isna(aux_val):
        return False
    if isinstance(sap_val, (int, float)) or isinstance(aux_val, (int, float)):
        try:
            return abs(float(sap_val) - float(aux_val)) <= field_cfg.tolerance
        except (TypeError, ValueError):
            return str(sap_val).strip() == str(aux_val).strip()
    return str(sap_val).strip() == str(aux_val).strip()


def mark_row_consistency(merged: pd.DataFrame, fields: List[FieldConfig]) -> pd.DataFrame:
    """
    给合并表里的每一行，按传入的字段列表，标记一个 bool 列
    f"consistent_{field.name}"，表示这一行在该字段上两边是否一致。
    未匹配上的行（match_status 不是 both）一律标记为不一致——两边都没对上号，
    谈不上"一致"。
    """
    merged = merged.copy()
    for fc in fields:
        sap_col = f"sap_{fc.name}"
        aux_col = f"aux_{fc.name}"
        if sap_col not in merged.columns or aux_col not in merged.columns:
            continue

        def _check(row, fc=fc, sap_col=sap_col, aux_col=aux_col):
            if row["match_status"] != MATCH_BOTH:
                return False
            return field_is_consistent(row[sap_col], row[aux_col], fc)

        merged[f"consistent_{fc.name}"] = merged.apply(_check, axis=1)
    return merged
