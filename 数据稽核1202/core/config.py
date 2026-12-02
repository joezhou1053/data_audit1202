# -*- coding: utf-8 -*-
"""
core/config.py
---------------
负责把 config/audit_items.yaml 读进来，转成程序内部好用的数据结构
（dataclass），并做基本的格式校验。

这里是唯一需要"认识" YAML 文件结构的地方——其他模块（matcher / audit_engine /
report_writer）都只跟这里定义的 AuditItemConfig 打交道，不直接碰 YAML。
这样以后哪怕配置文件格式要调整，改动也只会集中在这一个文件里。

【2026-10 更新说明】新增了两个概念，用于支持"EO Data / Asset Transfer"这类
跟"资本子项目"结构不一样的稽核项：

1. 复合主键（key_field 支持列表）
   以前 key_field 只能是一个字段名字符串（比如"子项目"）。但"EO Data"这类
   数据里，单个字段（比如"Document Number"）不足以唯一定位一条记录，需要
   好几个字段拼起来才能唯一匹配两边的数据（比如 Asset Transfer ID +
   Transaction Type + EO + Document Number 四个字段一起才唯一）。所以现在
   key_field 既可以写一个字符串，也可以写一个字符串列表，程序会自动识别。

2. mode（数据来源模式）：split（默认） / combined
   - split：现在"资本子项目"的模式——SAP 数据已经预先填在模板明细表里，
     辅助系统数据是另外上传的 CSV/Excel 文件，需要匹配后写入模板。
   - combined：SAP 数据和辅助系统数据已经**同时**存在于模板同一张明细表
     里（比如"Asset Transfer - EO Data" sheet，左边 A-H 列是 SAP 数据，
     右边 J-Q 列是辅助系统/MSS 数据，都已经填好了），不需要用户另外上传
     任何文件，程序直接从模板里把两边都读出来就行。

3. summary（汇总表写入目标配置）
   以前"汇总结果写到哪张表、哪些列"是写死在 report_writer.py 里的（PS 表、
   C/D/E/F/G/H/I/J 列）。现在不同稽核项可能要写到结构完全不同的汇总表
   （比如新的"SAP Summary"表，列的顺序、"一致/不一致"的文字写法都不一样，
   写的是"YES/NO"而不是"一致/不一致"）。所以把这些都做成了每个稽核项自己
   的配置（summary 这个字段），report_writer.py 变成了"照着配置去写"的
   通用逻辑，不再认识任何具体的表结构。

4.（2026-10 再更新）aux_source.filename_hints（辅助文件名提示词，可选）
   新增"资本主项目"稽核项之后，它和"资本子项目"的辅助系统 CSV 表头完全
   一样（都是 projcode/projname/investsum），单靠列名重合度没法区分
   是哪个稽核项。filename_hints 让每个稽核项可以声明"文件名里出现这些
   字样之一就是我"，用来在列名打平手的时候，借助上传文件的文件名打破
   平手（见 loaders.detect_item_for_file 的说明）。不配置就是空列表，
   不参与这个逻辑，绝大多数稽核项不需要管这个字段。

5.（2026-10 再更新）diff_flag_col / diff_flag_header / diff_flag_text
   （逐行"是否有差异"标记列，可选）
   以前明细表只有"标红高亮"一种方式提示哪些行有差异，条目一多（几万条），
   光靠肉眼扫颜色很容易漏看、也没法用 Excel 的筛选/排序快速只看出问题的
   那些行。diff_flag_col 让程序在明细表里额外写一列"是否有差异"的文字
   标记（比如固定写"有差异"，没差异就留空），这样直接在这一列上用 Excel
   自动筛选（筛"不为空"）就能把几万条里的问题行一次性筛出来，不用再靠
   颜色。
   - diff_flag_col  : 这一列写在明细表的哪个列字母（比如"资本子项目"sheet
                       数据只到 G 列，可以写"H"；程序会校验这个列字母不能
                       跟 fields 里任何字段的 sap_col/aux_col 冲突，冲突了
                       直接报错，不会偷偷覆盖数据）。不配置就是不启用这个
                       功能（保持以前"只标红、没有这一列"的行为，完全
                       向后兼容）。
   - diff_flag_header: 第1行表头文字，默认"是否有差异"。只有当模板里这一
                       格原本是空的才会写（不会覆盖你自己已经填好的表头）。
   - diff_flag_text  : 有差异的行，这一格写的文字，默认"有差异"；没差异的
                       行这一格会被清空（不是不处理——这样哪怕同一份文件
                       被重复稽核过几次、数据后来改过，之前误标的"有差异"
                       也会被正确清掉，不会留下过期的标记）。
   "有没有差异"的判断口径跟标红高亮完全是同一套逻辑（复用 highlight_field
   配置）：两边压根没按主键对上号（SAP 有辅助系统没有，或者反过来）算
   有差异；两边对上号了，但 highlight_field 配置的字段里有任意一个不一致，
   也算有差异。这也顺带修了一个以前高亮逻辑里的小瑕疵：以前"两边完全没
   对上号"的行（比如 SAP 里这条数据，辅助系统这次没找到匹配）是不参与
   标红的，只是右侧那几列天然空着，不容易注意到；现在这种行也会被标红、
   也会被这一列标记为"有差异"，跟"有没有差异"这个结论本身保持一致（这个
   结论本来就已经算进 mismatch_keys 里了，只是写回 Excel 这一步以前没
   跟上）。详见 core/report_writer.py 里的说明。
"""
from __future__ import annotations

import pathlib
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Union


# ----------------------------------------------------------------------------
# 数据结构定义
# ----------------------------------------------------------------------------

@dataclass
class FieldConfig:
    """明细表（detail_sheet）里的某一个字段，比如"总预算"。"""
    name: str              # 字段中文/英文名，内部统一用这个名字引用
    sap_col: str            # 在 detail_sheet 里，SAP 数据所在列（如 "A"）
    aux_col: str            # 在 detail_sheet 里，辅助系统数据所在/应写入的列
                            # （如 "E"）。combined 模式下这一列本来就有数据，
                            # split 模式下这一列是程序要写进去的目标列。
    summary_label: str      # 对应汇总表（PS 表 / SAP Summary 表……）"稽核
                            # 内容"/"Audit Fields"那一列的文字，必须跟模板里
                            # 的文字完全一致，程序靠它定位汇总表里具体是哪一行。
    agg: str                # 汇总方式："count" 或 "sum"
    tolerance: float = 0.0  # 数值比对允许的误差
    # 【2026-12 新增】这个字段是不是"组合主键里的数值字段"（比如 POC 的
    # 加成率/completedtotal、MLC 的 加成率/Income Amount/Cost Amount）。
    # 背景：core/matcher.py 为了让组合主键能稳定匹配（避免同一个数字因为
    # 来源不同、底层数据类型不同，字面表示不一样而匹配不上），会把*所有*
    # 组合主键字段统一清洗成字符串表示——这对 WBS、Contract No. 这种本来
    # 就是文本编码的字段没问题，但对数值字段会把 498706.99 这种数字变成
    # 字符串 "498706.99"。如果写回 Excel 时不转回数值，辅助系统数据那一侧
    # 会变成"文本型数字"，后续用 Excel 做筛选/公式计算会出问题。
    # 设成 true 之后，core/report_writer.write_detail_sheet() 写回这个
    # 字段的辅助系统数据时，会尝试把它转回数值（整数值转 int，否则转
    # float；转不了就保留原样，不强行报错）。只有"既是组合主键一部分、
    # 又是数值类型"的字段需要设这个；普通字段（哪怕是数值、但不参与
    # 组合主键）不受 matcher.py 这个字符串化逻辑影响，不需要设置。
    numeric_key: bool = False


@dataclass
class SapSourceConfig:
    """【面向未来】如果以后 SAP 系统不再提供预先填好模板的数据，而是单独
    提供一份"打包"的多 sheet Excel 文件时用到的配置。"""
    sheet: str
    columns: List[str]


@dataclass
class AuxSourceConfig:
    """辅助系统 CSV 文件相关配置：用于自动识别文件 + 列名映射。
    只有 mode="split" 的稽核项才需要这个（辅助数据来自单独上传的文件）；
    mode="combined" 的稽核项辅助数据已经在模板里了，不需要这个配置。"""
    match_columns: List[str]
    column_map: Dict[str, str]  # CSV列名 -> 字段name
    filename_hints: List[str] = field(default_factory=list)
    # 【2026-10 新增】当两个不同稽核项的辅助系统 CSV 表头完全一样（比如
    # "资本主项目"和"资本子项目"的 MSS 导出都是 projcode/projname/
    # investsum 这三列，光看表头没法区分是哪个稽核项），光靠
    # match_columns 的列名重合度会打成平手，detect_item_for_file() 没法
    # 自动选出其中一个（见 loaders.py 里的说明）。这时候可以配置
    # filename_hints——一个"文件名里如果出现这些字样之一，就认为是这个
    # 稽核项"的提示词列表（比如"资本主项目"配 ["主项目", "主项"]，
    # "资本子项目"配 ["子项目", "子项"]），程序会在表头打平手的几个稽核项
    # 之间，用上传文件的文件名去匹配这些提示词来打破平手。
    # 不配置（默认空列表）就是"不参与文件名打破平手"，适用于大多数
    # match_columns 本身就不会跟别的稽核项重合的情况（不需要为每个稽核项
    # 都配这个，只有真的遇到表头完全重合的情况才需要）。


@dataclass
class SummaryTargetConfig:
    """汇总表写入目标的配置——告诉程序"这个稽核项的结论要写到哪张汇总表、
    哪几列、'一致'用什么文字表示"。

    不同的汇总表（现有的 PS 表 / 新的 SAP Summary 表）结构不一样，以前是
    写死在 report_writer.py 里的几个常量，现在变成了每个稽核项自己的配置，
    report_writer.py 不再需要认识任何具体表名/列字母，完全照配置办事。
    """
    sheet: str                    # 汇总表 sheet 名称，如 "PS" 或 "SAP Summary"
    scope_col: str                 # "稽核项"/"Audit Items" 这一列的列字母
                                    # （通常是合并单元格，跨好几行）
    label_col: str                  # "稽核内容"/"Audit Fields" 这一列的列字母
    aux_col: str                    # 辅助系统汇总值要写入的列字母
    sap_col: str                     # SAP 汇总值要写入的列字母（如果模板里
                                     # 这一格原本就有数据，不会覆盖）
    result_col: str                  # "一致/不一致" 或 "Is it Same" 结论列
    consistent_text: str = "一致"     # 一致时，result_col 填什么文字
    inconsistent_text: str = "不一致"  # 不一致时，result_col 填什么文字
    autofill_on_consistent: Dict[str, str] = field(default_factory=dict)
    # 一致时，顺便自动填一些别的列（比如 PS 表的 H/I/J 自动填"不涉及"）。
    # 格式是 {列字母: 要填的文字}，不需要这个行为的稽核项留空字典即可
    # （比如新的 SAP Summary 表，参考样例里一致时这些列都是留空给人工填的，
    # 不会自动写"不涉及"）。


@dataclass
class AuditItemConfig:
    """一个完整的稽核项配置（对应 YAML 里 audit_items 下的一段）。"""
    id: str
    name: str
    description: str
    detail_sheet: str
    key_field: Union[str, List[str]]
    # 匹配两边数据用的主键字段名。大多数情况下是一个字段名字符串就够用
    # （比如"子项目"）；如果单个字段不足以唯一定位一条记录，可以写成一个
    # 字符串列表（比如 ["Asset Transfer ID", "Transaction Type", "EO",
    # "Document Number"]），程序会把这几个字段的值拼在一起当成联合主键。
    fields: List[FieldConfig]
    mode: str = "split"
    # "split"（默认）：SAP 数据在模板里，辅助数据是另外上传的文件。
    # "combined"：SAP 数据和辅助数据已经同时在模板同一张明细表里，两边都
    #            直接从模板读，不需要用户上传任何辅助文件。
    highlight_field: Optional[Union[str, List[str]]] = None
    # 明细表逐行比对时，哪些字段只要出现差异就把这一整行标红高亮。可以是
    # 一个字段名字符串（只盯这一个字段，比如"总预算"），也可以是一个字段名
    # 列表（这几个字段里只要有任意一个不一致，这一行就标红）。不配置就是
    # 完全不做逐行高亮（只写数据、不标红）。
    sap_source: Optional[SapSourceConfig] = None
    aux_source: Optional[AuxSourceConfig] = None
    summary: Optional[SummaryTargetConfig] = None
    # 这个稽核项的结论要写到哪张汇总表——如果不配置，程序只算结果、不写
    # 任何汇总表（明细表该写的还是会写，见 report_writer.write_all）。
    diff_flag_col: Optional[str] = None
    diff_flag_header: str = "是否有差异"
    diff_flag_text: str = "有差异"
    row_consistency_required: bool = False
    # 是否要求逐行高亮字段也全部一致，才把整个稽核项判定为一致。默认关闭，
    # 保持旧稽核项以字段汇总（count/sum）为整体结论的原有行为。POC 开启后，
    # 即使两侧非空条数相同，只要报账单号/状态等逐行字段不一致，整体仍判不一致。
    # 明细表里逐行"是否有差异"标记列，方便几万条数据时用 Excel 筛选直接
    # 定位问题行，不用再光靠肉眼扫标红的颜色。不配置 diff_flag_col 就是
    # 不启用，跟以前的行为完全一样。详见本文件开头第 5 点的说明。

    def field_by_name(self, name: str) -> FieldConfig:
        for f in self.fields:
            if f.name == name:
                return f
        raise KeyError(f"稽核项「{self.name}」没有找到字段「{name}」，请检查 audit_items.yaml 配置")

    @property
    def key_fields(self) -> List[str]:
        """统一把 key_field 变成列表形式，方便内部代码不用每次都判断
        "这到底是个字符串还是列表"。单字段的稽核项这里就是只有一个元素
        的列表，行为跟以前完全一样。"""
        if isinstance(self.key_field, str):
            return [self.key_field]
        return list(self.key_field)

    @property
    def is_composite_key(self) -> bool:
        return len(self.key_fields) > 1

    @property
    def highlight_fields(self) -> List[str]:
        """统一把 highlight_field 变成列表形式，方便内部代码不用每次都判断
        "这到底是没配、是个字符串、还是个列表"。没配置时是空列表（表示不做
        任何逐行高亮），单字段时是只有一个元素的列表，行为跟以前完全一样。"""
        if self.highlight_field is None:
            return []
        if isinstance(self.highlight_field, str):
            return [self.highlight_field]
        return list(self.highlight_field)


class ConfigError(Exception):
    """配置文件格式有问题时抛出，message 里会说清楚是哪里错了。"""
    pass


# ----------------------------------------------------------------------------
# 加载函数
# ----------------------------------------------------------------------------

def _require(d: dict, key: str, context: str):
    if key not in d or d[key] in (None, ""):
        raise ConfigError(f"配置项缺少必填字段「{key}」（出现在：{context}）")
    return d[key]


def _parse_field(raw: dict, item_name: str) -> FieldConfig:
    ctx = f"稽核项「{item_name}」的 fields"
    agg = _require(raw, "agg", ctx)
    if agg not in ("count", "sum"):
        raise ConfigError(f"{ctx}：agg 只支持 count / sum，当前写的是「{agg}」")
    # summary_label 是新名字；兼容旧配置里还在用 ps_label 的写法，避免
    # 已经写好的 YAML 突然失效。两个都没有才报错。
    summary_label = raw.get("summary_label") or raw.get("ps_label")
    if not summary_label:
        raise ConfigError(f"{ctx}：缺少必填字段「summary_label」")
    return FieldConfig(
        name=_require(raw, "name", ctx),
        sap_col=_require(raw, "sap_col", ctx),
        aux_col=_require(raw, "aux_col", ctx),
        summary_label=summary_label,
        agg=agg,
        tolerance=float(raw.get("tolerance", 0.0)),
        numeric_key=bool(raw.get("numeric_key", False)),
    )


def _parse_key_field(raw: dict, item_name: str) -> Union[str, List[str]]:
    ctx = f"稽核项「{item_name}」"
    kf = _require(raw, "key_field", ctx)
    if isinstance(kf, str):
        return kf
    if isinstance(kf, list):
        if not kf or not all(isinstance(x, str) for x in kf):
            raise ConfigError(f"{ctx}：key_field 如果写成列表，里面每一项都必须是字段名字符串")
        if len(kf) == 1:
            return kf[0]
        return kf
    raise ConfigError(f"{ctx}：key_field 必须是字符串或字符串列表，当前是「{type(kf)}」")


def _parse_summary(raw: dict, item_name: str) -> Optional[SummaryTargetConfig]:
    if not raw.get("summary"):
        return None
    s = raw["summary"]
    ctx = f"稽核项「{item_name}」的 summary"
    autofill = s.get("autofill_on_consistent") or {}
    if not isinstance(autofill, dict):
        raise ConfigError(f"{ctx}：autofill_on_consistent 必须是 {{列字母: 文字}} 这样的映射")
    return SummaryTargetConfig(
        sheet=_require(s, "sheet", ctx),
        scope_col=_require(s, "scope_col", ctx),
        label_col=_require(s, "label_col", ctx),
        aux_col=_require(s, "aux_col", ctx),
        sap_col=_require(s, "sap_col", ctx),
        result_col=_require(s, "result_col", ctx),
        consistent_text=s.get("consistent_text", "一致"),
        inconsistent_text=s.get("inconsistent_text", "不一致"),
        autofill_on_consistent={str(k): str(v) for k, v in autofill.items()},
    )


def _parse_item(raw: dict) -> AuditItemConfig:
    name = _require(raw, "name", "audit_items 顶层")
    fields_raw = raw.get("fields") or []
    if not fields_raw:
        raise ConfigError(f"稽核项「{name}」没有配置 fields，至少需要一个字段")
    fields = [_parse_field(f, name) for f in fields_raw]

    key_field = _parse_key_field(raw, name)
    key_field_names = [key_field] if isinstance(key_field, str) else key_field
    field_names = {f.name for f in fields}
    missing_keys = [k for k in key_field_names if k not in field_names]
    if missing_keys:
        raise ConfigError(
            f"稽核项「{name}」的 key_field 用到了字段 {missing_keys}，"
            f"但 fields 列表里没有定义这些字段（key_field 里的每个字段也必须在 "
            f"fields 里出现一次，这样才能同时知道它在 detail_sheet 里的列位置）"
        )

    highlight_field_raw = raw.get("highlight_field")
    if highlight_field_raw is not None:
        hf_names = [highlight_field_raw] if isinstance(highlight_field_raw, str) else highlight_field_raw
        if not isinstance(hf_names, list) or not all(isinstance(x, str) for x in hf_names):
            raise ConfigError(f"稽核项「{name}」：highlight_field 必须是字段名字符串或字段名字符串列表")
        missing_highlight = [h for h in hf_names if h not in field_names]
        if missing_highlight:
            raise ConfigError(
                f"稽核项「{name}」的 highlight_field 用到了字段 {missing_highlight}，"
                f"但 fields 列表里没有定义这些字段"
            )

    mode = raw.get("mode", "split")
    if mode not in ("split", "combined"):
        raise ConfigError(f"稽核项「{name}」：mode 只支持 split / combined，当前写的是「{mode}」")

    sap_source = None
    if raw.get("sap_source"):
        ss = raw["sap_source"]
        sap_source = SapSourceConfig(
            sheet=_require(ss, "sheet", f"稽核项「{name}」的 sap_source"),
            columns=_require(ss, "columns", f"稽核项「{name}」的 sap_source"),
        )

    aux_source = None
    if raw.get("aux_source"):
        as_ = raw["aux_source"]
        filename_hints = as_.get("filename_hints") or []
        if not isinstance(filename_hints, list) or not all(isinstance(x, str) for x in filename_hints):
            raise ConfigError(f"稽核项「{name}」的 aux_source：filename_hints 必须是字符串列表")
        aux_source = AuxSourceConfig(
            match_columns=_require(as_, "match_columns", f"稽核项「{name}」的 aux_source"),
            column_map=_require(as_, "column_map", f"稽核项「{name}」的 aux_source"),
            filename_hints=filename_hints,
        )
    if mode == "split" and aux_source is None:
        raise ConfigError(
            f"稽核项「{name}」：mode=split 时必须配置 aux_source"
            f"（程序需要靠它识别/读取用户上传的辅助系统文件）"
        )
    if mode == "combined" and aux_source is not None:
        raise ConfigError(
            f"稽核项「{name}」：mode=combined 时不应该配置 aux_source"
            f"（combined 模式辅助数据直接从模板读，不需要用户上传文件，"
            f"配了 aux_source 容易让人误以为还要传文件）"
        )

    summary = _parse_summary(raw, name)

    row_consistency_required = raw.get("row_consistency_required", False)
    if not isinstance(row_consistency_required, bool):
        raise ConfigError(
            f"稽核项「{name}」：row_consistency_required 必须是 true / false"
        )

    diff_flag_col = raw.get("diff_flag_col")
    if diff_flag_col is not None:
        if not isinstance(diff_flag_col, str) or not diff_flag_col.strip():
            raise ConfigError(f"稽核项「{name}」：diff_flag_col 必须是列字母字符串（比如\"H\"）")
        used_cols = {fc.sap_col for fc in fields} | {fc.aux_col for fc in fields}
        if diff_flag_col in used_cols:
            raise ConfigError(
                f"稽核项「{name}」：diff_flag_col「{diff_flag_col}」跟 fields 里某个字段的 "
                f"sap_col/aux_col 用了同一列，会互相覆盖数据，换一个明细表里空着的列"
            )

    return AuditItemConfig(
        id=_require(raw, "id", "audit_items 顶层"),
        name=name,
        description=raw.get("description", ""),
        detail_sheet=_require(raw, "detail_sheet", f"稽核项「{name}」"),
        key_field=key_field,
        fields=fields,
        mode=mode,
        highlight_field=raw.get("highlight_field"),
        sap_source=sap_source,
        aux_source=aux_source,
        summary=summary,
        diff_flag_col=diff_flag_col,
        diff_flag_header=raw.get("diff_flag_header", "是否有差异"),
        diff_flag_text=raw.get("diff_flag_text", "有差异"),
        row_consistency_required=row_consistency_required,
    )


def load_audit_items(yaml_path: str | pathlib.Path) -> List[AuditItemConfig]:
    """
    读取 audit_items.yaml，返回 AuditItemConfig 列表。

    注意：YAML 里被注释掉（# 开头）的稽核项不会出现在返回结果里——这是正常的，
    对应 README 里说的"占位示例，确认规则后再启用"。
    """
    import yaml  # 延迟 import，避免模块顶层硬依赖影响到不需要它的调用方

    yaml_path = pathlib.Path(yaml_path)
    if not yaml_path.exists():
        raise ConfigError(f"找不到配置文件：{yaml_path}")

    with open(yaml_path, "r", encoding="utf-8") as f:
        raw = yaml.safe_load(f) or {}

    items_raw = raw.get("audit_items") or []
    if not items_raw:
        raise ConfigError(
            "audit_items.yaml 里没有任何已启用的稽核项（audit_items 为空）。"
            "如果你是故意全部注释掉的，先取消至少一项的注释再运行。"
        )

    items = [_parse_item(it) for it in items_raw]

    # 校验 id 不重复
    seen = set()
    for it in items:
        if it.id in seen:
            raise ConfigError(f"稽核项 id「{it.id}」重复了，每个稽核项的 id 必须唯一")
        seen.add(it.id)

    return items
