# -*- coding: utf-8 -*-
"""
core/report_writer.py
------------------------
把 audit_engine 算出来的结果，写回《数据稽核模板》这个 Excel 文件：
  1. 明细表（比如"资本子项目" sheet）：把辅助系统数据写入 aux_col 指定的列
     （如果提供了 SAP 数据包，也会把 SAP 数据写入/刷新 sap_col 列），并把
     两边金额对不上的整行标红高亮。只有 mode="split" 的稽核项需要这一步——
     mode="combined" 的稽核项，辅助数据本来就已经在模板里了，没有"要写进去
     的新数据"，见下面 write_all() 的说明。
  2. 汇总表（PS 表 / SAP Summary 表……，由每个稽核项自己的 summary 配置
     决定）：把每个字段的汇总比对结果（辅助数据/SAP数据/一致性结论）填到
     对应的行里。

【2026-10 更新说明】以前这个文件认识且只认识一张固定的汇总表："PS" sheet，
固定的 C/D/E/F/G/H/I/J 列。现在新增了"SAP Summary"这张结构完全不一样的
汇总表（列的顺序、"一致"用 YES 还是用"一致"表示都不同），所以把写汇总表
这部分代码改成了完全"照配置办事"——不管是 PS 表还是 SAP Summary 表，还是
以后任何新的汇总表结构，只要在 audit_items.yaml 里把 summary 这段配置填好
（sheet 名、各列字母、"一致/不一致"用什么文字），这里的代码不需要再改一行。

这里的关键设计还是延续以前的"不写死行号"：汇总表的行号完全是靠"稽核项名字
（scope_col）+ 稽核内容文字（label_col）"现场去模板里查出来的（见
find_summary_row 函数），并且正确处理了合并单元格。这样哪怕以后模板里行的
顺序变了、插入了新的稽核项，都不会因为行号写死而算错或者覆盖错地方——
找不到对应行时，会明确报错提示，而不是悄悄写错位置。

【2026-10 再更新：逐行"是否有差异"标记列 + 顺带修了高亮逻辑的一个小瑕疵】
以前明细表只有"标红"一种方式提示差异，条目一多（几万条）光靠肉眼扫颜色不
现实。现在如果稽核项配置了 diff_flag_col（见 config.py 里的说明），
write_detail_sheet 会额外在明细表里写一列"是否有差异"的文字标记，方便直接
用 Excel 自动筛选定位问题行。

这一列和"标红"用的是同一套"这一行算不算有差异"的判断（_row_is_mismatch
函数）：两边没能按主键对上号（sap_only/aux_only）、或者两边对上号了但
highlight_field 配置的字段有任意一个不一致，都算"有差异"。

**顺带修的瑕疵**：以前标红那段代码里有一行 `if match_status != "both":
continue`，意思是"两边没对上号的行，直接跳过不标红"——但 AuditResult.
mismatch_keys（audit_engine.py）其实早就已经把这种行算进"有差异"里了（因为
mark_row_consistency 对没对上号的行会直接判 consistent_X=False），只是
写回 Excel 这一步没跟上，导致"统计上算差异、但明细表里看不出来"这种两边
结论不一致的情况。这次把"是否有差异"标记列和标红统一用 _row_is_mismatch
判断之后，这个瑕疵也顺带修掉了：两边没对上号的行现在也会被标红、也会被
标记"有差异"。这个改动不影响任何现有测试（现有样例数据全部是双边完全对上
号的，没有一条 sap_only/aux_only 的记录，这种情况之前从没被实际触发过），
新增的测试专门覆盖了这个场景。
"""
from __future__ import annotations

import io
from typing import Dict, List, Optional

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string
from openpyxl.worksheet.worksheet import Worksheet

from .audit_engine import AuditResult
from .config import AuditItemConfig, SummaryTargetConfig
from .loaders import resolve_sap_aux_columns
from .matcher import MATCH_BOTH, clean_key_display_value, unique_missing_key_token

# 高亮配色：Excel 经典的"异常/不一致"配色——浅红底 + 深红字
MISMATCH_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
MISMATCH_FONT_COLOR = "9C0006"


class ReportWriteError(Exception):
    """写回模板时遇到结构性问题（比如汇总表里找不到对应行）会抛出，消息会说清楚原因。"""
    pass


# ----------------------------------------------------------------------------
# 汇总表：处理合并单元格的通用行定位
# ----------------------------------------------------------------------------

def _resolve_merged_column(ws: Worksheet, col_letter: str) -> Dict[int, object]:
    """
    把某一列里"因为合并单元格而只有首行有值"的情况展开成 {行号: 值}，
    方便后面按行查找时，不用关心这一列到底有没有合并。

    举例：汇总表里 C5:C7 合并成一个格子，内容是"资本子项目"，
    这个函数会返回 {5: "资本子项目", 6: "资本子项目", 7: "资本子项目", ...}，
    这样查第6行时也能知道它属于"资本子项目"这个分组。
    """
    col_idx = column_index_from_string(col_letter)
    resolved: Dict[int, object] = {}

    merged_ranges = [
        r for r in ws.merged_cells.ranges
        if r.min_col == col_idx and r.max_col == col_idx
    ]
    covered_rows = set()
    for rng in merged_ranges:
        anchor_value = ws.cell(row=rng.min_row, column=col_idx).value
        for row in range(rng.min_row, rng.max_row + 1):
            resolved[row] = anchor_value
            covered_rows.add(row)

    # 没有被合并单元格覆盖的行，直接用自己的值
    for row in range(1, ws.max_row + 1):
        if row not in covered_rows:
            resolved[row] = ws.cell(row=row, column=col_idx).value

    return resolved


def find_summary_row(ws: Worksheet, scope_col: str, label_col: str, scope_text: str, label_text: str) -> Optional[int]:
    """
    在汇总表里找到"scope_col列 = scope_text 且 label_col列 = label_text"的
    那一行，返回行号；找不到则返回 None（调用方决定要报错还是跳过）。

    scope_col 通常是合并单元格（比如"资本子项目"合并了好几行），这里会
    自动处理；label_col 通常不是合并单元格，每一行都有自己的文字。
    """
    scope_by_row = _resolve_merged_column(ws, scope_col)
    label_col_idx = column_index_from_string(label_col)

    def _norm(v):
        return str(v).strip() if v is not None else ""

    for row in range(2, ws.max_row + 1):
        scope_val = _norm(scope_by_row.get(row))
        label_val = _norm(ws.cell(row=row, column=label_col_idx).value)
        if scope_val == scope_text.strip() and label_val == label_text.strip():
            return row
    return None


# ----------------------------------------------------------------------------
# 明细表：写入数据 + 高亮（只用于 mode="split" 的稽核项）
# ----------------------------------------------------------------------------


# 明细表里定位行用的组合主键分隔符。跟 matcher.py 里用来 merge 的那个分隔符
# 不是同一个变量，但同样是"真实数据里几乎不会出现"的字符串——两处分隔符
# 只要各自内部自洽（build 和 lookup 用同一种拼法）就行，不需要全局统一。
_ROW_KEY_SEP = "\u0001\u2758\u0001"


def _row_key(values) -> str:
    """把（一个或多个）主键字段的值拼成一个字符串，用作 key_to_row 索引的
    键。单字段主键就是那一个值本身（外面套了一层拼接，行为不变）；复合
    主键则是把几个字段的值依次拼起来——跟 matcher.py 处理复合主键的思路
    一致，只是这里是单条记录现算，不是整列一次性用 pandas 字符串方法处理。

    【2026-11 修的一个真实 bug】数字清洗（去掉"整数值的浮点数"多余的
    ".0"）和缺失值处理，复用的是 matcher.py 里 clean_key_display_value /
    unique_missing_key_token 同一套逻辑，不是巧合——这里以前是直接
    `str(v).strip()`，有两个问题：(1) 跟 matcher.py 原来的 bug 一样，
    数字类型主键因为 pandas 升格成 float64 会多出".0"；(2) 更隐蔽的一个：
    真正缺失的值会被转成字符串 "nan"，如果同一批数据里有*多条*记录都缺
    这个主键字段（哪怕它们其它字段完全不相关），会全部被当成"同一个
    key_val"，写明细表的时候，后处理的记录会把先处理的记录写到的那一行
    覆盖掉——真实案例：11月 Asset Transfer Data 导出文件有4条记录缺
    Document Number，以前这4条会被写进同一行，前3条的数据被最后一条
    覆盖、悄悄丢失了。现在缺失值会各自生成一个独一无二的占位字符串
    （unique_missing_key_token()），保证这种记录永远不会跟任何别的记录
    （哪怕同样缺这个字段）共用同一行。
    """
    parts = []
    for v in values:
        cleaned = clean_key_display_value(v)
        if cleaned is None or (isinstance(cleaned, float) and _is_nan(cleaned)):
            parts.append(unique_missing_key_token())
        else:
            parts.append(str(cleaned))
    return _ROW_KEY_SEP.join(parts)


def _item_row_key(item: AuditItemConfig, values) -> str:
    """按稽核项自己的锚点规则生成明细定位键。POC 的金额锚点按分取整，
    与 core.poc.prepare_poc_frames() 的匹配前标准化保持一致。"""
    values = list(values)
    if item.id == "poc" and "completedtotal" in item.key_fields:
        amount_pos = item.key_fields.index("completedtotal")
        try:
            values[amount_pos] = round(float(values[amount_pos]), 2)
        except (TypeError, ValueError):
            pass
    return _row_key(values)


def write_detail_sheet(wb: openpyxl.Workbook, item: AuditItemConfig, result: AuditResult) -> None:
    """
    把稽核结果写入明细表（item.detail_sheet，比如"资本子项目"）：
      - 按 key_field（单字段或复合主键都支持）把每一行辅助系统数据，写到
        该条目所在行的 aux_col 列
      - 如果 SAP 数据不是来自模板原有内容、而是本次重新提供的（aux_only
        的条目，即模板里原本没有这一条 SAP 记录），会在明细表末尾新增一行
      - 按 highlight_field 配置的字段（一个或多个）逐行一致性，任意一个
        字段不一致（或者两边压根没按主键对上号）就给这一整行标红
      - 如果配置了 diff_flag_col，额外在那一列写"是否有差异"的文字标记
        （跟标红用同一套判断），方便用 Excel 筛选在几万条数据里快速定位
        问题行

    只用于 mode="split" 的稽核项——这种稽核项辅助数据需要"写进"模板里。
    mode="combined" 的稽核项（辅助数据本来就已经在模板里了，不需要写入
    任何新数据）不会调用这个函数，见 write_all() 里的判断。
    """
    if item.detail_sheet not in wb.sheetnames:
        raise ReportWriteError(
            f"模板里找不到明细表 sheet「{item.detail_sheet}」（稽核项「{item.name}」配置的 detail_sheet），"
            f"模板现有 sheet：{wb.sheetnames}"
        )
    ws = wb[item.detail_sheet]

    # 【2026-11 新增】每个字段各自按表头文字确认一次 SAP/辅助的实际列，
    # 不直接相信配置里的左右顺序（见 core/loaders.py 的 resolve_sap_aux_
    # columns 说明）。老模板表头没有"SAP"/"辅助"字样时，这里会原样沿用
    # 配置，行为和以前完全一样；下面所有用到 sap_col/aux_col 的地方都改
    # 成查这份 resolved_field_cols，而不是直接读 fc.sap_col/fc.aux_col。
    resolved_field_cols = {
        fc.name: resolve_sap_aux_columns(ws, fc.sap_col, fc.aux_col) for fc in item.fields
    }

    key_fields = item.key_fields
    key_sap_col_idxs = [column_index_from_string(resolved_field_cols[f][0]) for f in key_fields]

    # 建立 "主键值 -> 它在明细表里的现有行号" 的索引，用于定位要写入哪一行。
    # 复合主键时，要求组成主键的每个字段在这一行都有值才纳入索引——理论上
    # 这几个字段本来就应该同进同出（都来自同一条 SAP 记录），其中某个字段
    # 单独缺失通常意味着这一行本身就不是一条完整有效的记录。
    key_to_row: Dict[str, int] = {}
    for row in range(2, ws.max_row + 1):
        vals = [ws.cell(row=row, column=idx).value for idx in key_sap_col_idxs]
        if any(v is None or str(v).strip() == "" for v in vals):
            continue
        key_to_row[_item_row_key(item, vals)] = row

    next_new_row = ws.max_row + 1
    detail = result.detail_df

    # 记一份"detail_df 的第几行 -> 它在明细表里对应的 Excel 行号"，供下面
    # 标红/diff_flag_col 那一段直接复用，不要在那边重新按 key 去查一遍。
    #
    # 【2026-11 踩过的坑】_row_key() 对缺主键字段的记录，每次调用都会生成
    # 一个全新的随机占位值（避免多条都缺同一个字段的记录被误判成同一个
    # key，见 _row_key 的说明）——这意味着同一行数据如果调用两次
    # _row_key()，缺主键字段时两次的结果并不相等。如果下面标红那段也
    # 重新调用 _row_key() 去查 key_to_row，对缺主键字段的行会查不到（两次
    # 结果不一样），导致这些行悄悄没有被标红、也没有被标记"是否有差异"
    # （真实案例：11月 Asset Transfer Data 里4条缺 Document Number 的
    # 记录，当初就是因为这个连带问题没有被标红）。所以第一遍在这里把每一
    # 行算出来的 row_idx 直接记下来，第二遍照着位置取，不再重新算 key。
    row_idx_by_pos: List[int] = []

    for _, r in detail.iterrows():
        key_val = _item_row_key(item, (r[f] for f in key_fields))
        row_idx = key_to_row.get(key_val)
        if row_idx is None:
            # 模板里原本没有这一条（aux_only 的情况）：追加新行，SAP侧留空
            row_idx = next_new_row
            next_new_row += 1
            key_to_row[key_val] = row_idx
        row_idx_by_pos.append(row_idx)

        for fc in item.fields:
            actual_sap_col, actual_aux_col = resolved_field_cols[fc.name]
            aux_val = r.get(f"aux_{fc.name}")
            if aux_val is not None and not _is_nan(aux_val):
                # 【2026-12 通用化】组合主键里的数值字段（fc.numeric_key=true，
                # 见 core/config.FieldConfig.numeric_key 的说明），matcher.py
                # 为了稳定匹配会把它清洗成字符串；写回 Excel 时要转回数值，
                # 避免辅助系统那一侧出现"文本型数字"，影响后续筛选和公式
                # 计算。这里不再认 item.id 是不是 "poc"——任何稽核项的任何
                # 字段，只要在 YAML 里配了 numeric_key: true 就会生效
                # （POC 的 加成率/completedtotal、MLC 的
                # 加成率/Income Amount/Cost Amount 都是这么配的）。
                if fc.numeric_key:
                    try:
                        numeric_value = float(str(aux_val).replace(",", ""))
                        aux_val = int(numeric_value) if numeric_value.is_integer() else numeric_value
                    except (TypeError, ValueError):
                        pass
                ws.cell(row=row_idx, column=column_index_from_string(actual_aux_col)).value = aux_val
            sap_val = r.get(f"sap_{fc.name}")
            # 只有当明细表里这一格原本是空的、而且这次有 SAP 数据时才补写，
            # 不覆盖模板里已经存在的 SAP 数据（避免误伤人工已核对过的数据）
            sap_cell = ws.cell(row=row_idx, column=column_index_from_string(actual_sap_col))
            if (sap_cell.value is None or str(sap_cell.value).strip() == "") and sap_val is not None and not _is_nan(sap_val):
                sap_cell.value = sap_val

    # 高亮 + "是否有差异"标记列：按 highlight_field 配置的字段（一个或
    # 多个）逐行一致性，只要其中任意一个字段不一致（或者两边压根没按
    # 主键对上号），这一整行就标红，并且（如果配置了 diff_flag_col）在
    # 那一列写上标记文字
    highlight_fields = item.highlight_fields
    consistent_cols = [f"consistent_{f}" for f in highlight_fields if f"consistent_{f}" in detail.columns]
    want_highlight = bool(consistent_cols)

    diff_col_idx = None
    if item.diff_flag_col:
        diff_col_idx = column_index_from_string(item.diff_flag_col)
        header_cell = ws.cell(row=1, column=diff_col_idx)
        if header_cell.value is None or str(header_cell.value).strip() == "":
            header_cell.value = item.diff_flag_header

    if want_highlight or diff_col_idx is not None:
        cols_to_paint = sorted({
            column_index_from_string(resolved_field_cols[fc.name][0]) for fc in item.fields
        } | {
            column_index_from_string(resolved_field_cols[fc.name][1]) for fc in item.fields
        } | ({diff_col_idx} if (want_highlight and diff_col_idx is not None) else set()))

        for pos, (_, r) in enumerate(detail.iterrows()):
            row_idx = row_idx_by_pos[pos]

            is_mismatch = _row_is_mismatch(r, consistent_cols)

            if diff_col_idx is not None:
                ws.cell(row=row_idx, column=diff_col_idx).value = item.diff_flag_text if is_mismatch else None

            if want_highlight and is_mismatch:
                for col_idx in cols_to_paint:
                    cell = ws.cell(row=row_idx, column=col_idx)
                    cell.fill = MISMATCH_FILL
                    cell.font = Font(name=cell.font.name or "宋体", color=MISMATCH_FONT_COLOR)


def _row_is_mismatch(r, consistent_cols) -> bool:
    """判断明细表的某一行算不算"有差异"——标红和"是否有差异"标记列用的是
    同一套判断：
      - 两边压根没能按主键对上号（match_status 不是 MATCH_BOTH，也就是
        sap_only/aux_only）：这是最明显的一种差异，不管有没有配置
        highlight_field 都算
      - 两边对上号了：再看 highlight_field 配置的字段（consistent_cols）
        里有没有任意一个不一致；没配置 highlight_field 的稽核项
        （consistent_cols 为空）这一步永远判"一致"，只看上面那一条
    """
    if r.get("match_status") != MATCH_BOTH:
        return True
    if not consistent_cols:
        return False
    return not all(bool(r.get(c, True)) for c in consistent_cols)


def _is_nan(v) -> bool:
    try:
        return v != v  # NaN 的经典判定：NaN 不等于它自己
    except Exception:
        return False


# ----------------------------------------------------------------------------
# 汇总表：按配置把每个字段的稽核结论写进去
# ----------------------------------------------------------------------------

def write_summary_sheet(wb: openpyxl.Workbook, result: AuditResult) -> list:
    """
    把一个稽核项的字段级汇总结果，按它自己的 summary 配置
    （core.config.SummaryTargetConfig）写到对应的汇总表里：
      aux_col    = 辅助数据汇总值
      sap_col    = SAP数据汇总值（如果模板里原本就有数据，不覆盖，只在空的时候补）
      result_col = consistent_text / inconsistent_text（比如"一致/不一致"或"YES/NO"）
      autofill_on_consistent 里配置的列：一致时自动填对应文字（没配置就不碰）
      没被 autofill 到的其它列：始终不碰，留给人工填写

    返回一个 warnings 列表：每个找不到对应行的字段都会生成一条警告文字，
    由调用方（app.py）决定展示给用户看（而不是在这里直接崩溃），
    这样一个稽核项里某个字段对不上模板也不会影响其它字段正常写入。

    如果这个稽核项没有配置 summary（item.summary is None），直接跳过、
    不写任何东西、也不报错——不是每个稽核项都需要写汇总表。
    """
    item = result.item
    cfg: Optional[SummaryTargetConfig] = item.summary
    if cfg is None:
        return []

    if cfg.sheet not in wb.sheetnames:
        raise ReportWriteError(f"模板里找不到「{cfg.sheet}」sheet（稽核项「{item.name}」配置的汇总表），无法写入汇总结果")
    ws = wb[cfg.sheet]

    # 【2026-11 新增】不直接相信配置里 sap_col/aux_col 哪个在左哪个在右——
    # 按表头文字确认一次实际方向（见 core/loaders.py 的 resolve_sap_aux_
    # columns 说明）。这取代了以前只针对 POC 硬编码"强制改写表头文字"的
    # 做法：那种写法只是把表头文字摆正，并不会改变实际写入哪一列，碰到
    # 表头和数据顺序都反了的模板时没用；现在改成按表头判断实际该写哪一
    # 列，对所有稽核项统一生效，不需要再认 item.id 是不是 "poc"。
    actual_sap_col, actual_aux_col = resolve_sap_aux_columns(ws, cfg.sap_col, cfg.aux_col)
    aux_col_idx = column_index_from_string(actual_aux_col)
    sap_col_idx = column_index_from_string(actual_sap_col)
    result_col_idx = column_index_from_string(cfg.result_col)

    autofill_idx = {column_index_from_string(k): v for k, v in cfg.autofill_on_consistent.items()}

    warnings = []
    for fr in result.field_results:
        row = find_summary_row(ws, cfg.scope_col, cfg.label_col, item.name, fr.summary_label)
        if row is None:
            warnings.append(
                f"「{cfg.sheet}」表里没找到「{item.name} / {fr.summary_label}」对应的行，"
                f"这一条结果没有写入，请先在模板里补上这一行（或检查文字是否和配置一致）。"
            )
            continue

        ws.cell(row=row, column=aux_col_idx).value = fr.aux_value

        sap_cell = ws.cell(row=row, column=sap_col_idx)
        if sap_cell.value is None or str(sap_cell.value).strip() == "":
            sap_cell.value = fr.sap_value

        result_text = cfg.consistent_text if fr.consistent else cfg.inconsistent_text
        ws.cell(row=row, column=result_col_idx).value = result_text

        if fr.consistent:
            for col_idx, text in autofill_idx.items():
                ws.cell(row=row, column=col_idx).value = text
        # 不一致时 / 没配置 autofill 的列：始终不碰，留给人工填写

    return warnings


# ----------------------------------------------------------------------------
# 顶层入口：一次性把多个稽核项结果写回同一个 workbook
# ----------------------------------------------------------------------------

def write_all(wb: openpyxl.Workbook, results: Dict[str, AuditResult]) -> list:
    """
    对 audit_engine.run_all() 产出的每一个结果：
      - mode="split" 的稽核项：先 write_detail_sheet（把辅助数据写进明细表、
        标红不一致的行），再 write_summary_sheet（写汇总表）
      - mode="combined" 的稽核项：跳过 write_detail_sheet——这种稽核项的
        辅助数据本来就已经在模板明细表里了，没有"要写进去的新数据"；直接
        write_summary_sheet 就够了

    返回所有 write_summary_sheet 产生的警告文字汇总（明细表定位失败会直接抛
    ReportWriteError 中断——明细表找不到通常意味着配置写错了 sheet 名，
    这种问题应该尽早暴露，而不是被安静跳过）。
    """
    all_warnings = []
    for result in results.values():
        if result.item.mode == "split":
            write_detail_sheet(wb, result.item, result)
        all_warnings.extend(write_summary_sheet(wb, result))
    return all_warnings


def save_to_bytes(wb: openpyxl.Workbook) -> bytes:
    """把 workbook 存成内存里的字节流，方便 Streamlit 的下载按钮直接用。"""
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
