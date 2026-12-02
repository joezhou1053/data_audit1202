# -*- coding: utf-8 -*-
"""
core/loaders.py
-----------------
负责"读数据"这一步：
  1. 从 SAP 侧的 Excel 文件（不管是现在的《数据稽核模板》，还是以后单独的
     "SAP数据包"文件）读出某个 sheet 的几列数据。
  2. 从辅助系统的 CSV / Excel 文件读出数据，并处理常见的"脏数据"问题：
     - 编码问题（国内系统导出的 CSV 经常是 GBK/GB2312，不是 UTF-8）
     - 表头/数值前后多余的空格
     - 数字被当成文本读进来（比如带逗号的金额 "1,234.56"）

这个模块只管"读出干净的 DataFrame"，不负责匹配、不负责写回 Excel——
职责单一，方便以后要支持新的文件格式时，只改这一个文件。
"""
from __future__ import annotations

import io
from typing import Dict, List, Optional, Union

import openpyxl
import pandas as pd
from openpyxl.utils import column_index_from_string

# 尝试的编码顺序：国内常见 CSV 编码基本都能被这几个之一覆盖
_CSV_ENCODINGS = ["utf-8-sig", "utf-8", "gb18030", "gbk", "gb2312"]

FileLike = Union[str, bytes, io.BytesIO, "io.IOBase"]


def _clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """
    统一做一次基础清洗：去掉列名/字符串值前后空格，尝试把像数字的文本转成数字。

    注意：这里特意不用 `df[col].dtype == object` 去判断"是不是文本列"——
    pandas 2.x/3.x 引入了专门的字符串 dtype（显示成 "str"，不是传统的
    "object"），用 == object 判断会漏掉这种情况，导致该转成数字的金额列
    被当成文本保留，写回 Excel 时变成"文本型数字"（Excel 里会被当成普通
    文字，不能参与计算、靠右对齐都不对）。所以这里改成"不管当前是什么
    dtype，统一按文本处理一遍，能转数字的就转"，更稳妥、也不依赖 pandas
    版本。
    """
    df = df.copy()
    # 列名去空格
    df.columns = [str(c).strip() for c in df.columns]
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]):
            continue  # 已经是数字类型了，不需要再处理
        text = df[col].astype(str).str.strip()
        # 去掉金额里的千分位逗号，尝试转成数字；转不了的保持原样（可能本来就是文本，比如描述）
        stripped_comma = text.str.replace(",", "", regex=False)
        numeric_try = pd.to_numeric(stripped_comma, errors="coerce")
        # 只有当"几乎所有非空值"都能转成数字时，才认为这一列其实是数值列；
        # 否则保留清洗过空格的文本（比如"描述"这种本来就是文字的列）
        non_null = text.notna() & (text != "") & (text.str.lower() != "nan")
        if non_null.sum() > 0 and numeric_try[non_null].notna().mean() > 0.95:
            df[col] = numeric_try
        else:
            df[col] = text
    return df


def read_csv_robust(file_obj: FileLike, filename_hint: str = "") -> pd.DataFrame:
    """
    稳健地读取一个 CSV 文件：依次尝试几种常见编码，直到成功为止。

    file_obj 可以是文件路径字符串，也可以是 Streamlit 上传控件给的文件对象
    （本质是个 BytesIO）。因为文件对象只能"读一次指针"，所以每次重试前都要把
    指针 seek(0) 回到开头。
    """
    last_err = None
    for enc in _CSV_ENCODINGS:
        try:
            if hasattr(file_obj, "seek"):
                file_obj.seek(0)
            df = pd.read_csv(file_obj, encoding=enc, dtype=str)
            return _clean_dataframe(df)
        except (UnicodeDecodeError, UnicodeError) as e:
            last_err = e
            continue
    raise ValueError(
        f"读取 CSV 文件 {filename_hint!r} 失败：尝试了编码 {_CSV_ENCODINGS} 都无法正确解码，"
        f"请确认文件编码，或联系辅助系统导出方。原始错误：{last_err}"
    )


def read_table_any(file_obj: FileLike, filename: str) -> pd.DataFrame:
    """
    根据文件名后缀自动选择读取方式：.csv 走 read_csv_robust，
    .xlsx/.xls 走 pandas.read_excel（读第一个 sheet）。
    辅助系统以后可能给 CSV，也可能偶尔给 Excel，这里都兼容。
    """
    lower = filename.lower()
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)
    if lower.endswith(".csv"):
        return read_csv_robust(file_obj, filename)
    elif lower.endswith((".xlsx", ".xls")):
        df = pd.read_excel(file_obj, dtype=str)
        return _clean_dataframe(df)
    else:
        raise ValueError(f"不支持的文件类型：{filename}（目前只支持 .csv / .xlsx / .xls）")


def _classify_header_side(text) -> Optional[str]:
    """
    判断表头文字写的是 SAP 那一侧还是辅助/MSS 那一侧：
      - 含有 "SAP"（大小写不敏感）或 "财辅"（POC 稽核项对财务辅助系统的
        称呼）-> 'sap'
      - 含有 "辅助" 或 "MSS"（大小写不敏感）-> 'aux'
      - 两种字样都没有（比如老模板的表头就是纯字段名"子项目"/"描述"，
        没有这种前缀/标签）-> None，调用方这时候应该直接相信配置里写的
        sap_col/aux_col，不要瞎猜。
    """
    if text is None:
        return None
    t = str(text).strip()
    if not t:
        return None
    lower = t.lower()
    if "sap" in lower or "财辅" in t:
        return "sap"
    if "辅助" in t or "mss" in lower:
        return "aux"
    return None


def resolve_sap_aux_columns(ws, configured_sap_col: str, configured_aux_col: str, header_row: int = 1) -> tuple:
    """
    【2026-11 新增】不完全相信 audit_items.yaml 里配置的 sap_col/aux_col
    左右顺序——现实中 SAP 系统提供的模板，SAP 数据"通常"在左、辅助数据
    "通常"在右，但不是每次都这样，偶尔会反过来；而且有的模板表头只是纯
    字段名（没有任何"SAP"/"辅助"字样），这时候左右顺序只能相信配置。

    这个函数在实际读/写数据之前，先去配置的 sap_col / aux_col 这两列的
    表头文字确认一下方向：
      - 如果配置认为是 SAP 的那一列，表头却写着"辅助"/"MSS"字样；并且
        配置认为是辅助的那一列，表头却写着"SAP"/"财辅"字样——说明这次
        模板的实际左右顺序跟配置反了，返回互换后的列字母，按表头实际
        说的来写/读。
      - 否则（表头没有这种字样、只写了纯字段名，或者表头方向本来就跟
        配置一致）原样返回配置的列字母——表头看不出含义的时候，不要
        瞎猜，相信配置就好。

    用在两个场景：① 汇总表（PS / SAP Summary 等）：整张表一般只有一对
    aux_col/sap_col，判断一次就够。② 明细表：每个字段各自有一对
    sap_col/aux_col，调用方应该对每个字段分别调用一次——这样哪怕某次
    模板里出现"不同字段左右顺序不统一"这种极端情况，也能各自识别对，
    不会因为"只按第一个字段的方向判断，其它字段跟着套"而对其它字段判错。
    """
    sap_idx = column_index_from_string(configured_sap_col)
    aux_idx = column_index_from_string(configured_aux_col)
    sap_header_side = _classify_header_side(ws.cell(row=header_row, column=sap_idx).value)
    aux_header_side = _classify_header_side(ws.cell(row=header_row, column=aux_idx).value)
    if sap_header_side == "aux" and aux_header_side == "sap":
        return configured_aux_col, configured_sap_col
    return configured_sap_col, configured_aux_col


def read_sap_sheet(
    file_obj: FileLike,
    sheet_name: str,
    columns: List[str],
) -> pd.DataFrame:
    """
    从 SAP 数据包 Excel 文件里，读出指定 sheet 的指定几列（按表头列名取，
    不按位置取，更不容易因为 SAP 导出时列顺序变化而读错）。

    columns 是我们在 audit_items.yaml 里配置的期望列名列表，如果 sheet 里
    缺少某一列，会直接抛出清楚的错误，而不是悄悄返回错误数据。
    """
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)
    xls = pd.ExcelFile(file_obj)
    if sheet_name not in xls.sheet_names:
        raise ValueError(
            f"SAP 数据包里找不到名为「{sheet_name}」的 sheet，"
            f"实际包含的 sheet 有：{xls.sheet_names}"
        )
    df = xls.parse(sheet_name, dtype=str)
    df = _clean_dataframe(df)
    missing = [c for c in columns if c not in df.columns]
    if missing:
        raise ValueError(
            f"SAP 数据包「{sheet_name}」sheet 里缺少配置要求的列：{missing}，"
            f"实际列名有：{list(df.columns)}"
        )
    return df[columns]


def detect_item_for_file(df: pd.DataFrame, items, filename: str = "") -> tuple:
    """
    根据一份辅助系统数据的表头（必要时再加上文件名），猜它属于哪个配置好
    的稽核项。

    第一步，做法很简单：拿 DataFrame 的列名集合，跟每个稽核项配置里
    aux_source.match_columns 比较重合度（交集大小），选重合度最高的那个。

    返回 (None, score) 交给界面提示用户手动选择的情况有三种：
      - 所有稽核项重合度都是 0（一个列名都对不上）
      - 最高分的那个稽核项重合度太低（见下面 MIN_CONFIDENT_SCORE 的说明），
        不足以让程序"有把握"地自动选中——比如两个不同稽核项的辅助数据表头
        刚好有一两个同名的列（这种情况真实发生过：某个稽核项的CSV里有一列
        叫 "projcode"，刚好另一个稽核项的 match_columns 里也有同名的列，
        如果只比较"有没有重合"，哪怕只重合1列也会被当成"识别成功"，容易
        选错。所以这里额外要求重合度至少达到 MIN_CONFIDENT_SCORE，只有一两
        个列碰巧同名、但其它列完全对不上的情况不会被误判为"自动识别成功"）。
      - 【2026-10 新增】有两个或以上稽核项，重合度打了平手，而且都达到了
        "有把握"的门槛——比如"资本主项目"和"资本子项目"的 MSS 导出 CSV
        表头完全一样（都是 projcode/projname/investsum），3个列全部重合，
        光看表头真的没法区分是哪个稽核项。这时候会尝试用上传文件的文件名
        去匹配每个候选稽核项的 aux_source.filename_hints（比如文件名里有
        没有"主项目"或"子项目"字样）：如果平手的几个候选里，只有一个的
        filename_hints 命中了文件名，就选它（哪怕列名打平手，文件名能
        确认选对）；如果零个或者一个以上命中（比如文件名完全没提示，或者
        凑巧文件名里"主项目""子项目"两个字样都有），还是分不清，交给用户
        在界面上手动选——宁可"认不出来"让人工确认，也不要在真分不清的时候
        随便选一个凑数。

    返回: (matched_item 或 None, 重合的列数)
    """
    MIN_CONFIDENT_SCORE = 2  # 至少要同时对上这么多个列名，才算"有把握"自动识别

    cols = set(df.columns)
    # 用 (item, score) 的列表而不是 {item: score} 的字典——AuditItemConfig
    # 是普通 dataclass（没有 frozen=True），实例本身不可哈希，不能当字典的键。
    scored = [
        (item, len(cols & set(item.aux_source.match_columns)))
        for item in items
        if item.aux_source is not None
    ]

    if not scored:
        return None, 0

    best_score = max(s for _, s in scored)
    candidates = [it for it, s in scored if s == best_score]

    required = min(MIN_CONFIDENT_SCORE, len(candidates[0].aux_source.match_columns))
    if best_score < required:
        return None, best_score

    if len(candidates) == 1:
        return candidates[0], best_score

    # 列名重合度打了平手：尝试用文件名里的 filename_hints 打破平手
    filename_matches = [
        it for it in candidates
        if it.aux_source.filename_hints
        and any(hint in filename for hint in it.aux_source.filename_hints)
    ]
    if len(filename_matches) == 1:
        return filename_matches[0], best_score

    # 文件名也分不清（没配置提示词 / 一个都没命中 / 命中了不止一个）：
    # 交给界面提示用户手动选择，不瞎猜
    return None, best_score


def _read_detail_one_side(file_obj: FileLike, item, which: str) -> pd.DataFrame:
    """
    直接从《数据稽核模板》的明细表（item.detail_sheet）里，把某一侧
    （which="sap" 或 "aux"）已经填好的列读出来，按 item.fields 的字段名
    命名。读 SAP 侧用每个字段的 sap_col，读辅助系统侧用每个字段的 aux_col。

    判断"这一行到底有没有数据"的办法：看这一侧第一个字段（item.fields[0]）
    对应的那一列是否非空——这跟手工核对时的做法一致（比如"Asset Transfer
    - EO Data" sheet 里，看 A 列是否有值来判断这一行是不是一条 SAP 记录，
    看 J 列是否有值来判断是不是一条辅助系统记录）。两侧的行数、行的先后
    顺序完全不需要对齐，这正是为什么要用 matcher.match_frames 按主键去对
    而不是按行号对的原因。

    之所以不直接用 pandas.read_excel(usecols=...)，是因为当 sap_col/aux_col
    不是连续的几列时，pandas 的 usecols 会按它在表格里出现的顺序返回结果，
    不一定跟我们传入的顺序一致，容易把列名对错；用 openpyxl 按字母精确取
    某一列，就不会有这个问题。

    item 的类型是 core.config.AuditItemConfig，这里不在类型注解里写出来，
    是为了避免 loaders.py 和 config.py 产生循环 import（loaders 不强依赖
    config 的具体类型）。
    """
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)
    wb = openpyxl.load_workbook(file_obj, data_only=True)
    if item.detail_sheet not in wb.sheetnames:
        raise ValueError(
            f"模板里找不到明细表 sheet「{item.detail_sheet}」，"
            f"模板现有 sheet：{wb.sheetnames}"
        )
    ws = wb[item.detail_sheet]

    # 【2026-11 新增】不直接相信配置里 sap_col/aux_col 哪个在左哪个在右——
    # 按每个字段自己的表头文字确认一次方向（见 resolve_sap_aux_columns 的
    # 说明）。老模板表头没有"SAP"/"辅助"字样时，这里会原样沿用配置，
    # 行为和以前完全一样。
    side_idx = 0 if which == "sap" else 1
    col_indices = {}
    for fc in item.fields:
        resolved = resolve_sap_aux_columns(ws, fc.sap_col, fc.aux_col)
        col_indices[fc.name] = column_index_from_string(resolved[side_idx])

    anchor_col_idx = col_indices[item.fields[0].name]

    rows = []
    for row in range(2, ws.max_row + 1):
        anchor_val = ws.cell(row=row, column=anchor_col_idx).value
        if anchor_val is None or str(anchor_val).strip() == "":
            continue
        record = {name: ws.cell(row=row, column=idx).value for name, idx in col_indices.items()}
        rows.append(record)

    df = pd.DataFrame(rows, columns=[fc.name for fc in item.fields])
    return _clean_dataframe(df)


def read_detail_sap_side(file_obj: FileLike, item) -> pd.DataFrame:
    """从模板明细表里读 SAP 侧数据（sap_col 那几列）。适用于所有模式
    （split / combined），因为不管哪种模式，SAP 数据都已经预先在模板里了。"""
    return _read_detail_one_side(file_obj, item, "sap")


def read_detail_aux_side(file_obj: FileLike, item) -> pd.DataFrame:
    """从模板明细表里读辅助系统侧数据（aux_col 那几列）。

    只在 item.mode == "combined" 时才会用到这个函数——这种稽核项的辅助
    系统数据已经跟 SAP 数据一起填在同一张明细表里了（比如"Asset Transfer
    - EO Data" sheet 左边是 SAP 数据、右边是辅助系统/MSS 数据），不需要
    用户另外上传 CSV/Excel，直接从模板里读两边就够了。"""
    return _read_detail_one_side(file_obj, item, "aux")


def read_sap_package_side(file_obj: FileLike, item) -> pd.DataFrame:
    """
    【面向未来】当 SAP 改成提供单独打包的多 sheet Excel 文件时，从这份文件
    里按 item.sap_source 配置（sheet + 列名列表）读出数据，并把列名统一改
    成 item.fields 里的内部字段名（跟 standardize_aux_columns 做的事情
    类似，只是针对 SAP 包这一侧）。

    注意：item.sap_source.columns 的顺序必须跟 item.fields 的顺序一一对应
    （这是 audit_items.yaml 里配置的约定，README 里有说明）。
    """
    if item.sap_source is None:
        raise ValueError(f"稽核项「{item.name}」没有配置 sap_source，无法从 SAP 数据包读取数据")
    df = read_sap_sheet(file_obj, item.sap_source.sheet, item.sap_source.columns)
    rename_map = dict(zip(item.sap_source.columns, [fc.name for fc in item.fields]))
    return df.rename(columns=rename_map)


def standardize_aux_columns(df: pd.DataFrame, column_map: dict) -> pd.DataFrame:
    """
    把辅助系统 CSV 里原始的列名（比如 projcode/projname/investsum），
    按 audit_items.yaml 里 aux_source.column_map 的映射关系，
    改成我们内部统一使用的字段名（比如 子项目/描述/总预算）。

    这样后面 matcher.py 就不用关心辅助系统原始列到底叫什么名字了。

    【2026-11 新增】column_map 支持"别名"——同一个内部字段名，可以在
    column_map 里配好几个候选源列名（比如资本主项目：itemcode 和
    projcode 都映射到"主项目"）。写法上完全不需要新的配置语法，就是
    普通的 YAML/Python 字典，同一个 value（内部字段名）出现好几次，
    对应不同的 key（候选源列名）就行——这里按 value（字段名）把
    column_map 的 key 分组，再去实际 CSV 表头里查"这个字段的几个候选
    列名里，到底出现了哪一个"：
      - 一个都没出现：这个字段缺失，报错（消息里列出所有候选列名）。
      - 不止一个同时出现（比如同一份 CSV 里 itemcode 和 projcode 两列
        都有）：说明文件选错了，或者这组别名配置本身有歧义，报错而不
        是悄悄选一个瞎猜。
      - 刚好出现一个：用它。
    没有配别名（每个字段只对应一个候选列名）的稽核项，行为跟以前完全
    一样。
    """
    candidates_by_field: Dict[str, List[str]] = {}
    for src_col, field_name in column_map.items():
        candidates_by_field.setdefault(field_name, []).append(src_col)

    rename_map: Dict[str, str] = {}
    for field_name, candidates in candidates_by_field.items():
        present = [c for c in candidates if c in df.columns]
        if not present:
            raise ValueError(
                f"辅助数据文件里缺少字段「{field_name}」：期望的列名"
                + ("（任选其一）" if len(candidates) > 1 else "")
                + f"是 {candidates}，实际列名有：{list(df.columns)}，"
                f"请检查文件是否选对了，或者 audit_items.yaml 里 column_map 配置是否需要更新。"
            )
        if len(present) > 1:
            raise ValueError(
                f"辅助数据文件里字段「{field_name}」同时出现了好几个候选列名 {present}，"
                f"不知道该用哪一个——这通常说明文件选错了（混进了别的来源的数据），"
                f"或者 audit_items.yaml 里这个字段的别名配置本身有歧义，请检查。"
            )
        rename_map[present[0]] = field_name

    return df[list(rename_map.keys())].rename(columns=rename_map)
