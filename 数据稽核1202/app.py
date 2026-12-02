# -*- coding: utf-8 -*-
"""
app.py
--------
GUI 主程序入口（Streamlit）。

运行方式（在项目根目录下，VS Code 的集成终端里）：
    streamlit run app.py

这个文件只负责"界面交互"：接收用户上传的文件、调用 core/ 里的函数做实际
计算、把结果摆给用户看、提供下载。真正的业务逻辑（怎么匹配、怎么判断
一致性、怎么写回 Excel）都在 core/ 目录下，这个文件里不应该出现
"自己算一遍一致不一致"这种逻辑——这是故意的分层，方便以后换界面技术栈时
core/ 不用动。

【2026-10 更新说明】新增了对 mode="combined" 稽核项的支持（比如"Asset
Transfer - EO Data"）：这类稽核项的 SAP 数据和辅助系统（MSS）数据已经
同时填在模板同一张明细表里了，不需要用户另外上传任何文件。所以界面上：
  - 第②步"确认辅助数据文件对应的稽核项"只会列出 mode="split" 的稽核项
    （需要用户上传文件的那些），combined 模式的稽核项不会出现在这里。
  - 第③步会自动把所有 mode="combined" 的稽核项也算进"本次要执行的稽核项"
    （只要主模板上传了就行，不需要额外文件），并在页面上提示清楚。
"""
from __future__ import annotations

import io
import pathlib
import traceback

import openpyxl
import pandas as pd
import streamlit as st

from core.audit_engine import AuditResult, run_audit_item
from core.config import AuditItemConfig, ConfigError, load_audit_items
from core.loaders import (
    detect_item_for_file,
    read_detail_aux_side,
    read_detail_sap_side,
    read_sap_package_side,
    read_table_any,
    standardize_aux_columns,
)
from core.report_writer import ReportWriteError, save_to_bytes, write_all
from core.poc import prepare_mlc_frames, prepare_poc_frames, resolve_poc_detail_sheet

ROOT = pathlib.Path(__file__).resolve().parent
CONFIG_PATH = ROOT / "config" / "audit_items.yaml"

# 【2026-12 新增】"财辅类"稽核项：模板里左侧是财辅数据、右侧是辅助系统
# 数据，界面上的措辞（"财辅数据"/"财辅系统侧"）、组合锚点导出没有独立行
# 项目 ID 需要专门的 prepare_*_frames() 校验，这几点 POC 和 MLC 是完全
# 一样的——这里统一列一个集合，下面所有"只对 POC 特殊处理"的地方，但凡
# 是"措辞"这一类（不是"POC 专属的月度 sheet 定位"这种真正只有 POC 才有
# 的机制），都跟着这个集合走，以后再加同类稽核项，只需要在这里加一个 id。
FINANCE_STYLE_ITEM_IDS = {"poc", "mlc"}

st.set_page_config(page_title="SAP / 辅助系统 数据稽核工具", layout="wide")


# ----------------------------------------------------------------------------
# 加载配置（出错时直接在页面上提示，不往下走）
# ----------------------------------------------------------------------------

try:
    AUDIT_ITEMS = load_audit_items(CONFIG_PATH)
except ConfigError as e:
    st.error(f"配置文件 config/audit_items.yaml 有问题，无法启动：\n\n{e}")
    st.stop()

ITEMS_BY_ID = {it.id: it for it in AUDIT_ITEMS}
SPLIT_ITEMS = [it for it in AUDIT_ITEMS if it.mode == "split"]
COMBINED_ITEMS = [it for it in AUDIT_ITEMS if it.mode == "combined"]


# ----------------------------------------------------------------------------
# 侧边栏：说明 + 已配置的稽核项一览
# ----------------------------------------------------------------------------

with st.sidebar:
    st.header("📋 已配置的稽核项")
    for item in AUDIT_ITEMS:
        with st.expander(item.name):
            st.write(item.description or "（没有写说明）")
            mode_label = "🔗 combined（数据已同在模板里，自动执行）" if item.mode == "combined" else "📎 split（需要上传辅助数据文件）"
            st.caption(mode_label)
            sheet_label = (
                "POC（新模板固定叫这个名字；旧归档文件按「月度POC稽核-YYYY-MM」自动定位）"
                if item.id == "poc" else item.detail_sheet
            )
            st.caption(f"明细表：{sheet_label}　｜　主键：{'、'.join(item.key_fields)}")
            if item.summary:
                st.caption(f"结果写入：「{item.summary.sheet}」表")
    st.divider()
    st.caption(
        "想新增稽核项？不用改代码，编辑 `config/audit_items.yaml` 照着已有的例子加一段就行，"
        "详见项目里的 README.md「如何新增稽核项」一节。"
    )


# ----------------------------------------------------------------------------
# 标题
# ----------------------------------------------------------------------------

st.title("📊 SAP / 辅助系统 数据稽核工具")
st.caption("把来源系统数据和辅助系统数据对一遍，自动填写稽核结果；POC 的 A:H 为财辅系统数据，J:Q 为辅助系统数据写入区。")


# ----------------------------------------------------------------------------
# 第一步：上传文件
# ----------------------------------------------------------------------------

st.header("① 上传数据文件")

col1, col2 = st.columns(2)
with col1:
    template_file = st.file_uploader(
        "数据稽核模板（必需，.xlsx）",
        type=["xlsx"],
        help="就是最终要填写稽核结果的那份 Excel 模板文件。",
    )
with col2:
    sap_package_file = st.file_uploader(
        "SAP 数据包（可选，.xlsx）",
        type=["xlsx"],
        help=(
            "如果模板里 SAP 那几列已经是填好的，这里不用上传，"
            "工具会直接用模板里现有的 SAP 数据。"
            "只有当 SAP 系统改成单独提供一份打包好的多 sheet Excel 文件时，"
            "才需要在这里上传，工具会用它来刷新/重建模板里的 SAP 数据列。"
            "（combined 模式的稽核项不支持这个选项，因为它们的 SAP 数据固定"
            "从模板明细表里读。）"
        ),
    )

aux_files = st.file_uploader(
    "辅助系统数据文件（可多选，.csv 或 .xlsx）",
    type=["csv", "xlsx"],
    accept_multiple_files=True,
    help="辅助系统给的数据，通常是多份 CSV，每份对应一类稽核项。"
         "（只有下面列出的 split 模式稽核项才需要这个；combined 模式的稽核项"
         "不需要上传任何辅助文件。）",
)

if not template_file:
    st.info("先上传主模板文件才能继续。")
    st.stop()

if COMBINED_ITEMS:
    st.success(
        "✅ 以下稽核项的数据已经同时在模板里了，不需要上传辅助文件，上传好主模板后会自动执行："
        + "、".join(f"「{it.name}」" for it in COMBINED_ITEMS)
    )


# ----------------------------------------------------------------------------
# 第二步：识别每份辅助数据文件对应哪个稽核项（自动识别 + 手动纠正）
# 只针对 mode="split" 的稽核项——combined 模式不需要上传文件，不会出现在这里
# ----------------------------------------------------------------------------

st.header("② 确认辅助数据文件对应的稽核项")

# {item_id: (uploaded_file, 标准化后的DataFrame)}
aux_df_by_item: dict[str, pd.DataFrame] = {}
aux_file_errors: list[str] = []

if not SPLIT_ITEMS:
    st.caption("当前没有配置任何需要上传辅助文件的稽核项，跳过这一步。")
elif not aux_files:
    st.info("还没有上传辅助系统数据文件。")
else:
    item_name_options = ["（不使用这份文件）"] + [it.name for it in SPLIT_ITEMS]

    for f in aux_files:
        try:
            raw_df = read_table_any(f, f.name)
        except Exception as e:  # noqa: BLE001 —— 读文件失败要让用户看到具体原因，不能悄悄跳过
            aux_file_errors.append(f"「{f.name}」读取失败：{e}")
            continue

        detected_item, score = detect_item_for_file(raw_df, SPLIT_ITEMS, filename=f.name)
        default_idx = (
            item_name_options.index(detected_item.name) if detected_item and score > 0 else 0
        )

        c1, c2, c3 = st.columns([2, 1, 2])
        with c1:
            st.write(f"📄 `{f.name}`")
            st.caption(f"列名：{', '.join(raw_df.columns[:6])}{' ...' if len(raw_df.columns) > 6 else ''}")
        with c2:
            if detected_item and score > 0:
                st.caption(f"自动识别：{detected_item.name}（{score}个列名匹配）")
            else:
                st.caption("⚠️ 自动识别不出来，请手动选择")
        with c3:
            chosen_name = st.selectbox(
                "对应稽核项", item_name_options, index=default_idx,
                key=f"map_{f.name}", label_visibility="collapsed",
            )

        if chosen_name == "（不使用这份文件）":
            continue
        chosen_item = next(it for it in SPLIT_ITEMS if it.name == chosen_name)
        if chosen_item.aux_source is None:
            st.warning(f"稽核项「{chosen_item.name}」没有配置 aux_source，无法使用这份文件。")
            continue
        try:
            std_df = standardize_aux_columns(raw_df, chosen_item.aux_source.column_map)
        except Exception as e:  # noqa: BLE001
            aux_file_errors.append(f"「{f.name}」对应到「{chosen_item.name}」时列名对不上：{e}")
            continue

        if chosen_item.id in aux_df_by_item:
            st.warning(
                f"稽核项「{chosen_item.name}」已经有一份文件对应了，"
                f"「{f.name}」会覆盖之前的选择（如果这不是你想要的，请检查上面的下拉选择）。"
            )
        aux_df_by_item[chosen_item.id] = std_df

for err in aux_file_errors:
    st.error(err)


# ----------------------------------------------------------------------------
# 第三步：执行稽核
# ----------------------------------------------------------------------------

st.header("③ 执行稽核")

ready_split_items = [it for it in SPLIT_ITEMS if it.id in aux_df_by_item]
ready_items = ready_split_items + COMBINED_ITEMS  # combined 模式只要主模板在就绪

if not ready_items:
    st.info("至少要有一份辅助数据文件成功对应到某个稽核项，才能开始稽核。")
    st.stop()

st.write(f"本次将执行 **{len(ready_items)}** 个稽核项：{', '.join(it.name for it in ready_items)}")
if any(it.id == "poc" for it in ready_items):
    st.info(
        "POC 数据方向：模板 A:H = 财辅系统数据；上传的辅助系统文件会按组合锚点匹配，并写入模板 J:Q。"
        "匹配锚点：WBS + PO NO. + completedtotal + 加成率。辅助系统导出列会自动映射："
        "projcode→WBS、addrate→加成率、rfpreferencenocost→成本报账单号、"
        "rfpbillstatuscost→成本报账状态、rfpreferencenorevenue→收入报账单号、"
        "rfpbillstatusrevenue→收入报账状态；PO NO.、completedtotal 同名对应。"
    )
if any(it.id == "mlc" for it in ready_items):
    st.info(
        "MLC 数据方向：模板 A:I = 财辅系统数据；上传的辅助系统文件会按组合锚点匹配，并写入模板 K:S。"
        "匹配锚点：WBS + 加成率 + Contract No. + Income Amount + Cost Amount。辅助系统导出列会自动映射："
        "projcode→WBS、addrate→加成率、contractcode→Contract No.、"
        "totalmaeaftermarkup→Income Amount、servicefee→Cost Amount、"
        "rfpreferencenocost→成本报账单号、rfpbillstatuscost→成本报账状态、"
        "rfpreferencenorevenue→收入报账单号、rfpbillstatusrevenue→收入报账状态"
        "（contractcurrency 这一列财辅模板没有对应字段，会被忽略）。"
    )

run_clicked = st.button("🚀 开始稽核", type="primary")

if run_clicked:
    results: dict[str, AuditResult] = {}
    run_errors: list[str] = []

    for item in ready_items:
        try:
            if item.id == "poc":
                # POC 是月度工作簿，sheet 名通常随月份变化。优先用上传文件名
                # 精确定位；否则仅在存在唯一 POC 月度 sheet 时自动选择。
                template_file.seek(0)
                meta_wb = openpyxl.load_workbook(template_file, read_only=True, data_only=True)
                try:
                    item.detail_sheet = resolve_poc_detail_sheet(
                        meta_wb.sheetnames, getattr(template_file, "name", "")
                    )
                finally:
                    meta_wb.close()
                    template_file.seek(0)

            if item.mode == "combined":
                # combined 模式：SAP 数据和辅助系统数据都直接从模板同一张
                # 明细表里读（两边各自按自己的"锚点列"非空来判断行是否有效，
                # 不要求两边行号对齐），不涉及用户上传的辅助文件。
                sap_df = read_detail_sap_side(template_file, item)
                aux_df = read_detail_aux_side(template_file, item)
            else:
                if sap_package_file is not None and item.sap_source is not None:
                    sap_df = read_sap_package_side(sap_package_file, item)
                else:
                    sap_df = read_detail_sap_side(template_file, item)
                aux_df = aux_df_by_item[item.id]
            if item.id == "poc":
                # POC 的金额和加成率都参与明细锚点：金额先按分标准化、加成率
                # 统一数字文本格式，再校验四字段组合锚点唯一，避免多对多错配。
                sap_df, aux_df = prepare_poc_frames(sap_df, aux_df)
            if item.id == "mlc":
                # MLC 跟 POC 同理（见 core/poc.prepare_mlc_frames 的说明），
                # 只是组合锚点多了一个金额字段（Income/Cost Amount 分开）。
                sap_df, aux_df = prepare_mlc_frames(sap_df, aux_df)
            result = run_audit_item(item, sap_df, aux_df)
            results[item.id] = result
        except Exception as e:  # noqa: BLE001 —— 一个稽核项算错不能拖垮其它项
            run_errors.append(f"稽核项「{item.name}」计算失败：{e}\n{traceback.format_exc(limit=2)}")

    write_warnings: list[str] = []
    result_bytes = None
    if results:
        try:
            wb = openpyxl.load_workbook(template_file)
            write_warnings = write_all(wb, results)
            result_bytes = save_to_bytes(wb)
        except ReportWriteError as e:
            run_errors.append(f"写回模板失败：{e}")

    st.session_state["audit_results"] = results
    st.session_state["audit_errors"] = run_errors
    st.session_state["audit_warnings"] = write_warnings
    st.session_state["result_bytes"] = result_bytes


# ----------------------------------------------------------------------------
# 第四步：结果预览 + 下载
# ----------------------------------------------------------------------------

if "audit_results" in st.session_state:
    for err in st.session_state["audit_errors"]:
        st.error(err)
    for warn in st.session_state["audit_warnings"]:
        st.warning(warn)

    results = st.session_state["audit_results"]
    if results:
        st.header("④ 稽核结果预览")

        for item_id, result in results.items():
            ok = result.all_consistent
            icon = "✅" if ok else "⚠️"
            with st.expander(f"{icon} {result.item.name}", expanded=not ok):
                if result.item.id in FINANCE_STYLE_ITEM_IDS:
                    primary_label, secondary_label = "财辅数据", "辅助系统数据"
                    primary_side, secondary_side = "财辅系统侧", "辅助系统侧"
                else:
                    primary_label, secondary_label = "SAP数据", "辅助系统数据（MSS）"
                    primary_side, secondary_side = "SAP侧", "辅助系统侧"

                summary_rows = [
                    {
                        "稽核内容": fr.summary_label,
                        primary_label: fr.sap_value,
                        secondary_label: fr.aux_value,
                        "结果": (result.item.summary.consistent_text if result.item.summary else "一致")
                                if fr.consistent
                                else (result.item.summary.inconsistent_text if result.item.summary else "不一致"),
                    }
                    for fr in result.field_results
                ]
                st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)

                st.caption(
                    f"匹配情况：{primary_side} {result.match.sap_count} 条，{secondary_side} {result.match.aux_count} 条，"
                    f"两边都匹配上 {result.match.matched_count} 条。"
                    + (f"　｜　主键：{'、'.join(result.item.key_fields)}" if result.item.is_composite_key else "")
                )
                if result.item.id in FINANCE_STYLE_ITEM_IDS:
                    primary_missing_label = "只有财辅系统有、辅助系统缺失的记录"
                    secondary_missing_label = "只有辅助系统有、财辅系统缺失的记录"
                else:
                    primary_missing_label = "只有 SAP 有、辅助系统缺失的记录"
                    secondary_missing_label = "只有辅助系统有、SAP 缺失的记录"
                if result.match.sap_only_keys:
                    st.warning(f"{primary_missing_label}（{len(result.match.sap_only_keys)}条）：" +
                               "、".join(result.match.sap_only_keys[:20]) +
                               ("…" if len(result.match.sap_only_keys) > 20 else ""))
                if result.match.aux_only_keys:
                    st.warning(f"{secondary_missing_label}（{len(result.match.aux_only_keys)}条）：" +
                               "、".join(result.match.aux_only_keys[:20]) +
                               ("…" if len(result.match.aux_only_keys) > 20 else ""))

                mismatch_keys = result.mismatch_keys
                if mismatch_keys:
                    highlight_fields = result.item.highlight_fields
                    st.write(f"🔺 逐条比对中有 **{len(mismatch_keys)}** 条「{'、'.join(highlight_fields)}」"
                              "字段不一致（已在导出的明细表里标红高亮）：")
                    detail = result.detail_df
                    show_cols = result.item.key_fields + [
                        c for fc in result.item.fields
                        for c in (f"sap_{fc.name}", f"aux_{fc.name}")
                        if c in detail.columns
                    ]
                    consistent_cols = [f"consistent_{f}" for f in highlight_fields if f"consistent_{f}" in detail.columns]
                    mismatch_mask = ~detail[consistent_cols].fillna(False).all(axis=1)
                    mismatch_df = detail.loc[mismatch_mask, show_cols].copy()
                    if result.item.id in FINANCE_STYLE_ITEM_IDS:
                        mismatch_df = mismatch_df.rename(columns={
                            **{f"sap_{fc.name}": f"财辅数据_{fc.name}" for fc in result.item.fields},
                            **{f"aux_{fc.name}": f"辅助系统数据_{fc.name}" for fc in result.item.fields},
                        })
                    st.dataframe(mismatch_df, use_container_width=True, hide_index=True)

        if st.session_state["result_bytes"]:
            st.header("⑤ 下载稽核结果")
            st.download_button(
                "⬇️ 下载已填写的稽核结果文件",
                data=st.session_state["result_bytes"],
                file_name="数据稽核结果.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
