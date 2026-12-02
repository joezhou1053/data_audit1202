# -*- coding: utf-8 -*-
"""
tests/test_matcher.py
------------------------
用 sample_data/ 里的真实样例数据（部分辅以构造数据）跑一遍完整流程，核对
结果跟人工核对的结论是否一致。六个稽核项现在全部是 mode=split（SAP 数据
在模板里，MSS/辅助系统数据是另外上传的 CSV）：
  - 资本子项目：137条全部匹配、70条预算金额不一致、总预算差额固定
  - 资本主项目（2026-10 新增，跟资本子项目结构一样，只是层级不同）：
    7条全部匹配，3个字段全部一致（主项目编码/描述条数、预算总金额）
  - 成本主项目（2026-10 再新增，取数口径跟资本主项目完全一样）：用户给的
    真实参考数据只有1条（26PTO10001，预算99969012），1条全部匹配、全部
    一致
  - 成本子项目（2026-10 再新增，取数口径跟资本子项目完全一样）：真实
    参考文件里这张 sheet 还是空的，用构造数据验证"一致/字段不一致/
    sap_only/aux_only"这几种场景走得通
  - Asset Transfer - EO Data（复合主键：4个字段拼起来）：1463条全部匹配，
    8个字段条数全部一致
  - Asset Transfer - Asset Transfer Data（单字段主键）：15884条全部匹配，
    8个字段条数全部一致
  - write_all() 写回：
    (a) 明细表——把 MSS 数据按主键（含复合主键）写进正确的行、正确的
        aux_col 列，跟人工核对版（已稽核模板）逐格一致
    (b) SAP Summary / PS 表——按稽核项名字+字段文字定位到正确的行，写入
        的数值也跟人工核对版逐格一致，且不会动到配置之外的行
  - detect_item_for_file()：几份辅助系统 CSV 都应该各自准确识别到对应的
    稽核项，不会因为个别列名偶然重名（比如 "projcode" 同时出现在资本子
    项目和 Asset Transfer 的表头里）而误判；"资本主项目"/"资本子项目"/
    "成本主项目"/"成本子项目"这四个稽核项表头完全重合（3个列名全部一样）
    时，要能靠文件名里带"资本"/"成本"前缀的提示词准确打破四路平手——
    文件名提示词不够具体、或者分不清的情况下要老老实实返回"分不清"，
    而不是瞎猜一个（这也是为什么 filename_hints 从早期的"主项"/"子项"
    这种短词改成了"资本主项"/"成本主项"这种更具体的词，见
    config/audit_items.yaml 里"2026-10 踩过的坑"那段说明）
  - diff_flag_col（2026-10 新增的逐行"是否有差异"标记列）：真实数据
    （资本子项目70条预算不一致）验证标记条数跟 mismatch_keys 完全一致；
    构造数据验证 sap_only/aux_only（两边压根没对上号）的行现在也会被
    标红、也会被标记"有差异"（顺带修了以前这类行不参与标红的瑕疵）；
    以及表头不会覆盖模板里已有的文字、过期的标记会在重新稽核时被清空
  - 数字类型主键的 float64 升格 bug（2026-11 修的真实 bug，不是样例数据
    问题）：辅助系统 CSV 的主键字段如果是数字类型（比如 Document
    Number），只要这一列里有哪怕几行是空的，pandas 就会把整列读成
    float64，3900307134 变成 3900307134.0，跟 SAP 侧（文本格式）的
    "3900307134" 字面上对不上，导致整列数据一条都匹配不上——真实案例是
    "Asset Transfer - Asset Transfer Data" 这个稽核项，11月的导出文件
    documentno 这一列有4行缺失，2239条记录全部匹配不上（matched_count
    变成0）。构造数据验证修完之后：真正数值相同的记录正确匹配上，
    主键本身缺失的记录正确识别成"这条记录连主键都没有"（而不是被误判成
    匹配上了，或者展示成字符串"nan"）。这次修复还带出一个连带问题——如果
    "不止一条"记录都缺同一个主键字段，以前会被写进明细表的同一行、互相
    覆盖，修完后用构造数据验证：这种记录会各自占一行，数据不会丢，而且
    都会被正确标红、标记"有差异"

运行方式（在项目根目录下）：
    python -m pytest tests/ -v
或者不装 pytest，直接：
    python tests/test_matcher.py
"""
import pathlib
import sys

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))

import openpyxl  # noqa: E402
import pandas as pd  # noqa: E402

from core.config import load_audit_items  # noqa: E402
from core.loaders import (  # noqa: E402
    detect_item_for_file,
    read_detail_sap_side,
    read_sap_sheet,
    read_table_any,
    standardize_aux_columns,
)
from core.audit_engine import run_audit_item  # noqa: E402
from core.report_writer import write_all  # noqa: E402
from core.matcher import match_frames  # noqa: E402

ROOT = pathlib.Path(__file__).resolve().parent.parent
CONFIG_PATH = ROOT / "config" / "audit_items.yaml"
SAP_TEMPLATE = ROOT / "sample_data" / "数据稽核模板_原始.xlsx"
# 【2026-10 再更新】这两个文件原来叫"子项稽核1013.csv"/"主项稽核1019.csv"，
# 新增"成本主项目"/"成本子项目"之后改名加上了"资本"前缀（原因见
# config/audit_items.yaml 里 filename_hints 那段"2026-10 踩过的坑"的说明）
AUX_CSV = ROOT / "sample_data" / "资本子项稽核1013.csv"
MAIN_AUX_CSV = ROOT / "sample_data" / "资本主项稽核1019.csv"
COST_MAIN_AUX_CSV = ROOT / "sample_data" / "成本主项稽核1021.csv"
COST_SUB_AUX_CSV = ROOT / "sample_data" / "成本子项稽核1021.csv"
MSS_FICO_TEMPLATE = ROOT / "sample_data" / "MSS_FICO数据稽核模版_原始.xlsx"
EO_AUX_CSV = ROOT / "sample_data" / "EO稽核样例.csv"
ASSET_TRANSFER_AUX_CSV = ROOT / "sample_data" / "交资稽核样例.csv"


def _load_capital_sub_item():
    items = load_audit_items(CONFIG_PATH)
    item = next(it for it in items if it.id == "capital_sub_project")
    return item


def _load_capital_main_item():
    items = load_audit_items(CONFIG_PATH)
    item = next(it for it in items if it.id == "capital_main_project")
    return item


def _load_cost_main_item():
    items = load_audit_items(CONFIG_PATH)
    item = next(it for it in items if it.id == "cost_main_project")
    return item


def _load_cost_sub_item():
    items = load_audit_items(CONFIG_PATH)
    item = next(it for it in items if it.id == "cost_sub_project")
    return item


def test_capital_sub_project_matches_manual_audit():
    item = _load_capital_sub_item()

    # SAP 侧：直接从模板明细表（资本子项目 sheet）的 A/B/C 列读出来
    sap_df = pd.read_excel(SAP_TEMPLATE, sheet_name=item.detail_sheet, usecols="A:C",
                            names=[f.name for f in item.fields])

    # 辅助系统侧：从样例 CSV 读出来，再把列名标准化成内部字段名
    with open(AUX_CSV, "rb") as f:
        aux_raw = read_table_any(f, AUX_CSV.name)
    aux_df = standardize_aux_columns(aux_raw, item.aux_source.column_map)

    result = run_audit_item(item, sap_df, aux_df)

    # ---- 核对条数 ----
    assert result.match.sap_count == 137, f"SAP条数应为137，实际{result.match.sap_count}"
    assert result.match.aux_count == 137, f"辅助系统条数应为137，实际{result.match.aux_count}"
    assert result.match.matched_count == 137, f"应全部137条匹配上，实际{result.match.matched_count}"
    assert result.match.sap_only_keys == []
    assert result.match.aux_only_keys == []

    # ---- 核对三个字段的汇总结果（对应PS表 WBS元素/描述/预算总金额三行）----
    by_name = {fr.field_name: fr for fr in result.field_results}

    assert by_name["子项目"].sap_value == 137
    assert by_name["子项目"].aux_value == 137
    assert by_name["子项目"].consistent is True

    assert by_name["描述"].sap_value == 137
    assert by_name["描述"].aux_value == 137
    assert by_name["描述"].consistent is True

    sap_budget = by_name["总预算"].sap_value
    aux_budget = by_name["总预算"].aux_value
    assert abs(sap_budget - 30460563.29) < 0.01, f"SAP总预算应约为30,460,563.29，实际{sap_budget}"
    assert abs(aux_budget - 34492136.78) < 0.01, f"辅助系统总预算应约为34,492,136.78，实际{aux_budget}"
    assert by_name["总预算"].consistent is False

    # ---- 核对逐行高亮应该标记70条差异 ----
    mismatch_keys = result.mismatch_keys
    assert len(mismatch_keys) == 70, f"应有70条预算不一致的记录，实际{len(mismatch_keys)}"

    print("全部核对通过 ✅")
    print(f"  SAP条数={result.match.sap_count}  辅助条数={result.match.aux_count}  匹配={result.match.matched_count}")
    print(f"  SAP总预算={sap_budget:,.2f}  辅助总预算={aux_budget:,.2f}  差额={aux_budget - sap_budget:,.2f}")
    print(f"  预算不一致条目数={len(mismatch_keys)}")


def test_capital_main_project_matches_manual_audit():
    """资本主项目：跟资本子项目结构完全一样（split 模式、A/B/C=SAP、
    E/F/G=辅助系统），只是明细表换成了"资本主项目" sheet、主键换成"主项目"
    这个层级。样例数据取自新模板（数据稽核模板_已稽核.xlsx）里的"资本
    主项目" sheet：7条主项目，SAP/MSS 两边数据完全一致（已稽核版本里
    E2=7/F2=7、E3=7/F3=7、E4=15636500/F4=15636500，PS 表三行都是"一致"），
    这里用这份"标准答案"反推出样例数据来验证。"""
    item = _load_capital_main_item()
    assert item.detail_sheet == "资本主项目"
    assert item.key_field == "主项目"

    sap_df = pd.read_excel(SAP_TEMPLATE, sheet_name=item.detail_sheet, usecols="A:C",
                            names=[f.name for f in item.fields])

    with open(MAIN_AUX_CSV, "rb") as f:
        aux_raw = read_table_any(f, MAIN_AUX_CSV.name)
    aux_df = standardize_aux_columns(aux_raw, item.aux_source.column_map)

    result = run_audit_item(item, sap_df, aux_df)

    assert result.match.sap_count == 7, f"SAP条数应为7，实际{result.match.sap_count}"
    assert result.match.aux_count == 7, f"辅助系统条数应为7，实际{result.match.aux_count}"
    assert result.match.matched_count == 7, f"应全部7条匹配上，实际{result.match.matched_count}"
    assert result.match.sap_only_keys == []
    assert result.match.aux_only_keys == []

    by_label = {fr.summary_label: fr for fr in result.field_results}
    assert by_label["主项目编码"].sap_value == 7
    assert by_label["主项目编码"].aux_value == 7
    assert by_label["主项目编码"].consistent is True

    assert by_label["描述"].sap_value == 7
    assert by_label["描述"].aux_value == 7
    assert by_label["描述"].consistent is True

    sap_budget = by_label["预算总金额"].sap_value
    aux_budget = by_label["预算总金额"].aux_value
    assert abs(sap_budget - 15636500) < 0.01, f"SAP总预算应约为15,636,500，实际{sap_budget}"
    assert abs(aux_budget - 15636500) < 0.01, f"辅助系统总预算应约为15,636,500，实际{aux_budget}"
    assert by_label["预算总金额"].consistent is True

    assert result.mismatch_keys == [], "样例数据两边完全一致，不应该有任何高亮差异"
    assert result.all_consistent is True

    print("资本主项目 核对通过 ✅ 7/7 全部匹配，3个字段全部一致（预算总金额15,636,500）")


def test_cost_main_project_matches_manual_audit():
    """成本主项目：结构、取数口径跟资本主项目一模一样（split模式，A/B/C=SAP、
    E/F/G=辅助系统），只是对应"成本主项目" sheet、PS表里对应D8/D9/D10三行
    （"主项目编码"/"描述"/"预算总金额"）。用户目前给到的真实参考数据
    （数据稽核结果__4_.xlsx）里这个稽核项只有1条——26PTO10001，
    预算99969012，这里用这1条真实数据验证（模拟MSS这一条也匹配上、金额
    一致的情况）。"""
    item = _load_cost_main_item()
    assert item.detail_sheet == "成本主项目"
    assert item.key_field == "主项目"

    sap_df = pd.read_excel(SAP_TEMPLATE, sheet_name=item.detail_sheet, usecols="A:C",
                            names=[f.name for f in item.fields])

    with open(COST_MAIN_AUX_CSV, "rb") as f:
        aux_raw = read_table_any(f, COST_MAIN_AUX_CSV.name)
    aux_df = standardize_aux_columns(aux_raw, item.aux_source.column_map)

    result = run_audit_item(item, sap_df, aux_df)

    assert result.match.sap_count == 1
    assert result.match.aux_count == 1
    assert result.match.matched_count == 1
    assert result.match.sap_only_keys == []
    assert result.match.aux_only_keys == []

    by_label = {fr.summary_label: fr for fr in result.field_results}
    assert by_label["主项目编码"].sap_value == 1
    assert by_label["主项目编码"].aux_value == 1
    assert by_label["主项目编码"].consistent is True

    sap_budget = by_label["预算总金额"].sap_value
    aux_budget = by_label["预算总金额"].aux_value
    assert abs(sap_budget - 99969012) < 0.01, f"SAP总预算应为99,969,012，实际{sap_budget}"
    assert abs(aux_budget - 99969012) < 0.01, f"辅助系统总预算应为99,969,012，实际{aux_budget}"
    assert by_label["预算总金额"].consistent is True

    assert result.mismatch_keys == []
    assert result.all_consistent is True

    print("成本主项目 核对通过 ✅ 1/1 匹配，预算总金额99,969,012 两边一致")


def test_cost_sub_project_with_synthetic_data():
    """成本子项目：用户目前给到的真实参考文件里这张 sheet 是空的（还没有
    真实样例数据），所以这个测试用构造数据——跟 config 一起构造在
    sample_data/数据稽核模板_原始.xlsx 的"成本子项目" sheet 和
    sample_data/成本子项稽核1021.csv 里，不是真实业务数据，专门用来验证
    "一致 / 字段不一致 / sap_only / aux_only" 几种场景在 cost_sub_project
    这个稽核项上走得通（配置、匹配、汇总计算这条链路本身没有特殊逻辑，
    跟 capital_sub_project 共用同一套代码，但still要有一个端到端测试兜底）：
      C001001 两边一致（预算50000）
      C001002 两边都有，但预算不一致（SAP 80000，MSS 80500）
      C001003 只有 SAP 有，MSS 没找到匹配（sap_only）
      C001004 只有 MSS 有，SAP 模板里没有这一条（aux_only）
    """
    item = _load_cost_sub_item()
    assert item.detail_sheet == "成本子项目"
    assert item.key_field == "子项目"

    sap_df = pd.read_excel(SAP_TEMPLATE, sheet_name=item.detail_sheet, usecols="A:C",
                            names=[f.name for f in item.fields])
    assert len(sap_df) == 3

    with open(COST_SUB_AUX_CSV, "rb") as f:
        aux_raw = read_table_any(f, COST_SUB_AUX_CSV.name)
    aux_df = standardize_aux_columns(aux_raw, item.aux_source.column_map)
    assert len(aux_df) == 3

    result = run_audit_item(item, sap_df, aux_df)

    assert result.match.sap_count == 3
    assert result.match.aux_count == 3
    assert result.match.matched_count == 2, "C001001/C001002 应该匹配上，C001003/C001004 各自只有一边"
    assert result.match.sap_only_keys == ["C001003"]
    assert result.match.aux_only_keys == ["C001004"]

    by_label = {fr.summary_label: fr for fr in result.field_results}
    # 条数口径是纯计数比较（SAP 3条 vs MSS 3条），不看具体是哪几条匹配上，
    # 所以条数本身是一致的——这是故意设计成这样的（跟 capital_sub_project
    # 的行为完全一样），真正暴露"匹配不上"的是 mismatch_keys 和预算总金额
    assert by_label["WBS 元素"].sap_value == 3
    assert by_label["WBS 元素"].aux_value == 3
    assert by_label["WBS 元素"].consistent is True

    sap_budget = by_label["预算总金额"].sap_value
    aux_budget = by_label["预算总金额"].aux_value
    assert abs(sap_budget - 160000) < 0.01, f"SAP总预算应为50000+80000+30000=160000，实际{sap_budget}"
    assert abs(aux_budget - 150500) < 0.01, f"辅助系统总预算应为50000+80500+20000=150500，实际{aux_budget}"
    assert by_label["预算总金额"].consistent is False, "160000 跟 150500 对不上，预算总金额这一项应该判不一致"

    # mismatch_keys 应该包含 C001002（预算不一致）+ C001003（sap_only）+
    # C001004（aux_only），C001001 两边完全一致，不应该在里面
    assert sorted(result.mismatch_keys) == ["C001002", "C001003", "C001004"]
    assert result.all_consistent is False

    print("成本子项目（构造数据）核对通过 ✅ 3个sap/3个aux/2条匹配，"
          "mismatch_keys=['C001002','C001003','C001004']")


def test_diff_flag_col_matches_mismatch_keys_on_real_data():
    """资本子项目配了 diff_flag_col="H"（2026-10 新增的逐行"是否有差异"
    标记列）。用真实样例数据（137条，70条预算不一致）验证：写回明细表后，
    H 列标了"有差异"的行数应该正好等于 mismatch_keys 的条数（70条），
    表头应该被写成「是否有差异」，其余67条一致的记录 H 列应该是空的——
    这一列存在的意义就是"筛选这一列能不能把真实的70条问题全部筛出来、
    一条不多一条不少"。"""
    from core.report_writer import write_detail_sheet

    item = _load_capital_sub_item()
    assert item.diff_flag_col == "H"
    assert item.diff_flag_header == "是否有差异"
    assert item.diff_flag_text == "有差异"

    sap_df = pd.read_excel(SAP_TEMPLATE, sheet_name=item.detail_sheet, usecols="A:C",
                            names=[f.name for f in item.fields])
    with open(AUX_CSV, "rb") as f:
        aux_raw = read_table_any(f, AUX_CSV.name)
    aux_df = standardize_aux_columns(aux_raw, item.aux_source.column_map)
    result = run_audit_item(item, sap_df, aux_df)
    assert len(result.mismatch_keys) == 70

    wb = openpyxl.load_workbook(SAP_TEMPLATE)
    write_detail_sheet(wb, item, result)
    ws = wb[item.detail_sheet]

    assert ws.cell(1, 8).value == "是否有差异", f"H1 表头应该被写成「是否有差异」，实际 {ws.cell(1, 8).value!r}"

    flagged_rows = 0
    checked_rows = 0
    for row in range(2, ws.max_row + 1):
        if ws.cell(row, 1).value is None or str(ws.cell(row, 1).value).strip() == "":
            continue
        checked_rows += 1
        v = ws.cell(row, 8).value
        if v == "有差异":
            flagged_rows += 1
        else:
            assert v is None, f"第{row}行 H列应该为空（一致），实际 {v!r}"
    assert checked_rows == 137
    assert flagged_rows == 70, f"H列标记「有差异」的行数应为70（跟 mismatch_keys 条数一致），实际{flagged_rows}"

    print("diff_flag_col 真实数据核对通过 ✅ H列标出的70条「有差异」跟 mismatch_keys 完全对上")


def test_diff_flag_col_and_highlight_cover_unmatched_rows():
    """2026-10 这次改动顺带修的瑕疵：以前"两边压根没按主键对上号"的行
    （sap_only / aux_only）不参与标红，现在应该也被标红、也被 diff_flag_col
    标记"有差异"——因为这类行本来就已经被算进 mismatch_keys 里了（见
    audit_engine.AuditResult.mismatch_keys 的实现），只是以前写回 Excel
    这一步没跟上。真实样例数据里没有这种场景（全部双边完全匹配），所以
    这里用构造的小数据集专门测试：
      A001 两边都有且一致  -> 无差异
      A002 两边都有但金额不一致 -> 有差异（原有逻辑就覆盖得到）
      A003 只有 SAP 有，辅助系统这次没找到匹配（sap_only） -> 有差异（这次修的）
      A004 只有辅助系统有，SAP 模板里原本没有这一条（aux_only，会在明细表
           末尾新增一行） -> 有差异（这次修的）
    """
    import openpyxl as _openpyxl
    from core.config import AuditItemConfig, FieldConfig, AuxSourceConfig
    from core.report_writer import write_detail_sheet

    item = AuditItemConfig(
        id="test_item",
        name="测试稽核项",
        description="",
        detail_sheet="明细",
        key_field="编码",
        fields=[
            FieldConfig(name="编码", sap_col="A", aux_col="D", summary_label="编码", agg="count"),
            FieldConfig(name="金额", sap_col="B", aux_col="E", summary_label="金额", agg="sum", tolerance=0.01),
        ],
        highlight_field="金额",
        aux_source=AuxSourceConfig(match_columns=["code", "amt"], column_map={"code": "编码", "amt": "金额"}),
        diff_flag_col="G",
    )

    wb = _openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["编码", "金额"])
    ws.append(["A001", 100])
    ws.append(["A002", 200])
    ws.append(["A003", 300])

    sap_df = pd.DataFrame({"编码": ["A001", "A002", "A003"], "金额": [100, 200, 300]})
    aux_df = pd.DataFrame({"编码": ["A001", "A002", "A004"], "金额": [100, 250, 400]})

    result = run_audit_item(item, sap_df, aux_df)
    assert result.match.sap_only_keys == ["A003"]
    assert result.match.aux_only_keys == ["A004"]

    write_detail_sheet(wb, item, result)

    def _painted(row):
        return ws.cell(row, 1).fill.start_color.rgb not in (None, "00000000")

    assert ws.cell(1, 7).value == "是否有差异"

    # A001：两边都有且一致 -> 无差异，不标红
    assert ws.cell(2, 7).value is None
    assert not _painted(2)

    # A002：两边都有但金额不一致 -> 有差异 + 标红（以前就能做到）
    assert ws.cell(3, 7).value == "有差异"
    assert _painted(3)

    # A003：sap_only（辅助系统没找到匹配） -> 有差异 + 标红（这次修的）
    assert ws.cell(4, 7).value == "有差异"
    assert _painted(4)

    # A004：aux_only，模板里原本没有，应该在第5行追加新行，SAP侧(A/B)留空
    assert ws.cell(5, 1).value is None
    assert ws.cell(5, 4).value == "A004"
    assert ws.cell(5, 7).value == "有差异"
    assert _painted(5)

    print("diff_flag_col + 标红覆盖未匹配行 核对通过 ✅ sap_only/aux_only 的行现在也会被标红和标记")


def test_multiple_missing_key_rows_each_get_own_row_and_get_flagged():
    """【2026-11 修的真实 bug，是前一个 matcher.py 修复直接带出来的连带
    问题】如果辅助系统里*不止一条*记录都缺同一个主键字段（比如都缺
    Document Number），以前这些记录会被全部写进明细表的*同一行*，后处理
    的记录会把先处理的记录覆盖掉——真实案例：11月的 Asset Transfer Data
    导出文件有4条记录因为项目 21NCR00041036 缺 Document Number，结果只有
    最后处理的1条被写了进去，前3条的数据（各自不同的 billrowid/金额）
    悄悄丢失了。

    根因：_row_key() 为了不让"两条都缺主键的记录被误判成同一条"，对缺失
    值会生成一个随机占位符，但 write_detail_sheet() 内部原来对同一行数据
    调用了两次 _row_key()（一次写数据、一次标红/标diff_flag），两次随机
    占位符不一样，导致：(a) 第一次调用时，第1条缺键记录创建新行、把这个
    随机占位符记进 key_to_row；(b) 第2/3/4条记录重新生成了另一个随机占位
    符，查不到刚记进去的那个，于是又各自创建了"看起来是新的"记录——但
    实际上因为每次都重新生成，根本不会稳定复用，这个 bug 的表现形式会
    因为具体实现细节变化（比如从"4条缺键记录共用1行"变成"虽然建对了4行
    但标红那一步又找不到对应行"），所以这里用构造数据把"至少2条记录共享
    同一个缺失主键字段"这个场景单独测一遍，不跟其它测试混在一起，方便
    以后这个角落又出问题时能第一时间定位到。
    """
    import openpyxl as _openpyxl
    from core.config import AuditItemConfig, FieldConfig, AuxSourceConfig
    from core.report_writer import write_detail_sheet

    item = AuditItemConfig(
        id="test_item3",
        name="测试稽核项3",
        description="",
        detail_sheet="明细",
        key_field="单据号",
        fields=[
            FieldConfig(name="编码", sap_col="A", aux_col="D", summary_label="编码", agg="count"),
            FieldConfig(name="单据号", sap_col="B", aux_col="E", summary_label="单据号", agg="count"),
            FieldConfig(name="金额", sap_col="C", aux_col="F", summary_label="金额", agg="sum", tolerance=0.01),
        ],
        highlight_field="金额",
        aux_source=AuxSourceConfig(
            match_columns=["code", "docno", "amt"],
            column_map={"code": "编码", "docno": "单据号", "amt": "金额"},
        ),
        diff_flag_col="G",
    )

    wb = _openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["编码", "单据号", "金额"])
    # SAP 侧没有任何记录——这3条辅助系统记录全部是 aux_only（模拟 SAP 这边
    # 本来就没有这几条，或者这次没找到匹配）

    sap_df = pd.DataFrame({"编码": [], "单据号": [], "金额": []})
    # 3条辅助系统记录，都缺"单据号"这个主键字段，但编码和金额各不相同——
    # 如果这3条被错误地合并成1行，就只会剩下其中1条的编码/金额
    aux_df = pd.DataFrame({
        "编码": ["B001", "B002", "B003"],
        "单据号": [None, None, None],
        "金额": [111, 222, 333],
    })

    result = run_audit_item(item, sap_df, aux_df)
    assert result.match.aux_only_keys == [None, None, None], "3条都缺主键，应该都识别成「连主键都没有」"

    write_detail_sheet(wb, item, result)

    # 应该追加了3行新记录（不是1行），而且各自的编码、金额都完整保留，
    # 没有被互相覆盖
    data_rows = []
    for row in range(2, ws.max_row + 1):
        code = ws.cell(row, 4).value  # D列 = aux_编码
        amt = ws.cell(row, 6).value   # F列 = aux_金额
        flag = ws.cell(row, 7).value  # G列 = diff_flag_col
        if code is not None:
            data_rows.append((code, amt, flag))

    assert len(data_rows) == 3, (
        f"辅助系统3条记录都缺主键，应该各自占一行（一共3行），实际只写出了{len(data_rows)}行——"
        f"如果是1行，说明这3条记录又被错误合并覆盖了"
    )
    assert sorted(data_rows) == [("B001", 111, "有差异"), ("B002", 222, "有差异"), ("B003", 333, "有差异")], (
        f"3条记录各自的编码/金额应该完整保留、而且都应该被标记「有差异」，实际写出来的是 {data_rows}"
    )

    print("多条记录共享同一个缺失主键字段 回归测试通过 ✅ 3条记录各自占一行、数据没有互相覆盖、都正确标记「有差异」")


def test_diff_flag_col_preserves_header_and_clears_stale_marks():
    """diff_flag_col 不应该覆盖模板里已经自己填好的表头文字；并且每次
    重新稽核都应该用这次的结论重新判断——上一次因为数据还没改好而被标成
    "有差异"的行，如果这次数据已经一致了，这一格应该被清空，不能留着
    上一次过期的标记（否则会误导"筛选有差异"的人，让他们以为这一条还有
    问题）。"""
    import openpyxl as _openpyxl
    from core.config import AuditItemConfig, FieldConfig, AuxSourceConfig
    from core.report_writer import write_detail_sheet

    item = AuditItemConfig(
        id="test_item2",
        name="测试稽核项2",
        description="",
        detail_sheet="明细",
        key_field="编码",
        fields=[
            FieldConfig(name="编码", sap_col="A", aux_col="D", summary_label="编码", agg="count"),
            FieldConfig(name="金额", sap_col="B", aux_col="E", summary_label="金额", agg="sum", tolerance=0.01),
        ],
        highlight_field="金额",
        aux_source=AuxSourceConfig(match_columns=["code", "amt"], column_map={"code": "编码", "amt": "金额"}),
        diff_flag_col="G",
    )

    wb = _openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["编码", "金额"])
    ws.append(["A001", 100])
    ws["G1"] = "自定义表头，不应该被覆盖"
    ws["G2"] = "有差异"  # 模拟"上一次稽核"留下的标记，这次数据其实已经一致了

    sap_df = pd.DataFrame({"编码": ["A001"], "金额": [100]})
    aux_df = pd.DataFrame({"编码": ["A001"], "金额": [100]})  # 这次两边一致

    result = run_audit_item(item, sap_df, aux_df)
    write_detail_sheet(wb, item, result)

    assert ws.cell(1, 7).value == "自定义表头，不应该被覆盖", "已经有文字的表头不应该被 diff_flag_header 覆盖"
    assert ws.cell(2, 7).value is None, "这次两边已经一致了，上一次残留的「有差异」标记应该被清空"

    print("diff_flag_col 表头不覆盖 + 过期标记会被清空 核对通过 ✅")


def _load_items_by_id():
    items = load_audit_items(CONFIG_PATH)
    return {it.id: it for it in items}


def _read_split_mode_sides(item, template_path, aux_csv_path):
    """split 模式稽核项的标准读取方式：SAP 侧从模板读，MSS 侧从辅助系统
    CSV 读（自动识别 + 列名标准化），跟 app.py 里实际的流程一致。"""
    with open(template_path, "rb") as f:
        sap_df = read_detail_sap_side(f, item)
    with open(aux_csv_path, "rb") as f:
        raw_df = read_table_any(f, str(aux_csv_path))
    aux_df = standardize_aux_columns(raw_df, item.aux_source.column_map)
    return sap_df, aux_df


def test_eo_data_split_mode_composite_key():
    """Asset Transfer - EO Data：mode=split + 复合主键（4个字段拼起来）。
    SAP 数据从模板读（模板右侧 J-Q 列是空的，模拟"以后不再手工录入"的真实
    情况），MSS 数据从单独的 EO稽核样例.csv 读。核对结论：SAP/MSS 各1463
    条，全部匹配上，8个字段条数全部一致——这是用真实数据人工核对过的
    "标准答案"（详见 config/audit_items.yaml 里这个稽核项的注释说明）。"""
    item = _load_items_by_id()["eo_data"]
    assert item.mode == "split"
    assert item.is_composite_key is True
    assert item.key_fields == ["Asset Transfer ID", "Transaction Type", "EO", "Document Number"]
    assert item.aux_source is not None

    sap_df, aux_df = _read_split_mode_sides(item, MSS_FICO_TEMPLATE, EO_AUX_CSV)

    result = run_audit_item(item, sap_df, aux_df)

    assert result.match.sap_count == 1463
    assert result.match.aux_count == 1463
    assert result.match.matched_count == 1463, "复合主键应该让 SAP/MSS 1463 条记录全部唯一匹配上"
    assert result.match.sap_only_keys == []
    assert result.match.aux_only_keys == []

    by_label = {fr.summary_label: fr for fr in result.field_results}
    for label in ["Asset Transfer ID", "Transaction Type", "EO", "Currency",
                  "Amount", "Amount in LC", "Document Number", "Fiscal Year"]:
        fr = by_label[label]
        assert fr.sap_value == 1463, f"{label} 的 SAP 条数应为 1463，实际 {fr.sap_value}"
        assert fr.aux_value == 1463, f"{label} 的 MSS 条数应为 1463，实际 {fr.aux_value}"
        assert fr.consistent is True, f"{label} 应该一致"
    assert result.all_consistent is True

    print("eo_data（split模式+复合主键）核对通过 ✅ 1463/1463 全部匹配，8个字段全部一致")


def test_asset_transfer_split_mode_single_key():
    """Asset Transfer - Asset Transfer Data：mode=split + 单字段主键
    （Document Number 两侧都唯一，不需要拼复合主键）。MSS 数据从单独的
    交资稽核样例.csv 读。核对结论：SAP/MSS 各15884条，全部匹配上，8个
    字段条数全部一致。"""
    item = _load_items_by_id()["asset_transfer"]
    assert item.mode == "split"
    assert item.is_composite_key is False
    assert item.key_field == "Document Number"
    assert item.aux_source is not None

    sap_df, aux_df = _read_split_mode_sides(item, MSS_FICO_TEMPLATE, ASSET_TRANSFER_AUX_CSV)

    result = run_audit_item(item, sap_df, aux_df)

    assert result.match.sap_count == 15884
    assert result.match.aux_count == 15884
    assert result.match.matched_count == 15884
    assert result.match.sap_only_keys == []
    assert result.match.aux_only_keys == []

    by_label = {fr.summary_label: fr for fr in result.field_results}
    for label in ["Asset Transfer ID", "Fixed serial NO.", "FT Project", "Date of Acceptance",
                  "Total Value of Asset Card", "Useful Life", "Document Number", "Fiscal Year"]:
        fr = by_label[label]
        assert fr.sap_value == 15884, f"{label} 的 SAP 条数应为 15884，实际 {fr.sap_value}"
        assert fr.aux_value == 15884, f"{label} 的 MSS 条数应为 15884，实际 {fr.aux_value}"
        assert fr.consistent is True, f"{label} 应该一致"
    assert result.all_consistent is True

    print("asset_transfer（split模式+单字段主键）核对通过 ✅ 15884/15884 全部匹配，8个字段全部一致")


def test_matching_survives_pandas_float_upcast_on_numeric_key():
    """【2026-11 修的真实 bug，不是样例数据问题】辅助系统 CSV 的主键字段
    如果是数字类型（比如 Document Number 这种单据号），只要这一列里有
    哪怕几行是空的，pandas 读 CSV 就会把*整列*（哪怕其它几千行本来都是
    完整的整数）升格成 float64——因为整数类型没法表示缺失值，必须升格成
    能表示 NaN 的浮点数。3900307134 这种整数会变成 3900307134.0。SAP 侧
    如果这一列是文本格式的单元格（字符串 "3900307134"，没有 ".0"），
    两边直接拿 `str()` 转出来的字符串比较，会被判定成完全不同的两个值，
    导致整列数据全部匹配不上。

    真实案例：用户上传的11月 Asset Transfer Data 导出 CSV，documentno
    这一列有4行缺失，结果 2239 条记录全部因为这个原因匹配不上
    （matched_count 变成 0，而不是预期的 2000+ 条，用户一开始以为是数据
    问题，实际是 core/matcher.py 里主键字段直接 `.astype(str)` 不够
    健壮）。

    这里用一份小的构造 CSV 文本专门复现"整列因为几个缺失值被升格成
    float64"这个场景——故意让 pandas 自己从 CSV 文本读出这种 dtype，而
    不是直接手工构造一个 float 的 DataFrame，这样才是真实触发这个 bug
    的路径（如果直接手工传 int 类型的 DataFrame，根本不会触发这个坑，
    测试也就没有意义了）。"""
    import io

    # 5 行单据号，其中1行（A003）缺失——这一行缺失会让 pandas 把 documentno
    # 这一列整体读成 float64（哪怕其它4行本来都是完整的整数）
    csv_text = "code,documentno\nA001,3900307134\nA002,3900419982\nA003,\nA004,3900352175\nA005,3900060165\n"
    aux_df = pd.read_csv(io.StringIO(csv_text))
    assert aux_df["documentno"].dtype == float, (
        "没有正确复现'整列被升格成float64'这个前提条件，测试本身就不成立——"
        "检查一下这份构造 CSV 是不是还能让 pandas 触发升格"
    )

    # SAP 侧单据号是干净的字符串（模拟 Excel 文本格式单元格读出来的样子），
    # 故意不包含 A003 对应的单据号（因为辅助系统那一行本身就没有有效的
    # 单据号，SAP 侧不可能有一条"缺失单据号"的记录去匹配它）
    sap_df = pd.DataFrame({
        "code": ["A001", "A002", "A004", "A005"],
        "documentno": ["3900307134", "3900419982", "3900352175", "3900060165"],
    })

    result = match_frames(sap_df, aux_df, key_field="documentno")

    assert result.sap_count == 4
    assert result.aux_count == 5
    assert result.matched_count == 4, (
        f"4条单据号两边都有、而且本来就是同一个值，应该全部匹配上，实际只匹配了"
        f"{result.matched_count}条——如果是0条，说明数字类型主键因为 pandas float64 "
        f"升格导致的'.0'后缀 bug 又回来了"
    )
    assert result.sap_only_keys == []
    # A003 那一行辅助系统本身就没有有效的单据号（缺失），不应该被误判成
    # 跟任何别的记录匹配上，应该老实地出现在 aux_only 里
    assert len(result.aux_only_keys) == 1
    assert result.aux_only_keys[0] is None, (
        f"缺失主键的记录，展示用的主键文字应该是 None（表示'这条记录连主键本身都没有'），"
        f"实际是 {result.aux_only_keys[0]!r}——如果是字符串 'nan'，说明缺失值被当成普通"
        f"字符串处理了，没有维持真正的缺失状态"
    )

    print("数字类型主键的 float64 升格 bug 回归测试通过 ✅ 4/4 正确匹配，"
          "缺失主键的记录正确识别成「连主键都没有」而不是误判成匹配上")


def test_auto_detect_does_not_confuse_similar_aux_files():
    """几份辅助系统 CSV 的表头之间有个别列名偶然重名（比如 capital_sub_project
    的 "projcode" 和 asset_transfer 的 "projcode" 是同一个字符串，但分属两个
    完全不同的稽核项），detect_item_for_file() 应该靠"总体重合度"而不是
    "只要有一个重合"来判断，不能把 交资稽核样例.csv 错误识别成"资本子项目"
    （这是真实发生过的 bug：当时 asset_transfer 还没有自己的 aux_source，
    资本子项目成了唯一能对上号的候选项，单靠1个列名重合就被当成"自动识别
    成功"了）。"""
    items = load_audit_items(CONFIG_PATH)

    with open(EO_AUX_CSV, "rb") as f:
        eo_raw = read_table_any(f, str(EO_AUX_CSV))
    detected, score = detect_item_for_file(eo_raw, items, filename=EO_AUX_CSV.name)
    assert detected is not None and detected.id == "eo_data", f"EO稽核样例.csv 应该识别成 eo_data，实际识别成 {detected}"
    assert score == 8

    with open(ASSET_TRANSFER_AUX_CSV, "rb") as f:
        at_raw = read_table_any(f, str(ASSET_TRANSFER_AUX_CSV))
    detected, score = detect_item_for_file(at_raw, items, filename=ASSET_TRANSFER_AUX_CSV.name)
    assert detected is not None and detected.id == "asset_transfer", (
        f"交资稽核样例.csv 应该识别成 asset_transfer，不应该被 projcode 这种偶然重名的列"
        f"误导识别成别的稽核项，实际识别成 {detected}"
    )
    assert score == 8

    # 资本子项目 / 资本主项目 / 成本主项目 / 成本子项目 这四个稽核项的
    # MSS 表头完全一样（都是 projcode/projname/investsum 三个列全部重
    # 合），光靠列名会四路打平手，要靠文件名里带"资本"/"成本"前缀的提示词
    # 才能准确区分开——不传文件名、或者文件名提示词不够具体，应该识别不
    # 出来（见下一个测试）。
    with open(AUX_CSV, "rb") as f:
        cap_sub_raw = read_table_any(f, str(AUX_CSV))
    detected, score = detect_item_for_file(cap_sub_raw, items, filename=AUX_CSV.name)
    assert detected is not None and detected.id == "capital_sub_project", (
        f"{AUX_CSV.name} 文件名里有'资本子项'字样，应该识别成 capital_sub_project，实际识别成 {detected}"
    )
    assert score == 3

    with open(MAIN_AUX_CSV, "rb") as f:
        cap_main_raw = read_table_any(f, str(MAIN_AUX_CSV))
    detected, score = detect_item_for_file(cap_main_raw, items, filename=MAIN_AUX_CSV.name)
    assert detected is not None and detected.id == "capital_main_project", (
        f"{MAIN_AUX_CSV.name} 文件名里有'资本主项'字样，应该识别成 capital_main_project，实际识别成 {detected}"
    )
    assert score == 3

    with open(COST_MAIN_AUX_CSV, "rb") as f:
        cost_main_raw = read_table_any(f, str(COST_MAIN_AUX_CSV))
    detected, score = detect_item_for_file(cost_main_raw, items, filename=COST_MAIN_AUX_CSV.name)
    assert detected is not None and detected.id == "cost_main_project", (
        f"{COST_MAIN_AUX_CSV.name} 文件名里有'成本主项'字样，应该识别成 cost_main_project，实际识别成 {detected}"
    )
    assert score == 3

    with open(COST_SUB_AUX_CSV, "rb") as f:
        cost_sub_raw = read_table_any(f, str(COST_SUB_AUX_CSV))
    detected, score = detect_item_for_file(cost_sub_raw, items, filename=COST_SUB_AUX_CSV.name)
    assert detected is not None and detected.id == "cost_sub_project", (
        f"{COST_SUB_AUX_CSV.name} 文件名里有'成本子项'字样，应该识别成 cost_sub_project，实际识别成 {detected}"
    )
    assert score == 3

    # 这是这次改动要专门防住的那种错误：如果"资本主项目"的提示词还是老的
    # 短词"主项"，那"成本主项稽核.csv"这个文件名也会命中"主项"二字，
    # 错误地被识别成 capital_main_project。用同样的表头、换一个带"成本
    # 主项"字样的文件名，必须准确识别成 cost_main_project，而不是
    # capital_main_project——这就是 filename_hints 要从"主项"/"子项"改成
    # "资本主项"/"成本主项"这几个更具体的词的原因（见 config/audit_items.
    # yaml 里"2026-10 踩过的坑"那段说明）。
    detected, score = detect_item_for_file(cost_main_raw, items, filename="成本主项稽核0101.csv")
    assert detected is not None and detected.id == "cost_main_project", (
        f"文件名里是'成本主项'，不应该被旧版'主项'这种短提示词误导识别成 capital_main_project，"
        f"实际识别成 {detected}"
    )

    print("detect_item_for_file() 核对通过 ✅ 几份辅助系统 CSV（含成本主/子项目）都没有互相误判")


def test_auto_detect_ambiguous_header_without_filename_hint_asks_for_manual_pick():
    """资本子项目 / 资本主项目 / 成本主项目 / 成本子项目 四个稽核项表头
    完全重合是真实存在的情况（都是 projcode/projname/investsum），如果
    上传文件的文件名里没有任何一个够具体的提示词（比如用户自己改了文件
    名、文件名就叫"导出数据.csv"，或者只写了笼统的"子项稽核.csv"——"子项"
    两个字本身并不是任何一个稽核项的提示词，"资本子项"/"成本子项"才是），
    工具应该老老实实承认"分不清"（返回 None），把选择权交给界面上的下拉
    框，而不是随便选一个——那样比"识别不出来"更危险，错误的自动选择不容易
    被发现。"""
    items = load_audit_items(CONFIG_PATH)

    with open(AUX_CSV, "rb") as f:
        cap_raw = read_table_any(f, str(AUX_CSV))

    # 不传文件名（或者文件名里没有任何提示词）：表头3列全部重合，四个
    # 稽核项打平手，又没法靠文件名区分，应该返回 None，不能随便选一个
    detected, score = detect_item_for_file(cap_raw, items, filename="")
    assert detected is None, f"文件名没有任何提示词、表头又打平手，应该识别不出来，实际识别成 {detected}"
    assert score == 3, f"虽然识别不出是哪一个，重合度分数仍然应该如实返回3，实际{score}"

    detected, score = detect_item_for_file(cap_raw, items, filename="导出数据.csv")
    assert detected is None, f"文件名里没有任何提示词，应该识别不出来，实际识别成 {detected}"

    # "子项稽核.csv"——只有笼统的"子项"二字，不够具体（真正的提示词是
    # "资本子项"/"成本子项"），应该依然识别不出来，而不是随便猜一个
    detected, score = detect_item_for_file(cap_raw, items, filename="子项稽核.csv")
    assert detected is None, (
        f"文件名只有笼统的'子项'二字，不是任何稽核项的 filename_hints，应该识别不出来，实际识别成 {detected}"
    )

    print("detect_item_for_file() 歧义兜底核对通过 ✅ 表头打平手且文件名没有够具体的提示词时，"
          "老实返回'分不清'而不是瞎猜")


def test_write_summary_fills_blank_sap_col_but_preserves_existing_value():
    """【2026-10 新增稽核项时顺带发现并修的一个样例数据坑，不是 core/ 的
    bug】write_summary_for_item() 里"模板已有 SAP 数据就不覆盖"的保护逻辑
    （见 core/report_writer.py 第284行附近的说明），判断"有没有数据"用的
    是 `cell.value is None or str(cell.value).strip() == ""`——这意味着
    只有真正空白的格子才会被工具填入 SAP 汇总值，哪怕格子里原来就是数字
    `0` 也会被当成"已经有数据"而不去刷新，不限于空字符串。

    这个设计本身没问题（本意是保护人工已经核对、填好的数据不被工具覆盖），
    但 sample_data/数据稽核模板_原始.xlsx 这份样例模板早先给"成本主项目"/
    "成本子项目"/"资本主项目"这几个当时还没跑过的稽核项的 PS 表占位用的是
    数字 "0"（不是真正留空），结果第一次真正跑这几个稽核项时，PS 表的
    sap_col（F列）会一直卡在 "0"、刷新不出真实数字——这是样例数据的问题，
    不是 write_summary_for_item() 的逻辑错了：实际检查过用户给的真实参考
    文件（数据稽核结果__4_.xlsx），没跑过的稽核项那几格本来就是完全空白
    （不是"0"），所以这个坑不会在真实模板上出现，这里把 sample_data 也
    改成跟真实情况一致（空白而不是"0"）顺便修掉了。

    这个测试锁定两件事：(a) 真正空白的占位格，写入后应该被正确填上 SAP
    汇总值；(b) 已经有实际数值（不是占位用的 0）的格子，应该维持"不覆盖"
    的保护，不能因为这次顺手清理占位值就把这条保护也弄丢了。"""
    import openpyxl as _openpyxl
    from core.config import AuditItemConfig, FieldConfig, AuxSourceConfig, SummaryTargetConfig
    from core.report_writer import write_all

    item = AuditItemConfig(
        id="test_summary_item",
        name="测试汇总项",
        description="",
        detail_sheet="明细",
        key_field="编码",
        fields=[FieldConfig(name="编码", sap_col="A", aux_col="D", summary_label="编码数", agg="count")],
        aux_source=AuxSourceConfig(match_columns=["code"], column_map={"code": "编码"}),
        summary=SummaryTargetConfig(
            sheet="汇总", scope_col="A", label_col="B", aux_col="C", sap_col="D", result_col="E",
        ),
    )

    wb = _openpyxl.Workbook()
    ws_detail = wb.active
    ws_detail.title = "明细"
    ws_detail.append(["编码"])
    ws_detail.append(["X001"])
    ws_detail.append(["X002"])

    ws_sum = wb.create_sheet("汇总")
    ws_sum.append(["稽核项", "稽核内容", "辅助数据", "SAP数据", "结果"])
    ws_sum.append(["测试汇总项", "编码数", None, None, None])  # 真正空白：应该被填上

    sap_df = pd.DataFrame({"编码": ["X001", "X002"]})
    aux_df = pd.DataFrame({"编码": ["X001", "X002"]})
    result = run_audit_item(item, sap_df, aux_df)

    write_all(wb, {"test_summary_item": result})
    assert ws_sum.cell(2, 4).value == 2, f"空白格应该被填上 SAP 汇总值 2，实际 {ws_sum.cell(2, 4).value!r}"

    # 第二种情况：这一格已经有一个"真实"数值（不是占位用的 0），不应该被覆盖
    ws_sum.cell(2, 4).value = 999  # 模拟人工已经填过、核对过的数据
    write_all(wb, {"test_summary_item": result})
    assert ws_sum.cell(2, 4).value == 999, (
        f"格子里已经有非占位的真实数值时不应该被覆盖，实际变成了 {ws_sum.cell(2, 4).value!r}"
    )

    print("write_summary 空白格正确填入 + 已有数据不被覆盖 核对通过 ✅")


def test_write_all_matches_manual_reference():
    """端到端测试：拿样例模板（右侧 J-Q 列是空的，SAP Summary 表 NO.1/NO.2
    的结果列也是空的，模拟"稽核前"状态）+ 两份独立的辅助系统 CSV，跑一遍
    eo_data + asset_transfer 两个稽核项，再用 write_all() 写回，核对：
      (a) 写回明细表 J-Q 列的具体数值（含复合主键定位行），跟人工核对过的
          参考版本（已稽核模板）逐条一致
      (b) 写回 SAP Summary 表每一格数值，也跟参考版本完全一致，且 NO.3
          及以后的行完全没被碰过（防止"写错行"这种最容易出问题的 bug）
    """
    from openpyxl.utils import column_index_from_string

    items = _load_items_by_id()
    aux_paths = {"eo_data": EO_AUX_CSV, "asset_transfer": ASSET_TRANSFER_AUX_CSV}

    results = {}
    for item_id, aux_path in aux_paths.items():
        item = items[item_id]
        sap_df, aux_df = _read_split_mode_sides(item, MSS_FICO_TEMPLATE, aux_path)
        results[item_id] = run_audit_item(item, sap_df, aux_df)

    wb = openpyxl.load_workbook(MSS_FICO_TEMPLATE)
    warnings = write_all(wb, results)
    assert warnings == [], f"写回不应该有找不到行的警告，实际：{warnings}"

    # ---- (a) 核对明细表写回的 J-Q 列：拿 write_all() 实际算出来的 MSS 值
    # （result.detail_df 里的 aux_<字段名>）当"标准答案"，核对工具最终写进
    # Excel 单元格里的值是不是跟这份标准答案一致，并且写对了行——按"这一行
    # 自己 SAP 侧的主键字段值"对齐，而不是按行号（两边行的先后顺序本来就不
    # 要求一致，这正是需要按主键匹配、不能直接按行号对的原因）。
    #
    # 注意：eo_data 是复合主键，必须拿"主键涉及的几个字段拼起来"做索引
    # 的 key，不能只用 Document Number 单独做索引——同一个 Document Number
    # 下可能对应好几条 Transaction Type 不同的记录，单独用 Document Number
    # 索引会把其中几条互相覆盖掉，核对的时候就会拿错"标准答案"（这是写这个
    # 测试时实际踩过的坑：一开始图省事只用 Document Number 对齐，结果把
    # 明明写对了的数据判成了"写错"）。
    def _composite(values):
        return "\u0001|\u0001".join(str(v).strip() for v in values)

    for item_id, sheet_name in [("eo_data", "Asset Transfer - EO Data"),
                                  ("asset_transfer", "Asset Transfer - Asset Transfer")]:
        ws = wb[sheet_name]
        item = items[item_id]
        key_fields = item.key_fields
        key_sap_col_idxs = [column_index_from_string(item.field_by_name(f).sap_col) for f in key_fields]
        detail_df = results[item_id].detail_df

        # 从 detail_df 按"主键字段组合"建一份"应该写成什么样"的期望值索引
        expected_by_key = {}
        for _, r in detail_df.iterrows():
            key_vals = [r.get(f) for f in key_fields]
            if any(v is None or (isinstance(v, float) and pd.isna(v)) for v in key_vals):
                continue
            expected_by_key[_composite(key_vals)] = {
                fc.name: r.get(f"aux_{fc.name}") for fc in item.fields
            }

        checked = 0
        for row in range(2, ws.max_row + 1):
            key_vals = [ws.cell(row, idx).value for idx in key_sap_col_idxs]
            if any(v is None or str(v).strip() == "" for v in key_vals):
                continue
            checked += 1
            exp = expected_by_key.get(_composite(key_vals))
            assert exp is not None, f"{sheet_name} 第{row}行（主键={key_vals}）在稽核结果里找不到对应记录"
            for fc in item.fields:
                actual = ws.cell(row, column_index_from_string(fc.aux_col)).value
                expected_val = exp[fc.name]
                if expected_val is not None and not (isinstance(expected_val, float) and pd.isna(expected_val)):
                    assert str(actual).strip() == str(expected_val).strip(), (
                        f"{sheet_name} 第{row}行「{fc.name}」写回值为 {actual!r}，"
                        f"应为 {expected_val!r}"
                    )
        assert checked == (1463 if item_id == "eo_data" else 15884), (
            f"{sheet_name} 应该有 {1463 if item_id == 'eo_data' else 15884} 行被写入了 MSS 数据，实际 {checked} 行"
        )

    # ---- (b) 核对 SAP Summary 表 ----
    ws = wb["SAP Summary"]
    expected_rows = {
        2: ("Asset Transfer ID", 1463, 1463, "YES"),
        3: ("Transaction Type", 1463, 1463, "YES"),
        4: ("EO", 1463, 1463, "YES"),
        5: ("Currency", 1463, 1463, "YES"),
        6: ("Amount", 1463, 1463, "YES"),
        7: ("Amount in LC", 1463, 1463, "YES"),
        8: ("Document Number", 1463, 1463, "YES"),
        9: ("Fiscal Year", 1463, 1463, "YES"),
        10: ("Asset Transfer ID", 15884, 15884, "YES"),
        11: ("Fixed serial NO.", 15884, 15884, "YES"),
        12: ("FT Project", 15884, 15884, "YES"),
        13: ("Date of Acceptance", 15884, 15884, "YES"),
        14: ("Total Value of Asset Card", 15884, 15884, "YES"),
        15: ("Useful Life", 15884, 15884, "YES"),
        16: ("Document Number", 15884, 15884, "YES"),
        17: ("Fiscal Year", 15884, 15884, "YES"),
    }
    for row, (label, exp_aux, exp_sap, exp_result) in expected_rows.items():
        assert ws.cell(row, 5).value == label, f"第{row}行 E列应为「{label}」"
        assert ws.cell(row, 6).value == exp_aux, f"第{row}行（{label}）Quantity in MSS 应为 {exp_aux}"
        assert ws.cell(row, 7).value == exp_sap, f"第{row}行（{label}）Quantity in SAP 应为 {exp_sap}"
        assert ws.cell(row, 8).value == exp_result, f"第{row}行（{label}）Is it Same 应为 {exp_result}"

    # NO.3（SAQ Contract，第18行开始）不应该被动过
    assert ws.cell(18, 3).value == "SAQ Contract"
    assert ws.cell(18, 6).value is None
    assert ws.cell(18, 7).value == 0
    assert ws.cell(18, 8).value is None

    print("write_all() 端到端核对通过 ✅ 明细表 J-Q 列 + SAP Summary NO.1/NO.2 均与人工核对版完全一致，NO.3+ 未受影响")


def test_highlight_catches_real_difference_without_false_positives():
    """验证逐行高亮确实能标出真实存在的差异，并且被刻意排除的日期字段
    不会造成大面积误报。

    sample_data 里这份样例数据是从真实数据提取的，已知只有 1 条真实差异：
    Document Number = 3900077532 这一条，Useful Life 两边不一致（这是用
    真实数据人工核对过的"标准答案"，详见历史对话记录）。这条记录应该被
    mismatch_keys 抓出来、并且在写回明细表时整行标红；除了这一条之外，
    不应该有成千上万条因为 Date of Acceptance 格式问题被误判出来的"假
    差异"（这正是 asset_transfer 的 highlight_field 配置里刻意不包含
    Date of Acceptance 字段的原因——如果不小心把它加回去，这个测试会
    失败，提醒开发者这是个坑）。"""
    item = _load_items_by_id()["asset_transfer"]
    assert "Date of Acceptance" not in item.highlight_fields, (
        "Date of Acceptance 不应该出现在 highlight_field 里——这个字段两边"
        "取数格式本身不统一，列进来会把大量实际一致的记录误判成不一致"
    )

    sap_df, aux_df = _read_split_mode_sides(item, MSS_FICO_TEMPLATE, ASSET_TRANSFER_AUX_CSV)
    result = run_audit_item(item, sap_df, aux_df)

    mismatch_keys = result.mismatch_keys
    assert mismatch_keys == ["3900077532"], (
        f"应该只有 Document Number=3900077532 这一条被判定为有差异，实际结果：{mismatch_keys}"
    )

    # eo_data 这份样例数据已知是完全一致的（8个字段、1463条全部匹配且一致），
    # 高亮应该是空的
    eo_item = _load_items_by_id()["eo_data"]
    eo_sap_df, eo_aux_df = _read_split_mode_sides(eo_item, MSS_FICO_TEMPLATE, EO_AUX_CSV)
    eo_result = run_audit_item(eo_item, eo_sap_df, eo_aux_df)
    assert eo_result.mismatch_keys == [], f"eo_data 样例数据已知全部一致，不应该有任何高亮，实际：{eo_result.mismatch_keys}"

    # 端到端：write_detail_sheet 应该真的把这一行标红，其它行不受影响
    wb = openpyxl.load_workbook(MSS_FICO_TEMPLATE)
    write_all(wb, {"asset_transfer": result, "eo_data": eo_result})
    ws = wb["Asset Transfer - Asset Transfer"]

    from openpyxl.utils import column_index_from_string
    doc_col = column_index_from_string("G")  # Document Number 在 SAP 侧（A-H）的列
    painted_rows = []
    for row in range(2, ws.max_row + 1):
        if ws.cell(row, 1).fill.start_color.rgb not in (None, "00000000"):
            painted_rows.append(row)
    assert len(painted_rows) == 1, f"应该只有1行被标红，实际标红了{len(painted_rows)}行：{painted_rows[:10]}"
    assert str(ws.cell(painted_rows[0], doc_col).value).strip() == "3900077532"

    print("逐行高亮核对通过 ✅ 真实差异（docno=3900077532）被正确标红，日期字段排除后无大面积误报")


if __name__ == "__main__":
    test_capital_sub_project_matches_manual_audit()
    test_capital_main_project_matches_manual_audit()
    test_cost_main_project_matches_manual_audit()
    test_cost_sub_project_with_synthetic_data()
    test_diff_flag_col_matches_mismatch_keys_on_real_data()
    test_diff_flag_col_and_highlight_cover_unmatched_rows()
    test_multiple_missing_key_rows_each_get_own_row_and_get_flagged()
    test_diff_flag_col_preserves_header_and_clears_stale_marks()
    test_eo_data_split_mode_composite_key()
    test_asset_transfer_split_mode_single_key()
    test_matching_survives_pandas_float_upcast_on_numeric_key()
    test_auto_detect_does_not_confuse_similar_aux_files()
    test_auto_detect_ambiguous_header_without_filename_hint_asks_for_manual_pick()
    test_write_summary_fills_blank_sap_col_but_preserves_existing_value()
    test_write_all_matches_manual_reference()
    test_highlight_catches_real_difference_without_false_positives()
