# CLAUDE.md

这份文件是写给"下一个接手这个项目的 Claude"看的，不是写给人看的（人看
`README.md`）。目的是让你在几分钟内搞清楚这个项目在干什么、代码怎么分工、
现在做到哪一步了，不用把每个文件都重新读一遍——省时间也省 token。

如果这是一次新对话、用户上传了这个项目的 zip，**先看这份文件，再按需要
去看具体代码**；不要一上来就逐个文件翻读。

## 这个项目是什么

一个用 Streamlit 写的小型 GUI 工具，帮用户（Joe）自动化"SAP 系统数据 vs
辅助系统（MSS）数据"的稽核比对——以前是人工在 Excel 里逐条核对，现在上传
两边数据，工具自动按主键匹配、标红差异、把结论写回汇总表。

核心设计目标是**可扩展性**：新增一种稽核项，原则上只需要在
`config/audit_items.yaml` 里照着现成的例子抄一段、改掉名字和字段，**不需要
碰 `core/` 下的任何代码**。实际演进路径是"遇到一种新需求 → 把对应能力做成
通用机制加进 core/（复合主键、mode=split/combined、汇总表结构配置化、
`filename_hints`、`diff_flag_col` 都是这么来的）→ 这个机制做好之后，以后
同类需求就真的只改配置了"。所以看到某次改动touched了 core/，不代表这个
目标没做到——先看这是不是"全新一类机制"，如果是，改 core/ 是合理的；如果
只是"又加一个类似资本子项目的稽核项"，理论上应该纯配置就能搞定，core/
被改了反而要多想一下是不是走了弯路。

## 怎么跑起来

```bash
pip install -r requirements.txt
streamlit run app.py
```

样例数据在 `sample_data/`，用它跑一遍能验证环境没问题（具体步骤见 README
「一、安装与运行」第4点）。

## 代码结构（谁该干什么）

- `config/audit_items.yaml` —— **整个工具的配置清单，也是第一个该看的文件**，
  尤其是新增/修改稽核项的时候。每个稽核项的匹配规则、列位置、汇总表写入
  目标都在这里，文件开头有逐字段的详细中文注释（字段说明比这份文件细得多，
  有疑问先看这里）。
- `core/config.py` —— 读 YAML，转成 `AuditItemConfig` 等 dataclass，做校验
  （模块开头的注释按时间顺序记录了这个 schema 是怎么一步步长出来的）。
- `core/matcher.py` —— 通用的"两边数据按主键对一对"引擎（`match_frames`），
  支持单字段/复合主键。
- `core/audit_engine.py` —— 把 matcher 的结果算成"汇总层面一致性结论" +
  "逐行一致性标注"（`run_audit_item` / `AuditResult`，含 `mismatch_keys`）。
- `core/report_writer.py` —— 把 `AuditResult` 写回 Excel：明细表（写辅助
  数据、标红、写"是否有差异"标记列）+ 汇总表（PS 表 / SAP Summary 表之类，
  行号现场查不写死）。
- `core/loaders.py` —— 读 Excel/CSV，自动识别上传的辅助文件对应哪个稽核项
  （`detect_item_for_file`）。
- `app.py` —— Streamlit 页面，把上面几层串起来。
- `tests/test_matcher.py` —— 用真实样例数据（+ 少量构造数据）跑端到端测试，
  跟人工核对过的"标准答案"逐格比对。**改完代码一定要跑一遍
  `python -m pytest tests/ -v`，当前应该 16 个全过。**
- `README.md` —— 给人看的完整文档（安装、使用、每一条设计决策为什么这么
  做、怎么新增稽核项）。**这份 CLAUDE.md 故意不重复 README 的内容**，只
  负责"几分钟内搞清楚项目在干什么、下一步该看哪"，细节请去 README 对应
  章节找（下面每一条都标了章节号）。

## 当前状态：8 个稽核项已经跑通验证（都是 mode=split）

1. **资本子项目**（`capital_sub_project`）：按子项目编码匹配，SAP数据在
   "资本子项目" sheet A-C列，MSS数据（CSV上传）写入E-G列，"是否有差异"
   标记列在H列。
2. **资本主项目**（`capital_main_project`）：结构跟上面完全一样，sheet
   "资本主项目"，按主项目编码匹配，标记列也在H列。**辅助数据导出表头是
   itemcode/itemname/investsum**（不是子项目那边的 projcode/projname——
   主项目层级用 item 前缀，子项目层级用 proj 前缀，是两套不同的命名习惯），
   `aux_source.column_map` 给"主项目"/"描述"各配了 itemcode/projcode、
   itemname/projname 两个候选列名（"别名"机制，见下面"几个容易踩的坑"
   2026-11 第五轮的说明），老样例数据（projcode 版本）和新的真实导出
   （itemcode 版本）都认。
3. **成本主项目**（`cost_main_project`，2026-10 新增）：取数口径、结构
   跟资本主项目完全一样，sheet "成本主项目"，标记列也在H列。用户给的
   真实参考数据目前只有1条，已经验证过。**辅助数据导出表头同样是
   itemcode/itemname/investsum**，`column_map` 配了跟资本主项目一样的
   itemcode/projcode、itemname/projname 别名。
4. **成本子项目**（`cost_sub_project`，2026-10 新增）：跟资本子项目完全
   一样，sheet "成本子项目"，标记列在H列。**⚠️目前还没有真实样例数据**
   （用户的参考文件里这张 sheet 是空的），sample_data/ 和测试用的是
   构造数据——配置、代码路径没有疑问（跟其它几个共用同一套逻辑），只是
   还没拿真实数据跑过，有真实数据了记得换上去再跑一遍测试确认。用户已经
   确认辅助数据导出表头是 projcode/projname/investsum（跟资本子项目
   一样，没有 itemcode 别名——子项目层级统一用 proj 前缀）。
5. **Asset Transfer - EO Data**（`eo_data`）：复合主键（Asset Transfer ID +
   Transaction Type + EO + Document Number 四个字段拼一起才唯一），SAP在
   A-H列，MSS在J-Q列，标记列在R列。
6. **Asset Transfer - Asset Transfer Data**（`asset_transfer`）：单字段
   主键（Document Number），结构同上，标记列也在R列。**故意没把
   "Date of Acceptance" 加进 highlight_field**——SAP/MSS两边日期的日/月
   顺序取数格式不统一，加进去会把大量实际一致的记录误判成不一致（README
   第四节第4点）。
7. **POC**（`poc`）：跟上面几个结构不太一样——财辅系统数据（"SAP数据"）
   在 detail_sheet 左侧 A-H 列，辅助系统数据从上传的 CSV 匹配后写进 J-Q
   列，标记列在R列。复合主键 WBS+PO NO.+completedtotal+加成率（4字段，
   因为导出没有独立行项目ID，单看 WBS 大量重复），匹配前要先过
   `core/poc.prepare_poc_frames()` 做数据清洗+主键唯一性校验（见下面
   "几个容易踩的坑"）。**detail_sheet 不是写死的**：最新模板里这个 sheet
   固定叫 "POC"，但旧的月度归档文件是按 "月度POC稽核-YYYY-MM" 命名的，
   `app.py` 运行时会调用 `core/poc.resolve_poc_detail_sheet()` 动态算出
   真正该用哪个 sheet，覆盖掉 `config/audit_items.yaml` 里的默认值——两种
   命名方式都要支持，改代码/测试时留意别只测其中一种。
8. **MLC**（`mlc`，2026-12 新增）：跟 POC 同一个《财辅数据稽核模版》里的
   另一个 sheet（固定叫 "MLC"，不需要像 POC 那样动态定位 sheet 名），
   结构、业务逻辑是照着 POC 抄的：财辅数据 A-I 列（比 POC 多一列——POC
   的单一金额字段 completedtotal，MLC 拆成了 Income Amount / Cost Amount
   两个独立金额），J 列留白，辅助系统数据写入 K-S 列，标记列在T列。
   复合主键 WBS+加成率+Contract No.+Income Amount+Cost Amount（5字段），
   同样要先过 `core/poc.prepare_mlc_frames()`——这个函数跟
   `prepare_poc_frames()` 共用同一套通用逻辑
   `core/poc._prepare_finance_anchor_frames()`，不是另起炉灶重新写的
   一套（下面"几个容易踩的坑"有详细说明）。

还有几个占位但没启用的（SAQ Contract/Accounting Documents/Bank Data/
Customer Master Data/Profit Center/Cost Center/Exchange Rate/Revenue
Doc. 等，对应 SAP Summary 表 NO.3 及以后），取数口径和匹配字段还没跟
用户确认过，`config/audit_items.yaml` 里只留了文字说明、没有现成的
占位 YAML 了（之前"成本主项目"的占位示例已经被取消注释、变成真实配置，
现在想抄的话直接照着"资本主项目"/"成本主项目"这几个真实配置抄，比抄
占位示例更可靠）。

## 几个容易踩的坑 / 已经改过的设计决定（按时间顺序；细节见 README 第四节）

- SAP以前把主项目/子项目数据混在同一张"资本项目" sheet里，现在改成分别
  提供干净的 sheet（"资本主项目"/"资本子项目"/"成本主项目"/"成本子
  项目"，一个层级/类别一张）——这四个稽核项的 MSS 导出 CSV 表头**完全
  一样**（都是 projcode/projname/investsum），列名重合度算出来会四路
  打平手，自动识别靠的是上传文件的文件名里有没有带前缀的提示词
  （`aux_source.filename_hints`，README 第四节第9点）。
- **提示词本身也要挑得够具体**：`filename_hints` 最早给"资本主项目"配的
  是短词 `["主项目","主项"]`，够用是因为当时只有"资本主/子项目"两家打
  平手；后来新增"成本主项目"/"成本子项目"，变成四家打平手，短词"主项"
  会被"成本主项稽核.csv"这种文件名也命中，导致本该识别成功的文件反而
  "分不清"了。现在统一改成带完整前缀的"资本主项"/"资本子项"/"成本主
  项"/"成本子项"，两两互不包含才安全。**新增同类稽核项时，提示词要检查
  "跟现有所有提示词有没有子串关系"，不是看它本身像不像样**（这条教训
  写进了 `config/audit_items.yaml` 开头 filename_hints 那段说明，也写
  进了 `tests/test_matcher.py` 的 `test_auto_detect_does_not_confuse_
  similar_aux_files` 测试里）。
- "是否有差异"标记列（`diff_flag_col`）和标红高亮，判断口径现在覆盖"两边
  压根没按主键对上号"的行（sap_only/aux_only），不只是"匹配上了但字段不
  一致"的行——2026-10 才修的，之前这类行不参与标红，是个遗留瑕疵（README
  第四节第5点）。
- `mode=combined` 的稽核项（SAP/MSS数据已经同在模板一张表里，不用上传
  文件）目前完全不会碰明细表，`diff_flag_col`/标红这些也不会生效——这是
  刻意的选择，不是 bug（README 第四节第3点）。当前6个启用的稽核项全部是
  `mode=split`，combined 模式还没有真实场景验证过。
- **write_summary 的"模板已有数据不覆盖"保护，判断的是 `value is None`，
  不是"是不是0"**——`sample_data/数据稽核模板_原始.xlsx` 里早先给还没
  跑过的稽核项的 PS 表占位用的是数字 `0`（不是真正留空），结果这个保护
  逻辑把"0"误判成"人工已经填好的真实数据"，导致这些稽核项第一次真正跑
  起来时 PS 表的 sap_col 一直刷新不出真实数字。排查过用户真实参考文件，
  确认这些格子在真实模板里是完全空白的，不是"0"——所以这是**样例数据的
  问题，不是 core/report_writer.py 的 bug**，已经把 sample_data 清理成
  跟真实情况一致（见 `test_write_summary_fills_blank_sap_col_but_
  preserves_existing_value` 测试）。以后如果新增稽核项时，PS/SAP
  Summary 表的汇总数字死活刷新不出来，先检查一下对应格子是不是被占位
  成了 `0` 而不是真的空白。
- **【2026-11 修的真实 bug，报的时候用户已经猜对了是脚本问题不是数据
  问题】数字类型主键（比如 Document Number）因为 pandas 把整列升格成
  float64，`matched_count` 变成 0**：辅助系统 CSV 的主键字段只要这一列
  里有哪怕几行是空的，pandas 读出来就会把*整列*（不只是那几行缺失的）
  变成 float64，3900307134 这种整数变成 3900307134.0，跟 SAP 侧（文本
  格式）的 "3900307134" 字面上对不上，导致整列数据一条都匹配不上。真实
  案例是 "Asset Transfer - Asset Transfer Data"，11月导出文件 documentno
  列有4行缺失，2239条记录全部匹配不上。修法：`core/matcher.py` 新增了
  `clean_key_display_value`（数字清洗，去掉多余的 ".0"）和
  `unique_missing_key_token`（真正缺失的值不能转成字符串"nan"，不然两条
  都缺同一个主键字段的记录会被误判成互相匹配上）。**这个修复还带出一个
  连带 bug**：`core/report_writer.py` 的 `_row_key()` 原来对同一行数据
  调了两次（一次写数据、一次标红/标diff_flag），缺主键字段时两次生成的
  随机占位符不一样，导致缺主键的记录（哪怕写对了行）也不会被标红/标记。
  改法是把"这一行该写到明细表第几行"在第一遍就记下来（`row_idx_by_pos`），
  第二遍直接复用，不再重新按 key 查一次。**以后如果某个主键字段是数字
  类型（单据号、编号这种），且来源数据可能有缺失值，要留意这整类问题**
  （两个测试：`test_matching_survives_pandas_float_upcast_on_numeric_key`
  管 matcher.py 这一层，`test_multiple_missing_key_rows_each_get_own_
  row_and_get_flagged` 管 report_writer.py 这一层——这是故意分成两个
  测试的，因为是两个不同文件里的两个独立 bug，连带但不是同一个）。
- **【2026-11 第四轮：SAP/辅助 左右顺序不能只信配置，要按表头文字确认】**
  以前不管是汇总表（PS/SAP Summary）还是明细表，"哪一列是 SAP、哪一列是
  辅助"完全靠 `audit_items.yaml` 里 `sap_col`/`aux_col` 配置的列字母，从
  来不看模板实际的表头文字。真实案例：用户的《数据稽核模板》PS 表某一期
  表头从"E=辅助数据、F=SAP数据"改成了"E=SAP数据、F=辅助数据"（左右顺序
  反过来了，但表头文字本身是对的），而配置还是老的 `aux_col: E` /
  `sap_col: F`，导致写回结果把 SAP 汇总值写进了标着"辅助数据"的列、
  辅助系统汇总值写进了标着"SAP数据"的列——数字本身没错，但标签全反了。
  修法：`core/loaders.py` 新增 `resolve_sap_aux_columns(ws, 配置的sap_col,
  配置的aux_col)`，读这两列表头文字，含"SAP"/"财辅"字样判 SAP、含"辅助"/
  "MSS"字样判辅助；两列的表头方向刚好跟配置相反时才互换，表头是纯字段名
  （没有这种字样）或者方向本来就跟配置一致时，原样信配置，不瞎猜。这个
  函数同时用在三处：`loaders._read_detail_one_side`（读明细表 SAP/辅助
  两侧数据）、`report_writer.write_detail_sheet`（写明细表、标红、
  diff_flag_col）、`report_writer.write_summary_sheet`（写汇总表）——
  明细表是**逐字段**分别判断方向（每个字段读自己 sap_col/aux_col 那两格
  表头），不是整张表只判断一次，所以哪怕以后真遇到"同一张表里不同字段
  左右顺序不统一"这种极端情况也能各自识别对。这也顺带去掉了以前专门为
  POC 写的一个小补丁（`write_summary_sheet` 里原来会在遇到 `item.id ==
  "poc"` 时强制把表头文字改写成"财辅数据"/"辅助系统数据"）——那个补丁
  只是把表头文字摆正、并不会改变实际写入哪一列，现在用通用的表头方向
  判断取代了它，不用再认 `item.id`。**以后如果新增稽核项，不用为这个
  操心**——`resolve_sap_aux_columns` 对所有稽核项自动生效，不需要在
  `audit_items.yaml` 里加任何配置（四个测试见
  `tests/test_header_direction.py`，分别覆盖汇总表方向颠倒、明细表
  字段级颠倒、以及"老模板没有SAP/辅助字样"的向后兼容）。
- **【2026-11 第五轮：辅助数据 column_map 支持"别名"（同一字段多个候选
  源列名）】** 用户确认了"资本主项目"/"成本主项目"实际导出的辅助数据
  表头是 `itemcode`/`itemname`/`investsum`，跟"资本子项目"/"成本子项目"
  的 `projcode`/`projname` 不是一回事——主项目层级用 item 前缀、子项目
  层级用 proj 前缀，是两套命名习惯，不是随便哪个都行。以前
  `standardize_aux_columns()` 要求 `column_map` 里每个 key（源列名）都
  必须在 CSV 里出现，一个字段只能对应一个固定列名，换了名字就直接报错
  "缺少预期的列"。修法：`column_map` 现在支持同一个内部字段名（value）
  配好几个候选源列名（key）——不需要新语法，就是普通字典里同一个 value
  出现两次，比如 `{"itemcode": "主项目", "projcode": "主项目"}`。
  `standardize_aux_columns()` 按 value 把 key 分组，对每个字段去 CSV
  表头里查"这几个候选列名里出现了哪一个"：一个都没出现报错（列出所有
  候选名）、同时出现两个以上也报错（不瞎猜，通常是文件选错了或者别名
  配置本身有歧义）、刚好一个就用它。`capital_main_project`/
  `cost_main_project` 的 `column_map` 已经配了 itemcode/projcode、
  itemname/projname 两组别名，老样例数据（projcode版本）和新的真实
  导出（itemcode版本）都认；`capital_sub_project`/`cost_sub_project`
  没改，还是只认 projcode/projname（用户确认子项目层级就是这样，没有
  别名需求）。**改了别名之后别忘了把新列名也加进对应的
  `aux_source.match_columns`**——不然 `detect_item_for_file()` 自动
  识别打分的时候会漏算实际出现的那个列名，把重合度算低了。测试见
  `tests/test_column_aliases.py`（7个测试：新别名能用、老别名向后兼容
  能用、两个别名同时出现报错、两个都没有报错、没配别名的稽核项不受
  影响、自动识别认得新表头）。
- **【2026-12 第六轮：新增 MLC 稽核项，顺带把 POC 的两处"专属代码"通用
  化】** 用户上传了新版《财辅数据稽核模版》（同一个工作簿里 "MLC"、
  "POC"、"Summary" 三个 sheet）+ 辅助系统导出的 MLC CSV，要求新增 MLC
  稽核项。MLC 跟 POC 是同一套业务逻辑（财辅数据没有独立行项目ID、要用
  复合主键、复合主键里的数值字段需要匹配前清洗/匹配后转回数值），所以
  没有另起炉灶写一套，而是把 POC 原来"写死只给 POC 用"的两处机制改成了
  通用的：
  1. **`core/poc.py` 的 `prepare_poc_frames()`**：抽出通用函数
     `_prepare_finance_anchor_frames()`（标准化字符串字段、按精度取整
     金额字段、规范化"数值但格式不统一"的字段、校验复合主键唯一），
     `prepare_poc_frames()` 和新增的 `prepare_mlc_frames()` 都调用它，
     传不同的 `key_fields`/`round_fields`/`rate_fields` 参数。以后再有
     同类稽核项，照着这两个函数抄一个薄封装就行，不用重新实现校验逻辑。
  2. **`core/report_writer.py` 写回辅助系统数据时"数值字段转回数值"
     这段**：以前写死 `if item.id == "poc" and fc.name in ("加成率",
     "completedtotal")`，现在改成了 `FieldConfig` 上新增的声明式字段
     `numeric_key: bool`（`core/config.py`，有完整说明）——某个字段只要
     同时满足"是复合主键的一部分"+"是数值类型"，就在
     `audit_items.yaml` 里给它加一行 `numeric_key: true`，
     `write_detail_sheet` 看到这个标记就会在写回前尝试把 matcher.py
     清洗成的字符串转回数值（整数转int、否则转float）。POC 的
     加成率/completedtotal、MLC 的 加成率/Income Amount/Cost Amount
     都配了这个标记。**这是纯配置机制，不需要再碰 report_writer.py 的
     代码**——以后同类字段只管在 YAML 里加 `numeric_key: true`。
  3. **`core/poc.resolve_poc_detail_sheet()` 升级**：新模板把 POC 明细
     sheet 固定改名成了 "POC"（不再带年月后缀），函数现在同时识别"固定
     叫 POC"（新标准）和"按月命名 月度POC稽核-YYYY-MM"（旧归档文件）
     两种情况，两者都存在时会报错让用户确认（见函数里的优先级说明）。
     `config/audit_items.yaml` 里 `poc` 的 `detail_sheet` 默认值也同步
     改成了 "POC"（这个值只是占位，app.py 运行时永远会被
     `resolve_poc_detail_sheet()` 的结果覆盖，但测试里如果直接
     `load_audit_items()` 不走 app.py 的覆盖逻辑，要记得手动设成样例
     文件实际的 sheet 名——`tests/test_poc.py::_load_finance_data()`
     已经这么改了）。
  MLC 本身的设计：detail_sheet 固定叫 "MLC"（不需要动态定位），财辅侧
  A-I 列（9字段，比 POC 多一列——Income/Cost Amount 分开），辅助侧写入
  K-S 列，复合主键 WBS+加成率+Contract No.+Income Amount+Cost Amount
  （5字段，比 POC 多一个金额字段）。`app.py` 里原来几处"只对 POC 特殊
  处理措辞"的判断（财辅/辅助系统这套说法），改成了用
  `FINANCE_STYLE_ITEM_IDS = {"poc", "mlc"}` 集合判断，以后再加同类
  稽核项只需要在这个集合里加个 id。测试见 `tests/test_mlc.py`（10个
  测试：样例数据唯一性、端到端全一致、行级差异不被计数掩盖、主键重复/
  缺失报错、自动识别认得 MLC 的 CSV、写回明细表+汇总表数值类型正确、
  `resolve_poc_detail_sheet()` 新旧两种命名都认+冲突时报错）。

## 用户的工作模式（下次对话大概率是这样）

用户通常会上传：①这个项目的 zip，②一份"已稽核"的参考Excel（人工核对过的
标准答案，用来验证改动算出来的数字对不对），有时还有③新的模板样例文件。
常见请求是"新增一个稽核项"或者"优化/新增某个功能"。做完之后的标准收尾
流程：改 `config/audit_items.yaml`（尽量只改这里）→ 必要时改 `core/` 代码
→ 用参考Excel验证数字，新增/更新 `tests/test_matcher.py` 测试 → 更新
README 对应章节（含交叉引用的章节编号，改动数量多的话容易漏改）→ 跑一遍
`python -m pytest tests/ -v` 确认全过 → 清理 `__pycache__`/`.pytest_cache`
→ 重新打包 zip → 用 present_files 交付。

**维护这份文件**：如果这次改动新增/启用了稽核项、加了新的通用机制（像
`diff_flag_col`/`filename_hints` 这种）、或者改了"当前状态"里列出的任何
结论，顺手把上面对应的部分也更新一下——这份文件的价值就在于"一直是准的"，
过期了反而比没有还误导人。
