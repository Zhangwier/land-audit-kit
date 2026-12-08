# 工具规程

Python 3.11+。`python -m pip install -r requirements.txt` 安装工具依赖。只阅读规则和使用母版无需 Python。

> **架构分层约定**：日常批次审查与出稿只需使用**「一、核心主线工具」**；第二部分的旧版多代理台账、独立打印检查工具已归档为专项可选，不再作为默认流程门槛。

---

## 一、核心主线工具（日常批次只用这组）

### 1. 一键两阶段流水线与确定性事实核查

- **确定性算账与要素核查**：`python tools/fact_audit.py <源资料目录> --out <工作目录> [--standards 竹果木标准.json] [--profile 项目配置.json] [--preflight-json 预检.json] [--reserve-ratio 0.15]`
  - 全量读取目录下 `.xlsx` / `.xls`（旧 `.xls` 尝试内存解密），**零幻觉执行五类硬核查**，输出 `fact_audit_report.md` 与 `fact_audit_report.json`：
    1. **表内算术与缓存（`ARITH`）**：土地汇总/明细/竹果木明细逐行复算（面积合、标准×面积/数量、留用地、分项小计、总额）及合计行闭合，标出缺缓存公式。
    2. **跨表勾稽（`CROSS_TABLE`）**：按测量地号比对汇总表、土地明细表、竹果木明细表的在册完整性、姓名、面积与各分项金额。
    3. **竹果木档位与密度上限（`TREE_PRICE` / `TREE_CAP` / `TREE_STANDARD`）**：按“树种＋规格＋单位”匹配价格档，具体档位优先于宽泛档位，计量单位按整值比较（`万棵` 不是 `棵`）。
       - **规格按完整条件核，不按起点数字子串**：每档用 `spec_conditions` 声明度量条件 `{dimension, unit, min?, max?, min_exclusive?, max_exclusive?}`，`dimension` 取树冠/冠幅（crown）、树高/高度（height）、米高围/胸径/基围（girth）、占地/占地面积（occupied_area），`unit` 取米/厘米/平方米。该行规格给出的量测区间必须整体落在档位区间内：范围上界不符、比较方向相反（“以下”对“以上”）、度量维度不符（树高对树冠、冠幅对高度、高度对占地面积）、单位不可换算，都不命中，记“标准待核”。否定写法（如“非新种”“未标冠幅”）不算命中对应关键词；规格未写维度的常规写法（如“4.51米至7米”）按未标维度处理仍可匹配，**已知正常写法保持可读，缺规格或无法解释的条件一律待核**。也兼容 `spec_keywords`（分类档，如小棵/大棵/已挂果）、`spec_patterns`、`spec_equals` 契约。
       - **价格与密度分别选规则**：`density_only` 档只提供每亩上限、不提供单价，因此“未标规格”的行不会因密度口径档而被放行任意单价；匹配到规则但无可用单价时同样记价格待核。
       - **每亩上限**随档位分别给出（不同树种、规格、成片或零星、按亩/棵/株/柱/簇/条各不相同，均以本批依据记录出处），且按树种最具体的档位取上限，不被更宽泛树种的价格档稀释。`亩` 按数量≤地号面积核；`棵/株/柱` 按 `floor(地号面积×上限)` 核；`簇/丛/条` 按占地面积、单价分档，不进“每亩×棵”口径。
       - **共用面积不硬合桶**：只有政策明确同一计数口径（`density_group` 且有出处的上限）的档位才合并核算；同面积上出现不同上限给 `TREE_DENSITY_MIXED_AREA`，上限相同但未声明共同口径给 `TREE_DENSITY_SHARED_AREA_PENDING`，都不凭 cap 数值合并。
       - 没有标准或档位未匹配时一律输出“标准待核”，**不回落果木 100／杂木 200 之类的默认值，也不把“不检查”当“未超限”**。私有政策逐档取值只在私有配置与私有验收中核对，公开文档不列举本机已录入的树种与数值。
    4. **非农用地计青苗（`CROP_ON_NON_FARM`）**：标出存在 `建设用地 > 0` 或 `其他农用地 > 0` 且同时申报基础青苗的地号。
    5. **证件、银行账号与手机号核验（`ID_BANK_PHONE`）**：区分 18 位统一社会信用代码（如 `N1...` 集体组织编码不误报）与居民身份证（校验长度/18 位 ISO 7064 校验码/出生日期）；检查银行账号位数（12–22 位）与科学计数法失真、电话格式，并跨表/跨行检出同人/同地号不一致。

- **一键阶段一预制停靠**：`python tools/run_batch.py stage1 --source <源目录或zip> --out <成果输出目录> --work <工作底稿目录> [--batch 批次名] [--kind auto|land|building|grave] [--stage PAYMENT|INITIAL] [--profile 项目配置.json] [--standards 标准.json] [--table-spec 审核表配置.json] [--recalc wps|excel|none] [--audit-date YYYY-MM-DD] [--force]`
  - 一次串联：只读解包 → `fact_audit.py` 出核查底稿 → 土地自动抽表并用 `build_audit_table.py` 建表重算 → `fill_checklist.py` 按实收载体生成符合性表（缺载体暂填 `/` 不标 `×`）→ `render_opinion.py --blank-findings` 生成待补充意见 Word → 落盘可复用 `table_spec.json`、`opinion_spec.json`、`checklist_spec.json` → 跑 `batch_lint.py` 至 0 ERROR 停靠。
  - **第 10 条依据按批次类别切换**：未显式给 `--bases` 且 `table_spec` 无 `bases` 时，从样板或公共默认值复制的依据若本批为纯坟墓（`kind`/`categories` 只有 `grave`）或纯房屋、构建物（只有 `building`），自动把含土地/青苗主协议关键词（`征地补偿安置协议书`、`地上青苗、竹、果、木征收补偿协议`、`地上青苗征收补偿协议`）的条目换成 `《坟墓迁移补偿协议书》等。` 或 `《房屋征收补偿安置协议书》《征收地上构建物补偿协议书》等。`；混合批次（如 `land+grave`）与显式给出的依据一律不改写，其余第 1–9 条依据原样保留。映射可用 Profile 的 `opinion.protocol_basis_by_kind` 覆盖。显式 `--table-spec` 只写 `rows` 时，用 `--kind` 或载体推断的类别补齐 `kind`/`categories`，避免纯坟墓批次被当成土地批次继续引用土地协议。

- **一键阶段二定稿发布**：`python tools/run_batch.py stage2 --work <工作底稿目录> --out <成果输出目录> [--findings 意见.md或.json] [--profile 项目配置.json] [--rebuild-table --recalc wps|excel] [--force]`
  - 读回底稿 JSON 并写入人工/大模型确认的正式意见、费用核减原因与核查表 `×` 联动，重新生成 Word 意见与核查表（可选按更新后 `table_spec.json` 重建审核表并重算同步金额），再跑 `batch_lint.py` 验收（退出码 0 表示 0 ERROR）。
  - **目标与覆盖保护**：三份成果一律解析到本次 `--out`；换目录时连不重建的审核表也一并另存，旧审核表不回写。写任何成果或 spec 前先预检全部目标、来源与占用：目标必须落在本次 `--out` 内，不得越入送审原件或其他批次。默认拒绝覆盖已有目标；`--force` 只允许覆盖本 run_meta 已登记且哈希未变的自动成果，人工改动、历史稿与未登记文件即使加 `--force` 也拒绝，请改用新的 `--out` 目录另存（旧 meta 无哈希登记时同样只能另存）。拒绝时写 `stage2_refused.json`，spec 与既有三件套逐字节不变。
  - **候选与发布**：先在 `work/candidates/<时间戳>/` 生成候选并过 lint；lint 有 ERROR 时不改动既有成果与 spec，只保留候选并在 run_meta 记 `delivery_pending`（原因 `lint_failed`），修正后可原目录重试。lint 通过才替换目标、读回并写入三份完整 SHA256 与路径。
5. **审核输入的 pending 与已审区分**：`stage2` 不带 `--findings` 时保持 `findings_mode=pending`，意见写“待补充”而绝不写“无”；只有意见文件**显式给出 `findings` 且为空**（或 Markdown 文件里确实没有条目）才记 `confirmed_empty` 并允许写“无”。意见文件缺 `findings` 键（如只有 `{}` 或仅 `reviewed: true`）或显式写 `findings_mode: "pending"|"blank"`，一律保持未审，不把空输入当成“已审无问题”。`findings_source` 同时记录来源路径与哈希，事后可区分“未审”与“已审无问题”。
6. **发布前后双重保护**：候选生成完、正式替换前再预检一次目标——期间若被人工编辑或其它进程写入，整批拒绝发布（`stage2_refused.json` 记 `changed_during_generation`），既有成果与 spec 不动。替换按"先备份原字节 → 逐个原子替换 → 任一步失败即回滚已替换文件并清理临时文件"执行，不留下半更新的一套成果。

### 2. 独立确定性生成器、看图预检与交付体检

### 审前预检与 AI/DSH 看图硬约定

开审前运行一次 `python tools/intake_preflight.py 批次目录 --out 新预检目录`。ZIP 原件只读：`python tools/intake_preflight.py 原件.zip --work-dir 新临时解压目录 --out 新预检目录`；三个位置互不包含，已有输出拒绝覆盖。先读取 `preflight_report.md` 与 JSON，按索引读取 `pages/`。报告与渲染含业务信息，仅存私有底稿或临时会话。

- Excel 全量读取合并单元格、隐藏行、筛选、公式缓存、元信息及字段统计；旧 `.xls` 自动试 `VelvetSweatshop`，在内存解密。需要 `xlrd`、`msoffcrypto-tool`、`olefile`。未缓存公式、不可读载体及无法解析的旧公式列待核，未知不当零；金额/面积按列与原单位分别统计，不把分项和合计重复相加。
- PDF 全量登记物理页、像素暗度及图像哈希。空白候选回源核定；只省略像素完全相同的跨文档重复页，保留原页→代表页映射。文内重复与相似候选仍渲染，避免遗漏签章或手写差别。默认 144dpi，可用 `--dpi 200`；生成图片不等于已审。
- 可选 `--ocr` 调已安装的 `img2excel --text`，抽取协议、开户、变更说明、证卡等页的号码，已有 PDF 文本层优先。启用前确认客户端实际推理目的地和业务资料外传授权；本机客户端可能转发远端，未授权时保留本地预检并列 OCR 待核。`--ocr-timeout 45 --ocr-total-timeout 300` 限制单页与总时间；缺客户端、失败或超时降级并记录。15–20 位长号结合字段分类，位数和逐位冲突标红后核对同一对象；OCR 不替代原图。
- **每轮并行批量 `read_image` 读取 4–8 页**，利用 `maxParallel=10`；尾批不足 4 页时按余量并行。按索引分批，禁止逐页一轮一张串行调用。
- **细字固定三步**：原页定位 → 一次局部裁图＋OCR/投影核定 → 仍不清列待核。局部裁图最多两次；达到上限停止微调坐标，记录原页与缺口。

退出码 0 为预检完成且来源哈希未变，2 为部分载体未完成，1 为参数/执行错误；均不表示业务通过。正式出稿和交付仍使用确定性生成器与 `batch_lint.py`。

- `python tools/excel_snapshot.py 输入.xlsx --output 新结果.json`：读取原值、公式、缓存与隐藏结构，不执行公式。
- 工作簿报加密（BIFF8 FILEPASS 或 xlsx 加密包）时先试 Office 默认写保护口令再转换读值，不直接记为缺件：用 msoffcrypto 试默认口令解密，成功后用表格软件另存为 xlsx 再读；确属无法解密才记载体已收、内容未核，且不据此生成正式意见条目。
- `python tools/decimal_recalc.py 输入.json --output 新结果.json`：Decimal 独立复算，数值用十进制字符串，未知用 null。示例见 `examples/recalc.json`；基数、比例和取位来源于当前依据。
- `python tools/unzip_gbk.py 原件.zip 新目录`：中文文件名解压；来源副本另存。
- PDF 定位、图面差异、Office 整包差异、证据索引用 `pdf_locator.py`、`pdf_inspect.py`、`redline_compare.py`、`office_package_diff.py`、`evidence_index.py` 的 `--help`。这些工具辅助定位和结构检查，图面判断须回看原图。
- `python tools/output_mapping_check.py --help`：审核表和来源映射核对。
- `python tools/audit_ref_repair.py 输入.xlsx --output 新候选.xlsx --block 基础青苗 [--json 报告.json]`：人工从明细表整块删除某个补偿板块后，清除汇总表该板块的残留公式。**三张前置条件缺一不可**：①汇总与明细两张表的 layout 都已按实际表头/合并区域识别（未识别不等于“板块已删除”）；②汇总确有该板块、明细表头任何位置都不再出现该板块；③板块内没有手工录入值。满足后只清两类公式：直接引用 `#REF!` 的，以及可证明只依赖该板块自身单元格的派生合计（显示用条件如 `COUNTA`/`COUNTIF` 的引用先剥离，不构成依赖证据）。仍读板块外金额或跨表的公式**保留不动并逐格记录**，板块外的残断引用整体拒绝。不使用 `IFERROR` 吞错，不改任何送审/审核数值、列宽、打印区域与隐藏设置；输入只读、输出必须换新文件。
- `python tools/wps_recalc.py 已变更候选.xlsx --output 新文件.xlsx --pdf-dir 新目录 [--engine wps|excel] [--json 重算报告.json] [--export-json export.json]`：对**实际发生变更且有公式**的文件在私有 Office 实例中整本重算、保存后重新打开读回，逐表导出 PDF 并记录逐表错误值、未缓存公式、重算前后的值漂移与 PDF/页面哈希。**空行判断按整行无字面数据**，不再只看 A 列（合并地号续行、A 空但其他栏有数据都不是空白行），因此不会把缺缓存的真实数据行当成正常空串。文件没有公式可重算时用 `--export-only`：只读打开原交付文件导 PDF，不改写字节，保证页图与交付哈希一一对应。不改版面（与 `print_layout`／`office_export` 的排版职责分开）。`--export-json` 可直接交给 `print_check.py inspect` 做逐页看页验收。
- 土地表在明细 BO 填行政村、BP 填地类，扩行后执行 `python tools/land_summary.py 输入副本.xlsx --output 新表.xlsx --detail-end-row 实际明细末行 --fill-summary [--merge-village] [--row-height 40]`。明细起行为6；合计与打印区外说明不纳入范围。工具按村和地类重建汇总并保留未确认金额的空白；不会覆盖输入或已有输出。加 `--merge-village` 时纵向合并同村单元格并重锚 SUMIFS 首格及合计行非空守卫；加 `--row-height` 统一汇总数据行与合计行高。审核数量、标准、取位仍须按本批依据确认。

## 项目 Profile 与确定性出稿 / 体检（推荐入口）

- 项目 Profile 契约见 `contracts/project_profile.schema.json`，脱敏示例见 `examples/project_profile.example.json`。实际业务执行时优先传入本机 `--profile` 配置（集中定义类别命名与两项/三项连词、标题折行、委托句、禁用词、抑制清单、核查表隐藏行与汇总表行高合并习惯），不再手写一次性修补脚本。
- `python tools/build_audit_table.py --input 审核表配置.json --output 新审核表.xlsx [--profile 项目配置.json] [--recalc wps|excel] [--force]`：按 `land` / `building` / `grave` 从对应空白母版确定性生成补偿审核表，自动写入单页眉并把有页眉工作表的 `print_area` 起点对齐至第 2 行避免双标题，显式写入金额 `0.00` / 面积 `0.0000` 数字格式并放宽列宽，正确处理单行（`n=1`）及多行插删行后的合计/`SUMIFS` 范围、待核空值守卫与公式行锚点。另支持 `python tools/build_audit_table.py --extract-land-summary 汇总表.xlsx --out-spec 审核表配置.json` 从已有标准土地汇总表反抽规范配置。
- `python tools/render_opinion.py --input 意见配置.json --output 新意见.docx [--profile 项目配置.json] [--blank-findings] [--force]`：按阶段（INITIAL / PAYMENT）从空白母版渲染 Word 意见；自动保留金额与受托句下划线及 `w:rFonts eastAsia`、右对齐日期、分项合计校验、无青苗过滤相关依据、抑制清单过滤、按符合性表顺序与页码分组排序并连续重编；默认开启段落防拆页保护（`keep_together`，附表段配 `keep_with_next`），当存在非零核增减但未提供 `amount_findings` 时返回提示提醒同步补写`（二）补偿费用审核`原因。支持 `--blank-findings`（或 spec 中 `findings_mode: "pending"|"blank"` 及 `pending_placeholder`）用于两阶段预制停靠：跳过固定条款注入，将合规性审查/初审正文输出为`（合规性审查意见待补充）`/`（初审意见待补充）`或空白段落而非“无”，并与非空 `findings` 互斥校验。
- `python tools/fill_checklist.py --input 核查配置.json --output 征地拆迁资料符合性核查表（改）.xlsx [--profile 项目配置.json] [--strict] [--force]`：按阶段与显式类别隐藏无关行、无土地青苗时隐藏第 39 行、重新锚定 A 列阶段合并单元格、清除隐藏行旧批占位，并按 `clear_template_notes`（默认开启）清空 F 列模板说明备注；按 `direct_print` 直接保留主表打印，校验扫描类行不得只勾电子版及可见编号行不得全空（发出警告）；传 `--strict` 时标 `×` 缺少 `opinion_ref` 或可见编号行留空即报错。
- `python tools/batch_lint.py <批次目录或总目录> [--profile 项目配置.json] [--stage auto|PAYMENT|INITIAL] [--json 报告.json]`：零配置批量交付体检器，无需手写逐批坐标 JSON 即可自动核对文件完备性、串批与残留占位、两项`及`/三项`、`连词与标题折行、禁用词与抑制清单、金额大写及基本情况分项合计闭合、非零核减未写原因（`FEE_DELTA_MISSING_REASON`）、下划线与 `eastAsia` 字体、附表与审核表页眉一致、核查表阶段/第39/48行/可见行留空（`CHECKLIST_BLANK_ITEM_ROW`）/`×` 与意见条号及对象交叉核验（`CHECKLIST_OPINION_REF_INVALID`、`CHECKLIST_OPINION_REF_MISMATCH`）、审核表错值/页眉与第1行双标题（`DOUBLE_TITLE`、`MISSING_HEADER`）/数字格式（`MONEY_NUMBER_FORMAT`）/打印区域（含逗号多区）/缩放口径（`fitToPage` 与百分比 `scale` 并存报 `CONFLICTING_PAGE_SETUP`、缺单页宽报 `MISSING_FIT_TO_WIDTH`、土地多分区明细残留分列符报 `UNEXPECTED_COL_BREAKS`、打印区域退化成单段整表报 `DETAIL_SINGLE_PRINT_RUN`，`打印_` 辅助表跳过）/辅助列隐藏/空行残留数，以及意见位数标签/多余引号（`OPINION_STYLE_DIGIT_COUNT_TAG`、`OPINION_STYLE_QUOTED_VALUE`）与标点编号。当合规性审查/初审正文为空或`待补充`占位且无编号意见时触发 `WARN: BLANK_COMPLIANCE_SECTION`（不阻塞阶段一预制 `errors=0`，但核查表标 `×` 仍报 `CROSS_WITHOUT_OPINION` `ERROR`）。退出码 0 表示 0 个 ERROR，2 表示存在 ERROR，1 为参数错误。
  - **按实际栏目识别，不按固定坐标**：从工作簿真实表头与合并区域建立“类别／金额／标准／数量／面积／辅助”栏目映射。金额小数位只查实际金额栏（标准、单价、面积、数量不再误判）；旧版坟墓汇总（`D` 穴数、`F` 送审金额、`I` 审核金额）与现行模板两套布局都能定位送审／审核金额；明细表删除整个板块后其余板块整块移列（如竹果木移到 `AD:AP`、辅助字段移到 `AU:AY`）仍按表头识别；辅助列按表头关键词定位并检查隐藏（找不到辅助列时给 `AUX_COLUMNS_NOT_FOUND` 提示，而不是按不存在的 `BL:BP` 报错）；确实无法识别布局时报 `UNKNOWN_AUDIT_LAYOUT` 并在类别联动上记待核，**不默认“本批无竹果木／无青苗”**。隐藏区域照常检查：错误值与公式文本中的 `#REF!` 都会报（`EXCEL_ERROR_VAL`、`BROKEN_FORMULA_REFERENCE`），缺缓存照常提示。
  - **`×` 与意见的覆盖联动**：每个标 `×` 的行必须能用说明列“见意见第N条”或项目 Profile 的 `checklist.cross_row_map` 指明由哪条意见覆盖；说明缺失且无内部映射报 `CROSS_ROW_WITHOUT_MAPPING`，内部映射指向的意见里找不到对应对象报 `CROSS_ROW_MAPPING_UNMATCHED`，同一意见被多行引用而说明列未写覆盖范围（整卷/随卷/附件）时提示 `CROSS_OPINION_SCOPE_UNDECLARED`。一个“缺协议整卷”问题可以对应其随卷附件缺失，但映射必须逐行写明，不得用一条意见笼统覆盖所有 `×`。

---

## 二、历史多代理与专项工具（归档保留，非默认主线）

> 以下工具保留向后兼容与回归测试支持，仅供特定多代理或桌面 COM 专项复核按需调用；**日常批次不再要求先跑以下流程**。

## 逐项检查台账（可选）

`python tools/ledger_check.py catalog --module land --mode FULL --stage INITIAL --full` 查看具体检查动作。`init --objects 对象清单.csv --project 本次项目 --output 新台账.json` 初始化；`check 台账.json --verify-sources --output 新报告.json` 校验来源哈希与记录约束。

保留 schema_version=1.0、检查 ID 与既有契约，字段和状态见 [台账契约](ledger-contract.md)，机器约束见 `contracts/land_audit.schema.json`。PASS/FINDING/NA 是检查记录状态；COMPLETE_RECORDS 只表示记录完整，business_verified 保持 false。专项范围不确认采用金额。原始文件覆盖分母需另行核对。

## 交接与安全发布

运行清单字段：`package`、`batches`；每批 `id/name/info/inputs/outputs`，outputs 含 audit/materials/opinion 的绝对路径。materials 指向本批目录的 `征地拆迁资料符合性核查表（改）.xlsx`。运行 JSON 路径全部使用实际绝对路径，模板和示例中的相对路径只用于说明。

```
python tools/workflow_state.py init --run-dir 运行目录 --input 运行清单.json
python tools/workflow_state.py status --run-dir 运行目录
python tools/workflow_state.py record --run-dir 运行目录 --input 交接事件.json
python tools/workflow_state.py guard --run-dir 运行目录 --batch 批次ID --file 登记成果
python tools/workflow_state.py guard --run-dir 运行目录 --batch 批次ID --role writer --file 登记成果 --candidate 候选稿
```

角色 prepare/gemini/table/writer/verify/review/final；状态 pending/running/waiting_input/waiting_user/done/failed/canceled。先登记 running 和真实 task_id，再发布或登记 done；等待时保留 task_id。同角色全轮只用一个活跃 ID。

done 需要 artifacts 的实际文件，pending 为空；table 覆盖两张表，writer 覆盖意见。`record` 不能认领历史稿。guard 查询不写入，给 candidate 才发布：检查占用与哈希，备份未被人工改变的自动旧稿，写入后读回确认。失败保留候选与delivery_pending，状态显示候选稿待交付；全部登记成果读回哈希一致后才完成角色。历史、人工删改、历史路径移动均保护；受保护返回2，参数错误1，成功0。review/final=done还要求有效check_report。

## 成果核验

`python tools/check_outputs.py check --input 核验配置.json --output 新报告.json`；显式给 batch/stage/files、money、formulas、materials、coverage、opinion_sources、print_report。位置由制表和核实交接，缺定位、缓存、回源或打印记录记未验证。money key submitted/audited/delta，金额用字符串；loc 给 file/sheet/cell 或 Word paragraph 与唯一捕获 pattern；大写金额加 kind=uppercase。初审不强加金额页。names 和 equations 可核标题及金额关系。特殊批次编码可给 batch_pattern；项目特定禁用名称或错名模式由 forbidden_name_terms / forbidden_text_patterns 配置提供，不按通用规则外推。

materials 的 carrier=electronic/scan/both/na/missing/unknown，content_status 单独记录 confirmed/missing/na 或待核；整批缺件需 scope=whole 与 opinion_text。coverage 含 expected_objects/objects/expected_problems/problems，各项有 refs 和 confirmed/unfounded/na 等结果，存疑保持未验证。opinion_sources 为全部编号意见给 paragraph/source，自动条目需要 decision=confirmed；historical=true 时格式命中只给建议。

打印报告版本2由下节入口产生，含当前成果、PDF、逐页图片哈希、软件版本、页对应关系、实际尺寸与字号，以及每页看图记录。旧版布尔标记不满足新版验收。工具返回0只证明配置内检查通过，不替代业务判断；2为失败或未验证，1为输入/执行错误。

## 统一制表、重算与打印验收

`python tools/print_layout.py 工作副本.xlsx --config 打印配置.json --output 新候选.xlsx` 设置打印并生成 `新候选.xlsx.layout.json`。土地在现有汇总表、明细表设置 A4 分页；核查表配置 `"direct_print": true` 时直接隐藏无关行、重锚 A 列并在原主表设 A4 纵向打印，不生成 `打印_资料符合性` 副表；其他类别按模板的打印配置生成。扩行、删行或类别改变后重新生成。输入与输出使用不同路径。

打印配置示例：

```json
{
  "template_category": "land_tree",
  "categories": ["land", "crop", "tree"],
  "stage": "INITIAL",
  "project_name": "合成示例项目",
  "batch": "示例段第一批",
  "title": "示例项目示例段第一批",
  "compensation_name": "土地、青苗及竹果木补偿",
  "end_rows": {"补偿审核明细表": 8, "补偿审核汇总表": 8}
}
```

类别以模板清单为准，`categories` 填本批实际类别。阶段为 INITIAL / PAYMENT / SETTLEMENT，`end_rows` 填合计前最后一行。土地的 `title` 是经认可的项目简称及批次组成的标题前缀，省略时取项目与批次；工具追加 `compensation_name` 与“审核汇总表”或“审核明细表”。`margins_mm` 可覆盖边距。行政村以本批原件为准。

落盘只保留一种缩放口径：设百分比 `scale` 的表明细与汇总同时把 `pageSetUpPr.fitToPage` 置 `False` 并清空 `fitToWidth`/`fitToHeight`（不保留模板继承的冲突态）；坟墓、房屋走单页宽（`fitToPage=True`、`scale=None`、`fitToWidth=1`，明细 `fitToHeight=0` 允许纵向续页、汇总 `fitToHeight=1`），并清空模板继承的手动分列符。土地明细按“土地／青苗／竹果木”可见大分区各成一段打印区域，整块隐藏的分区不占段，合计与备注并入最后一段。`batch_lint.py` 对可见审核表核对这套口径：`fitToPage=True` 与百分比 `scale` 并存报 `CONFLICTING_PAGE_SETUP`，`fitToPage=True` 但 `fitToWidth` 缺失或非正报 `MISSING_FIT_TO_WIDTH`；土地多分区明细残留手动分列符报 `UNEXPECTED_COL_BREAKS`，打印区域段数少于可见分区数（退化成单段整表）报 `DETAIL_SINGLE_PRINT_RUN`。`打印_` 辅助表不参与这几条门禁。

`python tools/office_export.py --config 导出配置.json --output 新导出目录 --engine wps` 使用独立 WPS 实例；交付给 Excel 用户时选择 `--engine excel`。需相应桌面软件及 Windows pywin32。程序按布局重算、保存、重新打开并导出 PDF。土地汇总设置横纵各一页，明细按指定列分区并允许纵向续页；在选定软件中出现意外横向断页时收紧明细缩放。导出目录的工作簿是带重算缓存的待发布候选。归属探测只在应用自身 `Hwnd`/文档窗口 `Hwnd` 上取 `GetWindowThreadProcessId` 反证；`Windows`/`Documents` 存在却读不到 `Count`（含 Count getter 抛出的 `AttributeError`，只有静态确实没定义 Count 的替身才视为 0）、或计数为正却取不到句柄时直接报 `OfficeOwnershipError`，绝不回落到 `Documents.Add()`。读完哨兵窗口 `Hwnd` 立即丢弃本地 window 引用，`finally` 再清空 window/reference/document/application（application 的 Documents 集合可能仍持有未关闭哨兵）。已证明归属后哨兵文档 `Close(False)` 失败时只把错误格式化为字符串再 `from None` 抛出，不带原异常链，文档对象可被回收。归属探测前的进程快照任何异常（含 `ImportError`）都包装成 `OfficeOwnershipError`，pywin32 是否安装只由验收入口 `com_environment()` 判定。

```json
{
  "batch": "【批次全称】",
  "files": [
    {"kind": "audit", "file": "【新审核候选绝对路径】", "layout": "【其layout.json绝对路径】"},
    {"kind": "materials", "file": "【新符合性候选绝对路径】", "layout": "【其layout.json绝对路径】"},
    {"kind": "opinion", "file": "【新意见候选绝对路径】", "font_pt": 14}
  ]
}
```

完整批次登记三件套。只制表或专项导出相应子集。核查表导出为 `征地拆迁资料符合性核查表（改）.xlsx`，初审与正式审核 Word 分别沿用所选母版字号及版式。

1. `python tools/print_check.py inspect --input 新导出目录/export.json --output 新看页目录` 解析并渲染全部物理页，检查 A4、标题、重复表头、分区、字段和合计。土地表从保存文件读回 A1 及页眉22磅加粗，并记录 PDF 实测字号供看页判断。按 100% 输出的其他布局继续检查实际字号下限。
2. 实际查看每页PNG后写看页决定JSON，pages 的键取报告中的每页id；每页记录 reviewer 与 checks，checks 必须逐项包含 text、borders、title、total、pagination、readable 的真实布尔结果。生成图片本身不是看页。
3. `python tools/print_check.py review --input 新看页目录/print_report.json --decisions 看页决定.json --output 新打印验收.json`：重读PDF和图片验证哈希及对应关系，自动失败与未完成项不能靠布尔标记消除。
4. 使用guard发布导出候选并确认磁盘读回。`python tools/print_check.py rebind --input 新打印验收.json --files 交付路径映射.json --output 新交付打印验收.json`：映射为 kind→实际绝对路径，仅允许字节与重算候选一致，保留原PDF与每页图证据；新报告及相邻导出记录均保留。
5. 成果核验配置的 files 与 print_report 指向当前交付文件及新交付打印验收报告，再运行 check_outputs。任何保存或改稿导致哈希变化后重新导出、看页及核验；旧版报告只保留为历史证据。

Gemini 分组结果：`python tools/check_outputs.py split --input 批次清单.json --response 组审核.md --output 新报告.json`。清单每项 batch/output，以完整 `## 批次：` 标题对应，报告 completed/missing/duplicate/unexpected/protected_conflicts；缺节单独续做，不按返回顺序猜批次。

排版折行检查：`python tools/wrap_check.py 导出.pdf [更多.pdf] [--json 报告.json]`。逐行比对导出 PDF 的文字行框，左边界对齐、行距正常但上一行右侧仍有余量时，判为单元格被压窄导致的被迫折行。退出码 0 表示未发现，2 表示存在可疑折行，1 为参数或依赖错误。它只看折行形态，不判断文字对错；表格列宽行高仍须按 `../rules/format.md` 的版式条款调整后重新导出。

## 回归与公开包

测试分三层，标记在 `tools/tests/conftest.py` 集中登记，`pytest.ini` 只声明标记名；测试模块不导入 pytest，`python -m unittest discover -s tools/tests` 照旧可用。

- `-m fast`（别名 `-m ast`）：决策快测，覆盖规则/格式判定、竹果木档位与密度、土地汇总、引用修复、PDF 分卷计划与限额直通、版本与哈希校验。不碰 Office、浏览器、子进程与真实锁等待，目标 8 秒内。
- `-m serial`：必须串行，含 Windows 文件占用与独占句柄、共享浏览器锁、子进程启动、真实等待。
- `-m office_real`：真实 Office/WPS 验收入口，未设 `LAND_AUDIT_OFFICE_REAL=1` 时跳过。

将 LAND_AUDIT_TEST_DIR 设置为本次工作目录后：

```powershell
python -B -m pytest -p no:cacheprovider -q tools/tests -m fast --durations=15
python -B -m pytest -p no:cacheprovider -q tools/tests            # 全量，须 0 failed
python -B -m unittest discover -s tools/tests -p test_*.py        # 兼容入口
```

pytest 只是开发与验收依赖，运行工具链本身不需要；`-m fast` 的节点名单在 `tools/tests/conftest.py` 维护，新增缓慢用例时把它留在集成层即可。

`python tools/bench_performance.py --baseline 改前快照 --candidate 当前树 --manifest 基准清单.json --work-dir 新目录 --scenarios patch,stage1-5,stage1-10,pdf-fit,pdf-large,pytest,pytest-fast,stage1 --repeat 5 --report 报告.json` 用同一份清单在改前改后两棵树分别冷跑。

- **同覆盖面**：`pytest` 先收集两棵树的用例节点，只跑交集；`pytest-fast` 只跑候选 `fast` 名单中基线也有的节点，单独统计，绝不拿候选快测对比基线全量。基线自身就不稳的节点用 `--exclude-nodes` 或清单 `exclude_nodes` 在**两棵树**同时排除，并在 `coverage.excluded_flaky_in_baseline` 原样列出。
- **逐轮逐节点结果**：每轮 pytest 写 JUnit XML 记录每个用例的 passed/failed/skipped。缺 JUnit、解析为空或 XML 编码未知（`LookupError`）都直接判该轮失败（不凭退出码 0 放行）；JUnit 的 `classname::name` 必须与请求的用例节点**逐一对应**（`tools/tests/a.py::Cls::test_x` → `tools.tests.a.Cls::test_x`）。节点收集与映射只对首个 `[` 之前的路径/类名做分隔符归一和 `::` 拆分，参数化 `[...]` 内的 `::`、反斜杠原样保留；缺节点或多出节点分别列 `missing_nodes`/`unexpected_nodes` 并判该轮失败。同一棵树各轮之间、以及基线与候选同一轮次之间，逐节点状态必须完全一致，否则标 failed 不可比，并列出变化节点。
- **候选全量回归门**：默认额外跑一次不计时的候选全量，除退出码 0 外还要求 JUnit 非空且无缺节点；候选收集到 **0 个节点**也判 `failed`（不能以 `skipped` 放行空套件），任何失败传到总退出码（`--skip-regression` 可关）。
- **冷暖双向实测**：PDF 场景按每轮报告的 `cache_hit` 归类为 `no-cache`/`cold`/`warm`。在支持扩展策略（`--size-policy`）的树上，`cache_hit` 必须是真实布尔值：缺字段、字符串 `"false"`/`"true"`、`0`/`1` 或 `None` 一律记录错误并判场景失败，不做 `bool()` 强转；旧树没有该字段且根本不跑缓存，此时按无缓存对照处理。计划冷建却命中、计划热跑却未命中、无缓存对照却命中，任一方向不符都直接判失败；每个 `<样本>::<模式>` 的成功轮数必须等于 `--repeat`。样本键用清单条目 `id`，未给则 `<file>@<max_bytes>`，同一原件不同限额不会混成一个指标；报告同时保留 `file` 与 `max_bytes`。
- **失败即非零**：任一场景失败保留完整错误明细（含 pytest 失败节点、stage1 stderr），不进加速比表，`main` 返回非零；对比表中任一侧 status 非 `ok` 且不是双方都 `skipped` 时，条目一律记 `failed`（附两侧 status），绝不借用另一侧的 `ok`；未就绪入口记 `skipped` 并注明缺哪个入口。
- **真实分阶段计时**：工具通过 `tools/stage_timings.py` 的 `with stage(...)` 记录 unpack/inspect/extract/fact/build/checklist/recalc/export/render/lint/integrity 等，设置 `LAND_AUDIT_TIMINGS` 后落盘，基准报告汇总到 `stages`。父子阶段不重复计算（子阶段耗时从父阶段扣除，`begin/end` 与 `replace_stage()` 也计入父级）；`build_audit_table` 自报的 `build_seconds`/`recalc_seconds` 先 `replace_stage('build', …)` 再用 `record_child('recalc', …)` 计入外层，`total` 的独占时间因此不会重复包含 recalc。`replace_stage()` 在已有落盘段时只替换新的未提交部分，`COMMITTED` 绝不倒退，无新段直接替换会报错。`flush()` 只提交增量且**真正写盘成功后才提交**（无目标路径、未写磁盘时不推进 `COMMITTED`），通过同目录临时文件 + `os.replace` 原子落盘，失败时清理临时文件、保留磁盘原文件并保留进程内测量供重试；已有计时文件只有真正的 0 字节才当空文件，非空纯空白或非有效 JSON 对象一律抛错而不是静默清空。pytest 场景是多次单测累加，不冒充单批成本，故不填 `stages`。

清单示例见 `examples/bench_manifest.example.json`，`synthetic` 样本只在工作目录生成（可带随机图片造出超限多卷样本），不读业务原件。

`python tools/build_public.py` 更新阅读版和清单；`python tools/public_check.py --release --manifest public_manifest.json --denylist 私有敏感词.json` 检查入口与模板齐全、清单完整、白名单文本和 Office 全包，报告不输出敏感命中原值。维护者仍需人工抽查。`python tools/build_public.py --zip 输出包.zip --denylist 私有敏感词.json` 严格按清单打包，包含各文件校验值；.local、凭据、真实原文和旧 Git 历史不入包。
# 收件依据与回填

两个阶段均输出 `checklist_receipts`。其中 `48/scan` 表示第 48 行扫描件还需回看，`legacy_unverified` 表示旧底稿没有逐行来源。可在 `checklist_spec.json` 的 `receipt_review` 查看本批相对路径。独立文件名可确认对应载体已收；合卷内的照片、权属协议、证件与开户凭证逐项回源。一次外部意见录入完成后仍需单列未核收件项。

回看后在阶段二原有 findings JSON 中填写 `checklist_updates`。例如 `{"checklist_updates":{"48":{"scan":"√","reviewed_sources":{"scan":[{"file":"照片/地块甲.jpg"}]}}}}`。PDF 依据另写从 1 起算的物理页 `"page": 3`；确认全批已查且未附的可选材料填 `"scan":"/"`，对应依据可用 `[{"scope":"batch"}]`。路径和页码会校验，照片的对象、用途及协议签章须由回看原件的人判断。
