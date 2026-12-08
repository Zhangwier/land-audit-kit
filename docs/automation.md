# 指定批次连续自动审核

`tools/audit_automation.py` 接收一个已指定的批次目录或 ZIP，连续执行原件快照、审前预检、预制三件套、PDF 压缩及分卷、Gemini 浏览器初审、Codex 独立回源复核、三件套定稿、Office 实际打印检查和成果登记。不扫描新批次，不安装常驻服务。

```powershell
python tools/audit_automation.py --source "原件目录或zip" --work "新底稿目录" --out "新成果目录" --reference "本批适用依据目录"
```

原件、底稿和成果目录须互不包含。一个命令处理一个批次；多个批次分别运行，现有 Gemini 浏览器锁仍串行排队。原件与历史/人工成果只读。新成果目录只留两份 Excel 和一份意见 Word，其余原件快照、页码映射、模型结果、意见处置、质检、打印 PDF/PNG、版本哈希都落底稿。

本机存在 `.local/project_profile.json` 和 `.local/tree_standards.json` 时自动使用；其他项目须显式传 `--profile` / `--standards`。依据用 `--reference` 指定完整原文文件或目录，可重复；JSON 标准索引和旧定稿不替代当前政策原文。`--gold-sample` 可传最新文笔范本；`--bases` 可传依据文字数组 JSON。请款默认 `--stage PAYMENT`，初审传 `--stage INITIAL`。房屋构建筑物和坟墓沿用现有工具边界，须传已回源的 `--table-spec`；缺它时明确待核，不伪造三件套。

PDF 上传副本默认走限额内直通（见下节）。需要同输入对照旧压缩行为时传 `--pdf-policy compact` 或 `--pdf-policy legacy`，需要更严校验时传 `--pdf-verification strict`，复用已验卷时传 `--pdf-cache-dir`。

本机快捷入口自动读取 `.local/config.json` 的成果、底稿、Profile、标准与 Gemini 桥路径，默认把项目共享文件目录作为本批依据输入；也可在私有配置设 `automation_reference_paths` 指定已整理的依据目录。

```powershell
python tools/run_local_audit.py "指定批次目录或zip"
```

该入口只处理明确传入的批次。自动生成带时间戳的新底稿与成果目录；初审加 `--stage INITIAL`，依据可用 `--reference` 覆盖，底稿与成果可显式传 `--work` / `--out`。恢复须给上次两处目录，避免误建第二轮。

大批次默认按8个对象一组复核，全局组负责候选处置、文件页覆盖和收件判断，各对象组核对应必查项。已完成组保存原件版本与结果哈希，失败后只续跑未完成组；可用 `--review-group-size` 调整为1至20个对象。

## 压缩与模型调用

默认 `--pdf-policy fit`：上传常见路径先看体积，原件可读、非空、未加密且不超过 90,000,000 字节（含恰好 90,000,000）时，校验输入 SHA256 后直接复制为符合原命名规则的一卷，复制后核实际字节、SHA256 与页数 `[1, page_count]`，不进入压缩、`insert_pdf` 或 72dpi 逐页光栅校验，因此 `trial_writes=0`、`pixmap_calls=0`。超过限额才回退到无损优化与按实际体积分卷；该回退仍做逐页 72dpi 像素比对后才记 `content_verified`，在 T5 的结构摘要校验器上线前不靠“尺寸+文本+批注数”冒充已验证。

加密门禁认 PDF 的真实加密状态：AES 文件即使空用户口令也会被 `needs_pass=0` 放行，因此用 `xref_get_key(-1, 'Encrypt') != ('null','null')` 查 trailer 的**精确** `Encrypt` 键（子串匹配会把只含 `/EncryptionNote` 的合法 PDF 误拒），再叠加 `is_encrypted`，任一命中即拒绝。

`--pdf-policy compact` 保留原行为（先无损、再按模式有损重写，只选实际更小的副本，再分卷）；`--pdf-policy legacy` 用旧的 `garbage=4` 压缩级别做同输入对照。`--pdf-mode balanced` 仍以 200dpi、JPEG 质量 85 重压高分辨率图片并保留彩色红线和文本层，有损件标 `content_verified=false`，只供初审。`--pdf-verification auto|strict` 控制校验强度：`strict` 对无损重写与分卷额外做逐页文本/结构比对。

`--pdf-cache-dir` 的键含原 SHA256、限额、策略、DPI、质量、校验强度与算法版本。**缓存只存内容**：manifest 仅保留白名单字段，卷文件固定命名 `part_0001.pdf`、`part_0002.pdf`……，绝不存 `original`、`filename_prefix`、`content_verified` 等会覆盖本次报告的字段。命中时原件标识与卷名按本次 `original_name`/`filename_prefix` 重新实例化，并逐项重验 `max_bytes`、当前原件 SHA256、源 PDF 真实页数、`original_to-original_from+1 == upload_pages`、每卷存在性/字节/SHA256/实际页数、加密门禁、复制后读回字节与哈希，最后再做一次原件终验。条目还必须与**本次请求参数**逐项相等（`size_policy` / `requested_mode` / `dpi` / `quality` / `verification`），不是只做类型合法检查：键位被人手工放错或改动时按未命中重建，绝不用另一套参数的结果回答本次请求。

限额内 `fit` 命中额外强制「只有 1 卷、覆盖 [1, page_count]、卷文件**实际字节数与 SHA256 直接等于本次 source**」——不采信缓存自报的哈希，因为直通保证就是字节相同；满足才记 `verification_method=cache-byte-identical` 与 `content_verified=true`，否则按未命中重建。坏 JSON、`null`、数组、字段类型不符、缺卷、卷文件不是能打开的 PDF（`pymupdf.FileDataError`/`RuntimeError`/`OSError` 一律吞掉）、锁等待超时，都按未命中重建，绝不抛异常；唯一继续上抛的是「处理期间原件发生变化」。

缓存目录在 `.resolve()` **之前**检查 symlink/junction（含祖先路径、缓存内 `manifest.json`、每个卷文件与锁文件），且必须与原件、参考资料、底稿、成果目录互不包含；参考资料是单个文件时，既检查该文件自身与祖先不是链接，也保护其所在目录。Python 3.11 及更早没有 `Path.is_junction`，此时用 `os.lstat()` 的 `FILE_ATTRIBUTE_REPARSE_POINT`（`st_reparse_tag == IO_REPARSE_TAG_MOUNT_POINT`）兜底识别 Windows junction；`lstat` 报 `FileNotFoundError`/`NotADirectoryError` 表示路径尚不存在，按**非链接**处理，否则新建输出目录和首次新建缓存键会被误拒。`Pipeline.__init__` 用真实业务路径校验 `--pdf-cache-dir`，不依赖附件阶段的快照路径。同一缓存键读写都加键锁，**读侧先取锁、再在锁内检查条目目录与 `manifest.json` 是否存在**：先查存在性会在写侧「移走旧目录、换入新目录」之间误判未命中，因此缓存根存在就进锁。锁被占用时短暂重试，窗口由 `LAND_AUDIT_PDF_LOCK_WAIT` 控制。写入先在独立短名临时目录写完并校验全部卷与条目，再原子发布：键位被普通文件占用走 `unlink()` 清理，旧目录先移开，`os.replace` 失败则尽力还原旧条目，避免一次失败把可用缓存清空；发布前对目录（含 Windows junction）统一用 `_is_link()` 拒绝链接。

每次报告在保留 `parts`、1-based 原物理页范围与 `content_verified` 的同时增量记录 `verification_method`、`cache_hit`、`trial_writes`、`pixmap_calls`、`timings` 与 `size_policy`、`max_bytes`，可直接进基准对比。

压缩工具可单独运行（独立调用默认仍是 `compact`，保持旧压缩与回归口径）：

```powershell
python tools/pdf_prepare.py "原件.pdf" --out "新上传副本目录" --mode balanced
python tools/pdf_prepare.py "原件.pdf" --out "新上传副本目录" --size-policy fit --cache-dir "缓存目录"
python tools/pdf_prepare.py "原件.pdf" --out "对照目录" --mode lossless --size-policy legacy --verification strict
```

Gemini 默认复用同工作区 `gemini-web-bridge/gemini_task.py`，可用 `--gemini-bridge` 改路径、`--gemini-model` 改档位。继续使用共享浏览器锁和既有登录态；本工具不复制凭据、不修改浏览器配置。Codex CLI 从 PATH 或桌面版安装目录发现，可用 `--codex` 显式指定。复核以 `-a never`、只读沙箱运行，CLI 自行读原有登录配置（MGSecrets）。

## 意见复核和完成门槛

Gemini 输出只是候选。复核逐条标记保留、仅留底稿、不成立或待核，并可补查新问题；每项保留/删除都有原件定位和理由。仅留底稿引用项目 Profile 抑制规则。机械门禁核验文件归属、页/格边界、输入版本哈希、全部候选处置、全部原件物理页、对象×必查项覆盖、金额状态、核查表意见ID及最终PDF哈希。它核验记录完整性；事实和图面内容仍由模型回源判断，不保证完全消除误读或漏判。

候选删空后只有完整复核、无未核项、金额已确认才允许写“无”。金额待核、看不清或口径争议保持未完成；大额争议/红线分歧的调整不能自动采用。确定的土地单价/密度调整仅写数值型审核输入，保护送审原值和公式。房屋/坟墓的金额调整暂需另行核定。

最终成果先留在底稿候选目录；`stage2` 零 ERROR、所有待核收件项关闭、Office 公式缓存齐备、无公式错误、全部实际打印页通过且哈希一致后才复制到新成果目录。`--recalc none` 只适合离线预制，不能发布终稿。程序返回 0 且状态 `completed` 才表示本流程完成；`prepared` 只是预制，退出 3 是待核，退出 2 是错误。

所有 Office 自动化只操作 `office_export.private_instance()` 证明归属的私有进程：归属只能由应用自身的 `Hwnd`（Word 系经文档窗口）经 `GetWindowThreadProcessId` 反证，绝不靠「新增了一个同名进程」推断。Word/WPS Writer 没有 `Application.Hwnd` 时，**先**看是否已有文档窗口（`Windows.Count > 0` 取 `Windows(1).Hwnd`，否则看 `Documents.Count`/`ActiveWindow.Hwnd`）并立即查 PID；该 PID 属于启动前就存在的进程时，不调用 `Documents.Add()` 直接判归属失败。`Windows`/`Documents` 集合存在却读不到 `Count`（含 `Count` getter 抛出的 `AttributeError`；只有静态确实未定义 `Count` 的纯测试替身才视为 0）、`Windows.Count > 0` 或 `Documents.Count > 0` 却取不到有效 Hwnd，同样直接抛 `OfficeOwnershipError`，绝不吞错后继续开哨兵文档。确无现成窗口才开临时哨兵文档，并在 `Close(False)` **之前**读取其窗口 PID——文档关闭后句柄不再解析到进程；读完 `Hwnd` 立即丢弃本地 `window` 引用，`finally` 再统一清空 `window`/`reference`/`document`/`application`（`application` 的 `Documents` 集合可能仍持有未关闭哨兵，必须在抛错前断开）。`DispatchEx` 返回对象后的任何归属探测异常（含哨兵文档关闭失败）都释放引用、绝不调用 `Quit()`，并统一包装为 `OfficeOwnershipError`；已证明归属时 `Close(False)` 失败只把错误格式化成纯字符串再 `raise OfficeOwnershipError(...) from None`，不带原异常链/回溯（其帧的 `self` 会持有哨兵文档），确保文档对象可被回收。归属探测前的 `_enum_processes()` 也单独保护：**任何**异常（含 `ImportError`）都转 `OfficeOwnershipError`，pywin32 是否安装只由验收入口的 `com_environment()` 判定，`DispatchEx` 根本未调用时绝不会被当成「本机缺 Office」跳过。`Visible`/`DisplayAlerts` 只在归属确认后设置，`Quit()` 只对确认过的实例调用。真实 Office 验收入口只把 `DispatchEx` 本身抛出的四种“本机没有该应用”HRESULT 当跳过，`OfficeOwnershipError`（即使其 `__cause__` 是 `CO_E_SERVER_EXEC_FAILURE`）和其它异常一律失败。

## 断点与已有结果

```powershell
# 只先完成预制和上传附件准备
python tools/audit_automation.py --source "原件" --work "底稿" --out "成果" --reference "依据" --prepare-only

# 使用同一批次、依据、配置与目录续跑
python tools/audit_automation.py --source "原件" --work "底稿" --out "成果" --reference "依据" --resume
```

每一步保存状态和文件哈希。恢复时跳过已完成步骤；原件、政策、配置或工具版本改变须另开底稿与成果目录；人工改动或删除的成果不恢复、不覆盖。活进程持有操作系统锁，不按固定时长抢占。

Gemini 最终请求已发出时按原 URL/元数据续取，不重新上传；仅收件组的断点保持待核，不能冒充审核结果。可用 `--gemini-result` 导入已有符合契约的候选 JSON、`--review-result` 导入已回源复核 JSON、`--print-result` 导入当前实际打印页检查 JSON。导入仍核版本、定位和完整覆盖，不接受普通自由文本或旧PDF版本。契约在 `tools/audit_review.py`，每次 Codex 调用也保存 `schema.json`。导入只用于未完成步骤，不把历史稿认领成自动稿。

## 验证

```powershell
$env:LAND_AUDIT_TEST_DIR = "本次scratch会话目录"
python -m unittest discover -s tools/tests -p test_audit_automation.py -v
python -m pytest -q tools/tests -m fast          # 决策快测，目标 8 秒内
python -m pytest -q tools/tests                  # 全量回归，须 0 failed
```

合成测试调用真实制表、意见渲染、符合性表、阶段二质检及发布保护，只替换浏览器/模型和 Office 导出适配器。PDF 直通用例覆盖限额内零试写零光栅、恰好 90,000,000 字节边界、超限回退分卷、缓存命中与缓存损坏重建。测试不上传业务资料，不构成人工审核或真实浏览器/Office验收。
