# AI 任务入口

> **核心主线（日常批次只跑这一条）**：
> 1. **加载本机硬红线与 Profile**：若本机存在 `.local/HARD_RULES.md`、`.local/project_profile.json`、`.local/tree_standards.json` 及定稿范本 `.docx`，开工先读它们，不要先翻 200KB 历史档案。
> 2. **一键流水线与零错交付门禁**：用 `tools/run_batch.py stage1` 一次出全**阶段一预制三件套**，用 `tools/fact_audit.py` + `tools/intake_preflight.py` 做确定性核查与看图，待定稿后用 `tools/run_batch.py stage2` 回填并过 **`tools/batch_lint.py` 0 ERROR**（退出码 0 才允许交付）。
> **严禁**复制旧交付批次后再手写一次性修补脚本。
>
> **审核与改库严格分离（只读用库）**：日常审核与用户纠错期把本库视为只读工具库，禁止修改库内代码、母版、规则或配置，也不要在审稿中跑测试。单批文笔、格式、表格纠错优先改本次底稿后用现有工具重出，或直接就地微调本次成果并复跑 `batch_lint.py`；确属库 bug 只在汇报末尾单列备忘，待维护者明确要求改库再另行处理。

## 1 默认两阶段主线（推荐）

| 阶段 | 命令与动作 | 输出产物 |
|---|---|---|
| **阶段一：预制停靠** | `python tools/run_batch.py stage1 --source <原件目录或zip> --out <成果目录> --work <工作底稿目录> [--profile ...] [--standards ...] [--recalc wps\|excel\|none]` | 补偿审核表、仅勾收件的 `征地拆迁资料符合性核查表（改）.xlsx`、`--blank-findings` 待补充意见 Word、确定性底稿 `fact_audit_report.md/.json`、可复用 `table_spec.json`/`opinion_spec.json`/`checklist_spec.json`；过 `batch_lint` 0 ERROR 后**立即停靠汇报** |
| **实审与核对** | 查看 `fact_audit_report.md`（算术、跨表勾稽、竹果木单价/上限、非农用地青苗、身份证/账号/电话校验与跨卷冲突）＋运行 `tools/intake_preflight.py` 并行看图（每轮 4–8 页）、逐页看协议/签章/开户证明/红线图 | 已回源确认的实质意见清单、`×` 联动条目及必要审核表调整 |
| **阶段二：定稿重算** | `python tools/run_batch.py stage2 --work <工作底稿目录> --out <成果目录> --findings <意见清单.md或.json> [--profile ...] [--rebuild-table --recalc wps] [--force]` | 正式审核意见 Word（参照用户最近一份定稿 `.docx` 文笔）、同步 `×` 核查表、终版审核表，经 `batch_lint.py` 清零 `ERROR` 后交付。三件套一律落在本次 `--out`；默认拒绝覆盖已有目标，`--force` 只放行本次登记且哈希未变的自动稿，人工改动与未登记文件须另存新目录；未给 `--findings` 时意见保持“待补充” |

## 2 核心工具与参考范围

阶段一汇报须列出 `checklist_receipts` 中待核的行号与载体。底稿 `checklist_spec.json` 的 `receipt_review` 列出候选文件。先看独立图片，再查协议合卷附件。定稿复核逐份登记土地协议签字页、乙方主体、签名或指模、乙方公章及对应意见条号；把同类已确认问题横查到本轮其他批次。仅录入用户提供的意见时，注明实际核过的范围。

- **日常主线只用这 7 个工具**：`tools/run_batch.py`、`tools/fact_audit.py`、`tools/intake_preflight.py`、`tools/build_audit_table.py`、`tools/fill_checklist.py`、`tools/render_opinion.py`、`tools/batch_lint.py`（底层辅助：`tools/land_summary.py`）。
- **两个按需调用的修复工具**：`tools/audit_ref_repair.py`（清除已整块删除板块的残留断引用，拒绝未知布局、仍存在的板块、板块内手打值，并保留仍读板块外金额的公式）、`tools/wps_recalc.py`（变更成果的 WPS 重算读回与逐表导 PDF；无公式的成果用 `--export-only` 只读导出，保证页图与交付字节对应）。两者只在确需处理这类残留或重算取证时调用，不进日常主线。
- **阶段一停靠的边界**：自动抽表目前只支持 `land`。`building`／`grave` 批次缺显式 `--table-spec` 时，`stage1` 会写出待核模板并返回 `pending_table_spec`（退出码 3），**三件套尚未生成，不得称为“阶段一完成”**；补齐 `rows` 后带 `--table-spec` 重跑。
- **历史多代理 / 台账 / 独立打印检查工具**（`workflow_state.py`、`ledger_check.py`、`check_outputs.py`、`print_layout.py`、`print_check.py`、`office_export.py`、`roles/*.md`、`contracts/land_audit.schema.json`）**已归档退居专项备选**，仅在用户明确要求多代理台账或特殊打印验收时才启用，日常不要引入。
- **按任务读最小规则**：实审方法与待核边界见 [审核方法](rules/audit.md) 与 [制表格式](rules/format.md)；母版索引见 [模板清单](templates/template_manifest.json)；工具参数见 [工具规程](docs/tools.md)；意见参照优先看用户最近一份同类定稿 `.docx`，[句式目录](catalog/opinions.md) 按需查用。
- **核心交付铁律**：待核不用 `0` 替代；不改送审原值；大额核减或红线/图件口径分歧先向用户确认再改表；历史成果复核保持原文件只读；无法访问其他文件时备查 [AI_README.md](AI_README.md)。
