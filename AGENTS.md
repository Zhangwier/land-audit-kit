# 项目入口

处理业务任务先读 AI_START.md，按任务类别与阶段读取其指向的规则。维护本库先读 README.md；审核方法、格式、句式 JSON 和检查目录各维护一处，生成文件由 tools/build_public.py 更新。

> **三条执行硬约束**：
> 1. **审核与改库严格分离（只读用库）**：日常审核与用户纠错期将本库视为只读工具库，禁止修改库内代码、母版、规则或配置，也不要在审稿中跑测试；单批文笔、格式、表格纠错优先改本次底稿用现有工具重出，或直接就地微调本次成果并复跑 `batch_lint.py`；确属库 bug 仅在汇报末尾单列备忘，待维护者明确要求改库再另行处理。
> 2. **先读项目 Profile、用确定性工具出稿**：使用本机配置 `.local/project_profile.json`（及 `.local/local_format.md`、`.local/local_policy_notes.md`）作为项目口径真源，出稿调用 `tools/render_opinion.py`、`tools/fill_checklist.py`、`tools/land_summary.py`，禁止复制旧交付件拼凑改稿。
> 3. **交付前跑 `batch_lint.py` 返回 0**：向用户展示或交付成果前，必须运行 `python tools/batch_lint.py <输出目录> [--profile ...]` 并确认 `errors=0`（退出码 0）。

使用者已有项目约定时按该约定执行。维护者本机的可选配置在 `.local/project_profile.json` 与 `.local/local_format.md`。

实际业务原件与人工稿保持原位置；候选成果另存，通过guard发布并确认磁盘读回。制表、重算与打印验收按docs/tools.md统一入口，版本2打印证据绑定当前成果和逐页图片。真实来源、原文对照、项目配置与验收底稿仅存.local/，凭据存用户secrets目录。公开前按public_manifest.json白名单打包并检查Office全包隐藏内容。
