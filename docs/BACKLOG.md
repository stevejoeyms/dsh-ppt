# Backlog — 后续优化候选（未纳入当前封板版本）

> 当前封板版本：v7-semantic-truth-mvp（提交以 `git log` 为准）。以下条目按主题归档，后续统一排期优化，不改变已封板行为。

## A. 语义理解与整篇表达（v7.1 候选）

背景：v7 已把「单页表达简报 + 声明式事实绑定 + 跨页一致性」做成硬约束，但“模型是否理解整篇要表达的内容”仍主要依赖模型在出计划时的自发推理与人工确认门；系统没有把整篇主旨/论证链固化成对象，也没有把整篇上下文回喂给逐页生成。

1. **计划顶层显式主旨与论证链**
   - 新增顶层必填 `deck_thesis`（全册一句话主张）与 `storyline_arc`（章节/角色链，如 现状→冲突→方案→行动），纳入计划哈希与 `confirm-plan` 确认链。
   - 允许每页声明其在论证链中的角色（论点/证据/对比/行动）。
2. **逐页生成前回喂整篇上下文（`deck_context`）**
   - `get-slide-brief` 增加只读派生字段 `deck_context`：全册标题链、各页 `core_message`、本页论证链角色、已确认四表摘要（entity / timing / alignment / never[]）、本页涉及的事实。
   - 目的：长会话上下文压缩后，生成第 N 页仍与全篇主线一致。
3. **软背景显式字段**
   - `theme_sentence`（主题句）、`audience`（听众与决策场景）、`decision_scenario`、`tone_samples[]`（语气样本）、`success_criteria[]`（成功标准）进入 `fact_base.json` 或计划并纳入确认哈希（当前仅存在于对话与 `alignment[]` 自由文本）。
4. **意图对齐黄灯检查（`qa-lint --stage pre`）**
   - 每页 `core_message` 无任何 `fact_refs` / `alignment` 支撑 → 黄灯提示；
   - 标题与 `core_message` 弱相关 → 黄灯提示（可 ack）。
5. **跨页论证一致性检查**
   - 不同页论点互相矛盾、重复结论、claim 无证据支撑等（超越“同一 fact_id 值一致”的检查）。

## B. 平台与集成

6. **Windows PowerPoint COM 后端真机 E2E**：当前为实验能力（禁宏/隔离 profile/PID 登记清理/逐页 `checks[]` 已实现），无真实 Windows E2E 前不得作为交付依赖。
7. **`confirm-template` 机器侧消费 `mode_review_manifest.json`**：当前为 SKILL 流程侧要求，回执内嵌清单摘要/覆盖校验留后续。
8. **recheck 语义绑定读回增强**：vendor 编译不保留 `data-fact-*` 属性，当前如实 `NOT_VERIFIED`；若上游可保留属性或产出绑定附录，再补语义复检。
9. **compile 前置语义零副作用校验、compiler manifest 记录事实哈希/绑定规则版本**。
10. **Gate 多证据 ref 表**：`SCENARIO_EVIDENCE_MAP` 当前每 AC 一个代表用例，可扩展为 AC → [refs] 列表。

## C. 离线包免安装直用（✅ 已实现，v7 封板后补丁）

实现：`scripts/use_offline.ps1`（PowerShell 源）+ `scripts/build_use_cmd.py`（嵌入生成自包含 `scripts/use_ppt_expert.cmd`，并复制到 `dist/use_ppt_expert.cmd`）；引擎 `render_preview` 增加 `PPT_EXPERT_SOFFICE` / `PPT_EXPERT_PDFTOPPM` 覆盖变量以替代 PATH 查找；测试 `tests/test_v7_semantic_mvp.py::TestPortableLauncher`。以下为设计记录：

背景：`local-ppt-expert-win-offline-0.1.0.tgz`（约 493 MB）包含 LibreOffice MSI、Poppler ZIP、Windows wheels 与插件/引擎/SKILL；`scripts/install_win_offline.ps1` 需要管理员安装 MSI、写用户 PATH、用系统 Python 建 `.venv` 并复制 SKILL，在受限环境中无法执行。需求是：**解压后一条命令，让 DSH 直接使用这套程序，不安装、不改系统环境**。

现状可复用点：
- `plugins/ppt-expert/runtime.js`：`PPT_EXPERT_ENGINE_ROOT`、`PPT_EXPERT_PYTHON`、DSH 内置 Python、`PYTHONPATH`、embedded Python `._pth` 探测均已支持；
- Poppler/LibreOffice 均可按绝对路径使用（无需写入 PATH）；
- wheels 可用 `pip install --no-index --find-links wheels_win64 --target <dir>` 落入本地目录而非系统环境。

**交付形态（已确认）**：**命令脚本放在外部**（与两个包同级目录，不塞进包里）。外部 `.cmd`（如 `use_ppt_expert.cmd`）一条命令一次性完成：解压 + 后续全部动作（依赖/渲染器复用、会话级环境变量、插件接线、SKILL 就位、`preflight` 冒烟），全程不安装（不装 MSI、不改 PATH、不建全局 venv、不要求管理员）。最终交付物为**三个文件**：① **tar** = 纯插件包（嵌套少量小资源，约 50 MB 以内，对应 `dist/local-ppt-expert-full-0.1.0.tgz`）② **cmd** = 外部一条命令，**主要针对 500M 软件包**：一次性完成软件包解压 + 装配（依赖/渲染器复用、会话级环境变量、`preflight` 冒烟），不处理系统安装；③ **软件包** = 约 493 MB 离线软件包（对应 `dist/local-ppt-expert-win-offline-0.1.0.tgz`，含渲染器/wheels/离线依赖）；默认只影响当前会话/当前进程环境，持久化须显式 `--persist`。插件 tar 在 DSH 侧装配/导入。README 只需给出这一条命令。

候选方案：新增会话级免安装启动脚本（如 `scripts/use_offline.ps1`，由外部 `.cmd` 调用）：
1. 定位解压后的 package 根目录（`PackageRoot`）；
2. 依赖：复用 `PPT_EXPERT_PYTHON` / DSH 内置 Python / 系统 Python，缺失时 `--target` 本地 `.deps` 并注入 `PYTHONPATH`（不建全局 venv、不装系统包）；
3. 渲染器：优先复用环境已有 LibreOffice（`soffice.exe`）；Poppler 解到包内本地目录并仅进程级 PATH；不执行 MSI；
4. 会话级设置 `PPT_EXPERT_ENGINE_ROOT` / `PPT_EXPERT_PYTHON` / `PYTHONPATH`（不写用户环境变量）；
5. SKILL 写入 `~/.dsh/skills/ppt-expert` 或由 DSH 直接读包内路径；插件以 `link:` 方式装配；
6. 收尾跑 `preflight` 冒烟确认。

## D. 已归档/明确不做

- 标题五规则、版式完整性族、recheck-deck、COM 实验后端、page-label 掩码、预算双维度等均已在 v7 实现并测试，见 `openspec/changes/v7-semantic-truth-mvp/verification.md`。
