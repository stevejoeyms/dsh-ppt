# Proposal

> 威胁模型：T1 单人本机受信任环境。可观测结果：v7.0.x 全部 P0/P1 漏洞（绑定可见文本绕过、禁语仅拦 Plan、蒸馏 ID 碰撞、隐藏页/3D 图表探测错位、版式规则背景遮蔽、COM 实验后端误放行、离线启动器假绿与全局 PYTHONPATH 污染）被确定性闭环；通用领域无关 Deck Brief + 一页纸业务对齐卡 + 逐页分层 `deck_context` + `STALE_SLIDE_CONTEXT` 过时页阻断全面落地。Out of Scope 见文末。

## Why

1. **v7.0.x 线上与评审暴露的 P0/P1 隐患**：`qa_lint.py` 双向子串匹配会放行 `10%`→`110%` 与否定句、空元素可跳过绑定；`never[]` 禁语仅拦 Plan 不拦 SVG/PPTX；版式完整性未排除全画布背景 `<rect>` 且 `<line>` 缺 `y1/y2` 解析；蒸馏同版异文拆簇导致 `expression_id` 碰撞、隐藏页导致形状探测错位、3D 图表未查 `ppt/charts/*.xml`；COM 实验后端可进入 `auto` 交付且 PID 差集存在误杀风险；离线启动器 `preflight` 漏读环境变量且失败退出码为 0 导致假绿，还污染用户全局 `PYTHONPATH`。
2. **前置 Brief 与全篇上下文缺口**：v7 仅在 `SKILL.md` 用文字要求「七必问/四表」，缺少结构化通用 Brief 契约与人类可读对齐卡，导致用户无法在规划前核对「核心主张、受众与决策目标、概念边界、范围与禁语」；且 `get-slide-brief` 未注入全篇上下文，长会话压缩后模型易偏离主线；修改口径后旧 SVG 无语义血缘摘要，可能被重用进新交付。

## What Changes

### 阶段 A：v7.0.x P0/P1 止血修复
- **统一语义绑定与全链路禁语引擎**（新增 `semantic_bindings.py`）：修复可见文本数值边界与中英双语否定窗口守卫、封堵空元素绕过、修复混合有/无字段绑定排序 `TypeError`；禁语 `never[]`（含 Brief 全局禁语）统一裁决并覆盖 Plan（仅面向听众文案白名单）+ SVG 可见文本 + PPTX（含 `recheck-deck`）。
- **版式完整性与 `recheck` 健壮性**：`qa_lint.py` 过滤 `<defs>`/`master`/`layout` 及全画布背景 `<rect>`，支持 `<line y1/y2>` 与 `<path>` 结论线；`recheck.py` 防护空/单区间 `max()` 异常。
- **蒸馏链路修复**：`distill_catalog.py` 保证同版异文拆簇生成确定性唯一 `expression_id` 并在 `verify_coverage` 强校验；`distill_tracks.py` 优先按 `slide_part` 查 ZIP part 并追踪 `_rels` 下的 `ppt/charts/*.xml` 检测 3D 图表；`evaluate_m1_gate`、`preflight_source` 与 `case-deck` 建议命令对齐。
- **COM 实验后端隔离**：`auto` 跳过实验后端，显式 COM 强制 `delivery_eligible=False` 且 `delivery-gate` 拒绝；PID 快照失败禁止清理 `POWERPNT`，仅清理可靠归属实例并回收临时 profile 目录。
- **离线免安装闭环**：`runtime_paths.py` 统一渲染器发现；`cli.py` 对 `preflight` 失败返回退出码 1；`runtime.js` 自动挂载包内 `.deps`；`use_offline.ps1` 停止写用户级 `PYTHONPATH`；`run_gate.py` 离线包审计纳入 `locale/*.json`。

### 阶段 B：通用 Deck Brief + 全篇上下文 MVP
- **通用 Brief 契约（新增 `brief.py`，并入 `fact_base.json.brief`）**：完全领域无关，覆盖 `deck_purpose`、`language`、`core_thesis`、`audience`（含 `decision_needed`）、`scope`（`in_scope`/`out_of_scope`/`success_criteria`）、`tone`（取消 ≥3 条样本强制，默认走 preset）、`required_claims[]`、`constraints.banned_phrases[]`，并预留 `glossary_packs[]`、`extensions{}` 与 `get_brief_schema_descriptor()` 拓展点；`entity` 支持 `aliases[]`/`relations[]`，`timing` 支持 `system_ref`，`alignment[]` 支持 `alignment_id`/`origin`；`no_external_facts: true` 仅免除外部统计表，不豁免 Brief 对齐。
- **一页纸业务对齐卡与防篡改确认**：保持两道人工确认门（`confirm-fact-base` + `confirm-plan`）；`save-fact-base` 生成 `fact_base_alignment_card.md` 与 `alignment_card_sha256`；`confirm-fact-base` 核验卡片零漂移并支持 `--expected-sha256`。
- **语义化 Storyline Plan**：`storyline_plan.json` 增量支持 `brief_ref`、`storyline_arc[]`、每页 `arc_id`/`story_role`/`fact_refs[]`/`claim_refs[]`/`required_bindings[]`；`save-plan`/`confirm-plan` 前置拦截 `UNKNOWN_SEMANTIC_REF` 与 `REQUIRED_CLAIM_UNCOVERED`；`qa-lint` 校验 `REQUIRED_BINDING_MISSING`。
- **分层 `deck_context` 与页面语义血缘（新增 `deck_context.py`）**：`get-slide-brief` 返回带 token 预算的 `deck_context`（P0 核心论点/全量禁语/本页事实/必绑提示永不截断；P1 论证链与邻页；P2 参考按预算裁减并记录 `truncated_sections`）与 `context_sha256`；`compile-slide` 将语义摘要写入 `pages/<id>/meta.json`；`build-pptx`/`qa-gate` 对过时页报 `STALE_SLIDE_CONTEXT`。
- **SKILL.md 同步**：更新步骤 2 为「Draft-First 起草 → 1–3 题高杠杆追问 → 一页纸业务对齐卡确认 → 大纲压测」，删除“≥3 语气样本”硬要求，三端副本字节一致。

## Capabilities

### Modified Capabilities
- `qa-and-patch-engine`：统一绑定与全链路禁语引擎、版式/recheck 修复、通用 Deck Brief 与对齐卡防篡改、语义化 Plan 前置校验、分层 `deck_context` 与 `STALE_SLIDE_CONTEXT`。
- `template-distillation`：`expression_id` 确定性唯一与覆盖校验、`slide_part` 与图表 XML 3D 探测、`evaluate_m1_gate`/`preflight_source` 与 `case-deck` 建议命令对齐。
- `dsh-plugin-and-packaging`：COM 实验后端隔离、统一渲染器发现与 `preflight` 非零退出码、`runtime.js` `.deps` 自动挂载、`use_offline.ps1` 零污染、离线包 `locale/*.json` 审计、`SKILL.md` 同步。

## Out of Scope（v8 延后）
- 跨页自然语言逻辑矛盾 LLM 审查
- 跨项目企业术语库真实加载与管理界面（本期仅预留 `glossary_packs[]` 槽位）
- 精确依赖图自动局部重生成（本期保守按 `STALE_SLIDE_CONTEXT` 提示需重编译的页）
- PPTX 编译后语义绑定属性读回（vendor 边界不变）
- Windows PowerPoint COM 真机 E2E 与正式交付支持
