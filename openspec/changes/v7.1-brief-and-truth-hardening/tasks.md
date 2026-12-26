# Tasks

> 影响类别：`semantic-truth` / `template-distillation` / `offline-packaging` / `dsh-plugin`
> 左移对抗与边界测试矩阵：`AC-63..AC-70`（已按 Neon H + Kimi 3.1 Pro H 架构方案固化，含正例、最易误放行反例与零副作用断言）。

## Wave 1 — 阶段 A：v7.0.x P0/P1 止血修复（AC-63..AC-67）
- [x] **T1** 新增 `ppt_expert_engine/semantic_bindings.py`：实现绑定可见文本边界/双语否定守卫/空文本拦截/混合字段安全排序，以及 Plan（听众字段白名单）+ SVG + PPTX 统一禁语裁决引擎；接入 `facts.py`、`workflow.py`、`qa_lint.py`、`recheck.py`（AC-63, AC-64）。
- [x] **T2** 修复 `qa_lint.py` 版式完整性（过滤 `<defs>`/`master`/`layout`/全画布背景 `<rect>`，支持 `<line y1/y2>` 与 `<path>` 结论线）及 `recheck.py` 空/单区间 `max()` 保护（AC-65）。
- [x] **T3** 修复蒸馏链路：`distill_catalog.py` 确定性唯一 `expression_id` + `verify_coverage` 强校验；`distill_tracks.py` 按 `slide_part` 查 ZIP part 与 `ppt/charts/*.xml` 检测 3D 图表；`distill_preview.py` (`evaluate_m1_gate`)、`distill_index.py` (`preflight_source`) 与 `distill_geometry.py` (`case-deck --v6` 建议命令) 对齐（AC-66）。
- [x] **T4** 修复 COM 隔离与离线闭环：`runtime_paths.py` 统一 `find_soffice`/`find_pdftoppm`；`render_preview.py` + `delivery.py` 隔离实验 COM 后端并加固 PID 清理与临时目录回收；`preflight.py` 复用 `runtime_paths`；`cli.py` `preflight` 失败退出码 1；`plugins/ppt-expert/runtime.js` 自动挂载 `.deps`；`scripts/use_offline.ps1` 移除全局 `PYTHONPATH` 并重建 `use_ppt_expert.cmd`；`scripts/run_gate.py` 补齐 `locale/*.json` 审计（AC-67）。

## Wave 2 — 阶段 B：通用 Deck Brief + 全篇上下文 MVP（AC-68..AC-70）
- [x] **T5** 新增 `ppt_expert_engine/brief.py` 并集成至 `facts.py` & `cli.py`：通用 `fact_base.json.brief` 校验/归一化（含 `extensions`/`glossary_packs`/`get_brief_schema_descriptor()`，取消语气样本 ≥3 强制）、`entity.aliases/relations`、`timing.system_ref`、`alignment.alignment_id/origin`、`no_external_facts: true` 不豁免 Brief；兼容哈希；生成 `fact_base_alignment_card.md` + `confirm-fact-base` 卡片零漂移与 `--expected-sha256` 校验；CLI `init-run` 默认 `--brief-gate required` (`run_schema="7.1"`)（AC-68）。
- [x] **T6** 升级 `workflow.py` & `qa_lint.py` 语义化 Plan：支持 `brief_ref`、`storyline_arc[]`、`arc_id`/`story_role`/`fact_refs[]`/`claim_refs[]`/`required_bindings[]`；`save-plan`/`confirm-plan` 前置校验 `UNKNOWN_SEMANTIC_REF` / `BRIEF_REF_MISMATCH` / `REQUIRED_CLAIM_UNCOVERED`；`qa-lint --stage pre` 校验 `REQUIRED_BINDING_MISSING`（AC-69）。
- [x] **T7** 新增 `ppt_expert_engine/deck_context.py` 并集成至 `workflow.py` / `compiler.py` / `qa_lint.py` / `patcher.py`：`get-slide-brief` 返回分层带预算 `deck_context`（P0 永不截断）+ `binding_hints` + `context_sha256`；`compile-slide`/`patcher` 写 `meta.json` 血缘摘要；`build-pptx`/`qa-gate` 检出 `STALE_SLIDE_CONTEXT` 阻断（AC-70）。
- [x] **T8** 同步三端 `SKILL.md`（Draft-First + 1–3 题追问 + 一页纸业务对齐卡 + 删除 ≥3 语气样本硬要求），编写完整 `tests/test_v71_brief_and_hardening.py` 覆盖 AC-63..AC-70，更新 `scripts/run_gate.py` 场景映射至 AC-70。

## 封板验证与归档
- [x] **T9** Helium 执行定向测试与快门验证（Stage 1：pytest 86/86 + unittest 96/96 + node 12/12 + openspec 6/6）。
- [x] **T10** Neon H 独立只读盲审（1+1 收敛：Round 1 发现 3 P1 + 4 P2 全部修复；Round 2 锁靶复审 LGTM）。
- [x] **T11** Helium 执行全量封板 Gate（Stage 2：6/6 PASS、AC-01..AC-70 70/70 PASS）、重建含 locale 修复的离线交付包并跑 `archive_check.py`（`ok: true`）+ `openspec validate --all --strict`。
