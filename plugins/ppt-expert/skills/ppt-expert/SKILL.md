---
name: ppt-expert
description: >-
  Presentation Expert workflow on DSH: preflight environment checks, 0-token
  template distillation & confirmation, fact-base gating, 5-layer consulting
  standards, single-gate Storyline confirmation, serial SVG->PPTX compilation
  via PPT Master, pre/post QA gates, and evidence-backed review patching.
---

# DSH Presentation Expert (`ppt-expert`)

你正在执行企业级原生可编辑 PPT 生成与返工流程。**所有确定性门禁均由 `ppt_expert_exec` 强制执行，严禁绕过。** 视觉规范唯一真源为 `design_contract.json`（禁止额外派生样式契约）。

## 核心工作流（5 步闭环）
1. **预检、模板确认与输入定型**：
   - 运行 `preflight`（`--workspace <dir> [--mode <mode>] [--source-pptx <path>] [--data-root <dir>]`）一次性核验 Python 环境、依赖、LibreOffice/`pdftoppm`、CJK 字体与短路径写探针。
   - 若使用新企业 `.pptx` 模板，先执行 `distill <source_pptx> --alias <alias>` 生成 `distill_report.json` 与 `template_health.png`（`review_pending` 状态；工具返回不回传 `review_token`，须由人工查看 `template_health.png` 页眉获取 token），审阅后调用 `confirm-template --alias <alias> --review-token <token> [--ack-codes ...]` 晋升为 `production_ready`（或 `reject-template` 置为 `rejected`；未确认的新模板无法用于 `freeze-contract` / `init-run`）。若触发 `SOURCE_BUDGET_EXCEEDED`（超过 128 MiB / 20 页 / 4 master / 64 layout），先将源 PPTX 裁剪至 `<= 20` 页与 1 个 master 后再重新 `distill`。
   - 确认任务场景（`decision` / `analysis` / `proposal` / `explanatory`）、消费模式（`consulting-async` 默认 / `keynote-oral` / `explanatory`）、模板别名（调 `ppt_expert_exec list-assets` 获取，关注 `brand_compliance` 的 `color_status` 与 `logo_policy`，禁止猜测或自绘禁止的客户 Logo）及客户色系（`corp-navy` / `tech-slate` / `emerald-brief`；若企业模板存在低对比度问题，必须通过显式 `--theme <theme>` 覆写修复）。调用 `init-run`（参数：`--workspace <dir> --run-id <id> --template <alias> --theme <theme> --preset <preset>`）冻结 `design_contract.json`。
2. **事实基座与 Storyline + 单页表达简报（唯一人工确认门）**：
   - 先调用 `save-fact-base --workspace <dir> --run-id <id> --fact-base <json_or_path>` 落盘权威 `fact_base.json`（支持 `quantitative`/`qualitative`/`threshold` 含 `comparator` 与 `allowed_wording`，或显式 `no_external_facts: true`；工具返回不回传 `review_token`，由人工读取 `fact_base_review_prompt.txt` 获取），确认无误后调用 `confirm-fact-base --workspace <dir> --run-id <id> --review-token <token>` 冻结 `confirmed_fact_base_sha256`（修改 `fact_base` 会自动作废旧确认与计划确认；v5 run 缺失或删除 `fact_base.json` 仍阻断）。
   - 通过 `get-asset --path presets/storyline_blueprints.md` 与 `get-asset --path presets/slide_patterns.yaml` 读取 16 个核心 Patterns 与 14 种定量图表路由，规划全篇逻辑主线、`out_of_scope`（非空数组）与逐页单页表达简报 `slides: [{slide_id, seq, title, pattern_id, core_message, audience_move, relationships, composition, visual_carrier, out_of_scope}]`（定量数据页须补齐 `evidence_refs: [{fact_id, source_ref, period, unit, value}]` 与 `data_class` 且与 `fact_base.json` 严格一致；`P04_option_matrix` 或含 `native_tables` 的页面须明确 `row_axis`、`column_axis`、`claim_served`、`row_granularity`），调 `save-plan`（`--workspace <dir> --run-id <id> --plan <json_or_path>`）落盘后请用户做「纯标题通读压测」确认；用户确认后调用 `confirm-plan`。
3. **串行生产与单页落盘（白底细线 + 原生载体优先）**：先调 `get-slide-brief --workspace <dir> --run-id <id> --slide-id <id>` 读取单页表达简报；通过 `get-asset` 只读参考 `third_party/ppt-master/skills/ppt-master/{references,templates/styles,templates/charts,templates/tables}/`（如 `executor-chart.md`、`executor-table.md`）与 `templates/<alias>/anchors/`，严禁复制示例正文/数字或退化为 6 区卡片网格（遵循 `mbb-consulting`/`swiss-minimal` 白底细线、留白对齐与原生载体规范）；按需调用 `recall-viz` 召回/校验图表与表格参考、`preset-shape` 生成标准 DrawingML 矢量预设、`sync-icons` 同步项目图标、`measure-text` 测量/换行校准文本边界，生成规范 SVG 后逐页调用 `compile-slide --workspace <dir> --run-id <id> --slide-id <id> --svg <svg_path> [--spec <json_or_path>]`。
4. **双阶段 QA 门禁、强制视觉渲染与隔离对抗盲审**：依次调用 `qa-lint --stage pre` → `build-pptx` → `qa-gate` → `render-preview --workspace <dir> --run-id <id> --required --contact-sheet` 生成逐页 PNG 证据与分页 Contact Sheet（无渲染器时 Fail-Closed）；读取 `get-asset --path presets/blind_review.md` 与 `presets/review_rules.yaml`，使用隔离上下文按 `G1..G6` 与 5 遍快扫逐页审阅 PNG（禁止以 `contact-sheet.png` 替代 `G1..G3` 或 `resolved` 单页证据）并调用 `save-review-report --strict` 落盘 `review_report.json`（含 `is_isolated`、`export_sha256`、`render_sha256`、`fatal_gates`、`five_passes` 与 `accept/reject/needs_user` 采纳表；宿主不支持隔离时如实标 `is_isolated: false`）。
5. **Finding 绑定定向返工、渲染 Diff 证据、栈顶回滚与只读交付闸口（上限 `min(L1, profile)` 轮，最多 2 轮）**：
   - **局部返工**：仅将 `review_report.json` 中 `decision == "accept"` 且非 `deck_wide` 的 Finding（单轮软缺陷 `<= 2`）送入 `apply-review-patch --finding-ids <ids> --base-export-sha256 <sha>`（`svg_patch` 传 `[{"slide_id","svg_path"}]`；外部回传 `.pptx` 先调 `unpack-roundtrip` 再传 `--mode roundtrip_patch` 与 `[{"slide_number","svg_path"}]`；用户点名页可加 `--origin user_requested`）。禁止提交字节未变的空改补丁（`NO_OP_PATCH`）或重复页，未点名页 SHA-256 与 roundtrip passthrough 锁定不动；若需调整核心结论、`deck_wide` 问题或页序，回退第 2 步重走 `save-plan → confirm-plan`。
   - **栈顶回滚**：若返工退化，调用 `rollback-review-patch --workspace <dir> --run-id <id> [--patch-id <top>]` 前滚新 revision 恢复快照并重跑 QA（不递减 `rework_round`）。
   - **交付闸口**：每次返工重建后须重新 `render-preview --required --contact-sheet`（自动产出 `rework_receipt.json` 记录 `changed_pages` 与 `unexpected_non_target_changes`）与 `save-review-report --strict`（仅当目标页像素真实变化且无非目标页意外变化时允许标 `resolved`），最终调用只读 `delivery-gate --workspace <dir> --run-id <id>` 核验 `delivery_decision == "PASS"`（`evidence_milestone == "DELIVERABLE"`）方可交付。
