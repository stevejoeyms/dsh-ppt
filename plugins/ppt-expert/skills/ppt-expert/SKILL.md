---
name: ppt-expert
description: >-
  Presentation Expert workflow on DSH: distills company PPTX templates, enforces
  5-layer consulting/explanatory standards, multi-client themes, single-gate
  Storyline confirmation, serial SVG->PPTX compilation via PPT Master,
  pre/post QA gates, and targeted review patching.
---

# DSH Presentation Expert (`ppt-expert`)

你正在执行企业级原生可编辑 PPT 生成与返工流程。**所有确定性门禁均由 `ppt_expert_exec` 强制执行，严禁绕过。**

## 核心工作流（5 步闭环）
1. **输入与定型**：确认任务场景（`decision` / `analysis` / `proposal` / `explanatory`）、消费模式（`consulting-async` 默认 / `keynote-oral` / `explanatory`）、模板别名（先调 `ppt_expert_exec list-assets` 获取，关注 `brand_compliance` 的 `color_status` 与 `logo_policy`，禁止猜测或自绘禁止的客户 Logo）及客户色系（`corp-navy` / `tech-slate` / `emerald-brief`）。调用 `init-run`（参数：`--workspace <dir> --run-id <id> --template <alias> --theme <theme> --preset <preset>`）冻结 `design_contract.json`。
2. **Storyline + 单页表达简报（唯一人工确认门）**：通过 `get-asset --path presets/storyline_blueprints.md` 与 `get-asset --path presets/slide_patterns.yaml` 读取 16 个核心 Patterns 与 14 种定量图表路由，规划全篇逻辑主线、`out_of_scope`（非空数组）与逐页单页表达简报 `slides: [{slide_id, seq, title, pattern_id, core_message, audience_move, relationships, composition, visual_carrier, out_of_scope}]`（定量数据页须补齐 `evidence_refs: [{fact_id, source_ref, period, unit, value}]` 与 `data_class`；`P04_option_matrix` 或含 `native_tables` 的页面须明确 `row_axis`、`column_axis`、`claim_served`、`row_granularity`），调 `save-plan`（`--workspace <dir> --run-id <id> --plan <json_or_path>`）落盘后请用户做「纯标题通读压测」确认；用户确认后调用 `confirm-plan`。
3. **串行生产与单页落盘（白底细线 + 原生载体优先）**：先调 `get-slide-brief --workspace <dir> --run-id <id> --slide-id <id>` 读取单页表达简报；通过 `get-asset` 只读参考 `third_party/ppt-master/skills/ppt-master/{references,templates/styles,templates/charts,templates/tables}/`（如 `executor-chart.md`、`executor-table.md`）与 `templates/<alias>/anchors/`，严禁复制示例正文/数字或退化为 6 区卡片网格（遵循 `mbb-consulting`/`swiss-minimal` 白底细线、留白对齐与原生载体规范）；按需调用 `recall-viz` 召回/校验图表与表格参考、`preset-shape` 生成标准 DrawingML 矢量预设、`sync-icons` 同步项目图标、`measure-text` 测量/换行校准文本边界，生成规范 SVG 后逐页调用 `compile-slide --workspace <dir> --run-id <id> --slide-id <id> --svg <svg_path> [--spec <json_or_path>]`。
4. **双阶段 QA 门禁、强制视觉渲染与隔离对抗盲审**：依次调用 `qa-lint --stage pre` → `build-pptx` → `qa-gate` → `render-preview --workspace <dir> --run-id <id> --required --contact-sheet` 生成逐页 PNG 证据与分页 Contact Sheet（无渲染器时 Fail-Closed）；读取 `get-asset --path presets/blind_review.md` 与 `presets/review_rules.yaml`，使用隔离上下文按 `G1..G6` 与 5 遍快扫逐页审阅 PNG（禁止以 `contact-sheet.png` 替代 `G1..G3` 或 `resolved` 单页证据）并调用 `save-review-report --strict` 落盘 `review_report.json`（含 `is_isolated`、`export_sha256`、`render_sha256`、`fatal_gates`、`five_passes` 与 `accept/reject/needs_user` 采纳表；宿主不支持隔离时如实标 `is_isolated: false`）。
5. **Finding 绑定定向返工、栈顶回滚与只读交付闸口（上限 `min(L1, profile)` 轮，最多 2 轮）**：
   - **局部返工**：仅将 `review_report.json` 中 `decision == "accept"` 且非 `deck_wide` 的 Finding（单轮软缺陷 `<= 2`）送入 `apply-review-patch --finding-ids <ids> --base-export-sha256 <sha>`（`svg_patch` 传 `[{"slide_id","svg_path"}]`；外部回传 `.pptx` 先调 `unpack-roundtrip` 再传 `--mode roundtrip_patch` 与 `[{"slide_number","svg_path"}]`；用户点名页可加 `--origin user_requested`），未点名页 SHA-256 与 roundtrip passthrough 锁定不动；若需调整核心结论、`deck_wide` 问题或页序，回退第 2 步重走 `save-plan → confirm-plan`。
   - **栈顶回滚**：若返工退化，调用 `rollback-review-patch --workspace <dir> --run-id <id> [--patch-id <top>]` 前滚新 revision 恢复快照并重跑 QA（不递减 `rework_round`）。
   - **交付闸口**：每次返工重建后须重新 `render-preview --required --contact-sheet` 与 `save-review-report --strict`，最终调用只读 `delivery-gate --workspace <dir> --run-id <id>` 核验 `delivery_decision == "PASS"`（`evidence_milestone == "DELIVERABLE"`）方可交付。
