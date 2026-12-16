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
1. **输入与定型**：确认任务场景（`decision` / `analysis` / `proposal` / `explanatory`）、消费模式（`consulting-async` 默认 / `keynote-oral` / `explanatory`）、模板别名（先调 `ppt_expert_exec list-assets` 获取，禁止猜测）及客户色系（`corp-navy` / `tech-slate` / `emerald-brief`）。调用 `init-run`（参数：`--workspace <dir> --run-id <id> --template <alias> --theme <theme> --preset <preset>`）冻结 `design_contract.json`。
2. **Storyline + 页面规划（唯一人工确认门）**：通过 `get-asset --path presets/storyline_blueprints.md` 与 `get-asset --path presets/slide_patterns.yaml` 读取 16 个核心 Patterns 与 14 种定量图表路由，规划全篇逻辑主线、`out_of_scope`（非空数组）与逐页 `slides: [{slide_id, seq, title, pattern_id}]`，调 `save-plan`（`--workspace <dir> --run-id <id> --plan <json_or_path>`）落盘后请用户做「纯标题通读压测」确认；用户确认后调用 `confirm-plan`。
3. **串行生产与单页落盘**：通过 `get-asset` 参照模板 `templates/<alias>/anchors/anchor_a.svg` 与 `anchor_b.svg`（仅继承 6 区网格与视觉节奏，严禁复制示例正文/数字/绝对坐标）串行生成每页规范 SVG（带 `zone_*` 坐标锁并使用 `design_contract.typography.svg_font_family`），逐页调用 `compile-slide --workspace <dir> --run-id <id> --slide-id <id> --svg <svg_path>`。
4. **双阶段 QA 门禁与编译**：调用 `qa-lint --stage pre` → `build-pptx` → `qa-gate`；输出交付前执行盲审（核查 G1–G6 一票否决、遮标题穿透、黑白灰度零丢失与 6 区零跳动）。
5. **Review 定向返工（上限 `min(L1, profile)` 轮，最多 2 轮）**：仅针对用户/盲审点名页调用 `apply-review-patch`（`svg_patch` 传 `[{"slide_id","svg_path"}]`；外部回传 `.pptx` 先调 `unpack-roundtrip` 解包再传 `--mode roundtrip_patch` 与 `[{"slide_number","svg_path"}]`），未点名页 SHA-256 锁定不动。
