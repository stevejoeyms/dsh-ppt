# Tasks: Review & Fidelity Hardening (`2026-12-16-ppt-expert-review-and-fidelity-v2`)

Impact Categories: `content-budget`, `recovery-concurrency`, `cross-repo`

## Adversarial & Boundary Test Matrix
1. **盲审采纳表负例与配额边界 (`AC-16`)**：缺失 `decision`、非法 `decision` 或 `is_isolated: "true"` 的 `review_report.json` 必须 `INVALID_REVIEW_REPORT` 零副作用；仅 1 条 `accept` 项允许通过（无“至少 3 缺陷”硬卡）。
2. **品牌合规哈希隔离与非法枚举拒绝 (`AC-17`)**：相同 `color_slots` 下改变 `brand_compliance` 必须改变 `effective_theme_hash` 而不改变模板几何 `tokens_hash`；`verified` 缺 `source_reference` 或非法 `color_status` 必须 `THEME_VALIDATION_FAILED`；缺省历史主题默认 `generic`。
3. **跨页 `fact_id` 冲突、非有限数值与表格缺轴拦截 (`AC-18`)**：定量页同 `fact_id` 跨页数值/单位打架、缺 `source_ref`/`period`/`unit`、`NaN` 数值，或 `P04_option_matrix` 缺 `row_axis`/`column_axis` 必须在 `save-plan`/`confirm-plan` 以 `INVALID_PLAN` 拒绝。
4. **Roundtrip 未点名页重建注入拦截与原子 QA 回滚 (`AC-19`)**：模拟上游四桶回执报告未点名页不在 passthrough、四桶之和不匹配或候选 QA 失败，必须回滚并保持活跃导出、`build_manifest.json`、`qa_report.json` 与 `run_state.json`（`rework_round`/`qa_passed`）不变。
5. **百页数值排序、幂等冲突、`qa_lint` 边界与 `render-preview` (`AC-19`)**：`slide_100` 排在 `slide_11` 后；`qa-lint --stage pre` 在 `pptx_roundtrip` 模式切换至活跃 roundtrip 目录；同 `caller_op_id` 换补丁内容返回 `IDEMPOTENCY_CONFLICT`（原内容重试仍幂等）；`NaN` bounds（显式 `INVALID_ZONE_BOUNDS`）、`18pt` `<tspan>` 溢出、与 `svg_authored` 缺 6 区被拦截（`pptx_roundtrip` 豁免 6 区）；`render-preview` 无 LibreOffice 返回 `SKIPPED_NO_RENDERER` 且拒绝越界/`.pptm`。
6. **`archive_check.py` 拒绝测试与 `test_06` 同步 (`AC-20`)**：更新 `test_06` 合成报告以匹配新必需步骤与 `HEAD` 契约；验证缺失必需步骤、`head != HEAD`、`SKILL.md` 不一致、自有载荷非 ASCII 路径被拒绝，用户中文工作区/输入 PPTX 正常放行，且 `compute_tree_digest()` 对 `templates/**` 与 `third_party/ppt-master/**` 变更敏感（忽略 `__pycache__`/`.pyc`）。

## Implementation Tasks
- [x] 1.1 创建 OpenSpec 变更四件套并完成左移规范审计（已按审计意见修正 `authoritative_mode`、幂等重试、`pptx_roundtrip` 6 区豁免与 `MODIFIED` delta）。
- [x] 2.1 新增 `presets/blind_review.md`，更新 `presets/storyline_blueprints.md`、`presets/constitution_and_qa.md` 与 `SKILL.md`（并同步到 `plugins/ppt-expert/skills/ppt-expert/SKILL.md` 与 `~/.dsh/skills/ppt-expert/SKILL.md`）。
- [x] 2.2 在 `theme_validator.py`、`contracts.py`、`cli.py (list-assets)` 落地 `brand_compliance` 校验、哈希隔离与披露。
- [x] 3.1 在 `workflow.py` 落地 `save_review_report()`、定量页证据链与跨页 `fact_id` 校验、表格轴契约与数值页号排序（`seq` 默认 `10**9`）。
- [x] 3.2 在 `compiler.py` 与 `patcher.py` 落地四桶回执解析校验（`source.authoring_roundtrip`）、`roundtrip_patch` 原子 `run_qa_gate()` 提交、补丁内容哈希幂等绑定（支持同轮次/已提交轮次重试）；修复 `cli.py qa-lint --stage pre` roundtrip 活跃源切换。
- [x] 3.3 在 `qa_lint.py` 补强 `NaN` bounds 拒绝（`INVALID_ZONE_BOUNDS`）、`pt->px` 换算、`<tspan>` 完整行宽与 `svg_authored` 6 区完备性；新增 `render_preview.py` 与 `cli.py render-preview`（支持 `SKIPPED_NO_RENDERER`）。
- [x] 3.4 更新 `plugins/ppt-expert/index.js` 白名单（`save-review-report`, `render-preview`，保持 `<= 250` LOC），并增强 `scripts/run_gate.py` 与 `scripts/archive_check.py`（树摘要、ASCII 载荷检查、Skill 一致性、必需步骤与 HEAD 校验、`AC-16..AC-20`）。
- [x] 4.1 更新 `test_06` 并补齐所有新增回归与对抗性测试（Python + Node + `archive_check` 拒绝测试），运行 Stage 1 快门。
- [x] 5.1 执行 1+1 独立只读盲审（Codex + Kimi）并收敛，运行 Stage 2 完整门禁、`archive_check.py --require-committed`，同步主规格归档并提交 Git。
