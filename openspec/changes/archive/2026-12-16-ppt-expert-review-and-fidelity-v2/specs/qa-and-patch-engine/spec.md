# qa-and-patch-engine Specification Delta

## ADDED Requirements

### Requirement: Quantitative Evidence Chain & Table Axis Contract
系统 SHALL 在 `workflow.validate_storyline_plan()`（保留 `validate_plan_schema` 兼容别名）中校验定量数据页的 `evidence_refs`（含 `fact_id`、`source_ref`、`period`、`unit`、`value` 且有限数值）及同 `fact_id` 跨页一致性，以及矩阵/表格页（`P04_option_matrix` 或非空 `native_tables`）的 `row_axis`、`column_axis`、`claim_served`、`row_granularity` 契约，缺失或冲突时 Fail-Closed 拒绝。

#### Scenario: AC-18 拦截定量页缺来源及跨页 fact_id 冲突与表格缺轴
- **WHEN** 提交包含同 `fact_id` 跨页数值/单位冲突、缺失 `source_ref`/`period`/`unit` 或 `NaN` 数值的定量页，或缺少 `row_axis`/`column_axis` 的 `P04_option_matrix` 计划至 `save-plan` / `confirm-plan`
- **THEN** 系统 MUST 返回 `INVALID_PLAN` 并指出违规 `slide_id` 与字段，零修改 `storyline_plan.json` 与 `run_state.json`；补齐一致事实与轴字段后允许确认通过。

### Requirement: Roundtrip Receipt Verification, Atomic QA Commit & Preview Interface
系统 SHALL 解析上游 `ppt-master` postflight 四桶回执（校验四桶之和等于输出页数，且 `roundtrip_patch` 原子运行候选 `run_qa_gate()` 后提交并校验未点名页未重建），按数值页号排序支持 `>= 100` 页，`caller_op_id` 绑定补丁内容 SHA-256，强化 `qa_lint`（`svg_authored` 6 区完备性、`NaN` bounds 拒绝、`pt->px`、`<tspan>` 行宽），并提供 `render-preview` 接口（无渲染器返回 `SKIPPED_NO_RENDERER`）。

#### Scenario: AC-19 Roundtrip 原子 QA 提交、四桶未点名页重建拦截、百页排序与可选渲染接口
- **WHEN** 执行 `roundtrip_patch` 使上游回执报告未点名页不在 passthrough（意外 `rebuilt`）、四桶之和不匹配或候选 QA 失败；在 `>= 100` 页（`slide_10` / `slide_100` / `slide_11`）排序并复用 `caller_op_id` 提交不同补丁内容；提交 `NaN` bounds 或 `18pt` 超宽 `<tspan>` 到 `qa-lint --stage pre`；以及在无 LibreOffice 环境下调用 `render-preview`（或传入越界/`.pptm` 路径）
- **THEN** 未点名页重建（`ROUNDTRIP_UNEXPECTED_REBUILD`）或候选 QA 失败 MUST 回滚且保持活跃导出、`build_manifest.json`、`qa_report.json` 与 `run_state.json`（`rework_round`/`qa_passed`）不变；成功提交时 `qa_report.json` 绑定新导出哈希且 `qa_passed=True`；不同补丁内容复用同 `caller_op_id` MUST 返回 `IDEMPOTENCY_CONFLICT`；`slide_100` 排在 `slide_11` 之后；`NaN` bounds 与 `18pt` 溢出被拦截；合法 `.pptx` 调用 `render-preview` 返回 `SKIPPED_NO_RENDERER`（不伪报 PASS），越界或 `.pptm` 路径被 Fail-Closed 拒绝。
