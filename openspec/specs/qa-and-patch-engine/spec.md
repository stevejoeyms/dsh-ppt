# qa-and-patch-engine Specification

## Purpose
定义 PPT 运行态状态机、大纲确认门、基于 `ppt-master` 的双阶段确定性 QA 门禁（SVG 前置门与 OOXML 后置门）及上限 2 轮的定向局部返工闭环。

## Requirements

### Requirement: Idempotent Run State Machine & Confirmed Plan Gate
系统 SHALL 通过 `ppt_expert_engine/workflow.py` 维护加锁、原子化的运行目录（`run_state.json`、`storyline_plan.json`、`design_contract.json`、`build_manifest.json`、`pages/pXX/`、`qa_report.json`、`review_patch_request.json`、`exports/`），在 `confirm-plan` 时校验完整大纲结构并绑定 `confirmed_plan_sha256`、`contract_sha256` 及幂等请求载荷，追踪权威文档版本（`svg_authored` vs `pptx_roundtrip`），并在源码变更时立即使构建与 QA 缓存失效。

#### Scenario: AC-09 大纲确认门阻断未确认编译（零副作用）
- **WHEN** `storyline_plan.json` 尚未经 `confirm-plan` 锁定（`confirmed_at` 为空或 `Out-of-Scope` 缺失）时调用 `build-pptx`
- **THEN** 系统 MUST 返回 `PLAN_NOT_CONFIRMED`（或 `INVALID_PLAN`），不修改 `run_state.json` 阶段且不生成 `.pptx`。

#### Scenario: AC-10 幂等 `caller_op_id` 重试不产生重复副作用
- **WHEN** 使用相同 `caller_op_id` 重复执行 `save-plan` 或 `apply-review-patch`
- **THEN** 系统返回既有已提交结果且 `rework_round` / 页列表不重复递增。

#### Scenario: Reject stale QA after slide edit and preserve roundtrip revisions
- **WHEN** `compile-slide` modifies a slide after a prior `build-pptx` without rebuilding
- **THEN** `qa-gate` fails with `STALE_BUILD_ARTIFACT` instead of certifying the outdated `.pptx`
- **AND** after `apply-review-patch` transitions the run to `pptx_roundtrip`, subsequent `build-pptx` and `qa-gate` operate on the roundtrip workspace rather than reverting to stale `pages/*/slide.svg`.

### Requirement: Deterministic Pre-Compile & Post-Compile QA Gates
系统 SHALL 提供 `qa_lint` 双阶段硬门禁：前置门（`--stage pre`）使用 `defusedxml` 解析属性、支持 `<tspan>` 多行与 `text-anchor`、按最内层包围背景框计算 WCAG 对比度、拦截非空缺页、G2 零基线截断、BT.709 灰度不可区分、6 区 `> 0.5px` 坐标跳动、文本余量溢出与占位符；后置门（`--stage post`）先筛查 `.pptx` OPC 安全边界并封装 `pptx_delivery_check.py`，校验 `p:sp`/`p:pic`/`p:graphicFrame` 越界、缺失 `<a:latin>`/`<a:ea>`、禁用 `normAutofit`、且强制校验声明的原生图表/表格未被静默降级。

#### Scenario: AC-11 前置门拦截零基线截断、6 区跳动与文本余量溢出
- **WHEN** 向 `qa_lint --stage pre` 提交包含截断零基线柱图、标题带 Y 坐标偏移 `> 0.5px` 或文本超出 `12%` 余量边界的 SVG
- **THEN** 系统 MUST 返回非零退出码与结构化缺陷列表（含 `page_id`、`rule_id`），并阻止 `build-pptx` 导出最终 `.pptx`。

#### Scenario: AC-12 后置门拦截缺失 `<a:latin>`/`<a:ea>`、列宽与 `normAutofit` 并放行合规原生 PPTX
- **WHEN** 对合规 SVG 编译生成的 `.pptx` 执行 `qa_lint --stage post`，以及对人为移除 `<a:ea>`、缺失 `<a:gridCol>` 列宽或注入非公式 `normAutofit` 的异常 `.pptx` 执行检查
- **THEN** 合规 `.pptx` 通过 `pptx_delivery_check.py` 与 OOXML 检查；异常 `.pptx` MUST Fail-Closed 报错并指出缺失/违规节点。

#### Scenario: Detect single-quoted native chart and fail if degraded
- **WHEN** a slide SVG declares `data-pptx-replace-with='chart'`
- **THEN** `compiler` enables native chart compilation using `theme_colors.py` compatible slot names and verifies `/ppt/charts/chart*.xml` exists in the output `.pptx`
- **AND** if a declared native object is absent in the compiled `.pptx`, build/QA fails with `NATIVE_OBJECT_DEGRADED`.

### Requirement: Targeted Review Patch Loop & Max 2 Rework Cap
系统 SHALL 支持对已生成 SVG 或回传 `.pptx`（`--roundtrip` 及 `unpack-roundtrip`）仅在隔离候选版本目录内重做 `target_slides` 列表中的页面，在运行前置/后置 QA 通过后原子提交导出、`meta.json` 哈希、回执与 `rework_round`，MUST 验证未点名页 SHA-256 保持不变，强制 `rework_round <= min(L1, profile)`，并在 `needs_human` 状态下阻断绕过熔断的编译或构建。

#### Scenario: AC-13 定向局部返工锁定未点名页及第 3 轮熔断
- **WHEN** 仅针对 `p02` 提交返工请求，且在 `rework_round == 2` 后再次提交第 3 轮返工
- **THEN** 第 1/2 轮仅 `p02` 产物更新、未点名页 SHA-256 字节不变；第 3 轮 MUST 返回 `REWORK_CAP_EXCEEDED` 并将状态置为 `needs_human`，零修改任何页面，且后续 `compile-slide` / `build-pptx` 均被阻断。

#### Scenario: Atomic rollback on failed patch lint
- **WHEN** a patch fails QA lint or native object verification inside the candidate revision
- **THEN** the active export, `run_state.json`, and `rework_count` remain unmodified.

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
