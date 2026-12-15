# qa-and-patch-engine Specification

## Purpose
定义 PPT 运行态状态机、大纲确认门、基于 `ppt-master` 的双阶段确定性 QA 门禁（SVG 前置门与 OOXML 后置门）及上限 2 轮的定向局部返工闭环。

## Requirements

### Requirement: Idempotent Run State Machine & Confirmed Plan Gate
系统 SHALL 通过 `ppt_expert_engine/workflow.py` 维护规范化运行目录（`run_state.json`、`storyline_plan.json`、`design_contract.json`、`pages/pXX/`、`qa_report.json`、`review_patch_request.json`、`exports/`），MUST 在大纲未人工确认前阻断生成与编译，且所有状态变更 MUST 具备幂等性与原子持久化保证。

#### Scenario: AC-09 大纲确认门阻断未确认编译（零副作用）
- **WHEN** `storyline_plan.json` 尚未经 `confirm-plan` 锁定（`confirmed_at` 为空或 `Out-of-Scope` 缺失）时调用 `build-pptx`
- **THEN** 系统 MUST 返回 `PLAN_NOT_CONFIRMED`（或 `INVALID_PLAN`），不修改 `run_state.json` 阶段且不生成 `.pptx`。

#### Scenario: AC-10 幂等 `caller_op_id` 重试不产生重复副作用
- **WHEN** 使用相同 `caller_op_id` 重复执行 `save-plan` 或 `apply-review-patch`
- **THEN** 系统返回既有已提交结果且 `rework_round` / 页列表不重复递增。

### Requirement: Deterministic Pre-Compile & Post-Compile QA Gates
系统 SHALL 提供 `qa_lint` 双阶段硬门禁：前置门（`--stage pre`）封装 `svg_quality_checker.py` 并阻断 G2 零基线截断、WCAG 对比度不足、BT.709 灰度不可区分、6 区 `> 0.5px` 坐标跳动、文本 12% 跨端宽度余量溢出与 `TBD`/`Lorem` 占位符；后置门（`--stage post`）封装 `pptx_delivery_check.py` 并阻断缺失 `<a:latin>`/`<a:ea>`、禁用 `normAutofit` 及越界几何。

#### Scenario: AC-11 前置门拦截零基线截断、6 区跳动与文本余量溢出
- **WHEN** 向 `qa_lint --stage pre` 提交包含截断零基线柱图、标题带 Y 坐标偏移 `> 0.5px` 或文本超出 `12%` 余量边界的 SVG
- **THEN** 系统 MUST 返回非零退出码与结构化缺陷列表（含 `page_id`、`rule_id`），并阻止 `build-pptx` 导出最终 `.pptx`。

#### Scenario: AC-12 后置门拦截缺失 `<a:latin>`/`<a:ea>`、列宽与 `normAutofit` 并放行合规原生 PPTX
- **WHEN** 对合规 SVG 编译生成的 `.pptx` 执行 `qa_lint --stage post`，以及对人为移除 `<a:ea>`、缺失 `<a:gridCol>` 列宽或注入非公式 `normAutofit` 的异常 `.pptx` 执行检查
- **THEN** 合规 `.pptx` 通过 `pptx_delivery_check.py` 与 OOXML 检查；异常 `.pptx` MUST Fail-Closed 报错并指出缺失/违规节点。

### Requirement: Targeted Review Patch Loop & Max 2 Rework Cap
系统 SHALL 支持对已生成 SVG 或回传 `.pptx`（`--roundtrip`）仅重做 `target_slides` 列表中的页面，MUST 验证未点名页 SHA-256 保持不变，且 MUST 强制 `rework_round <= 2`。

#### Scenario: AC-13 定向局部返工锁定未点名页及第 3 轮熔断
- **WHEN** 仅针对 `p02` 提交返工请求，且在 `rework_round == 2` 后再次提交第 3 轮返工
- **THEN** 第 1/2 轮仅 `p02` 产物更新、未点名页 SHA-256 字节不变；第 3 轮 MUST 返回 `REWORK_CAP_EXCEEDED` 并将状态置为 `needs_human`，零修改任何页面。
