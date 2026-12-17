## MODIFIED Requirements

### Requirement: Idempotent Run State Machine & Confirmed Plan Gate
系统 SHALL 通过 `ppt_expert_engine/workflow.py` 维护加锁、原子化的运行目录（`run_state.json`、`storyline_plan.json`、`design_contract.json`、`build_manifest.json`、`pages/pXX/`、`qa_report.json`、`review_patch_request.json`、`exports/`），在 `save-plan` 与 `confirm-plan` 时强制将 Step 2 升级为“单页表达简报”（每页含 `slide_id`、`seq`、`title`、`pattern_id` 属于 16 种已定义模式、`core_message`、`audience_move`、`relationships`、`composition`、`visual_carrier`，且 `data`/`comparison`/`matrix` 页含非空 `evidence_refs` 与表格“轴先于格”四要素，整体计划含 `out_of_scope`），绑定 `confirmed_plan_sha256`、`contract_sha256` 及幂等请求载荷，追踪权威文档版本（`svg_authored` vs `pptx_roundtrip`），提供 `get-slide-brief` 与 `compile-slide --spec` 将单页表达简报透传给 Step 3 与 `qa_lint.py`，并在源码变更时立即使构建与 QA 缓存失效。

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

#### Scenario: AC-26 单页表达简报强制校验与空壳拒绝
- **WHEN** 调用 `save-plan` 分别提交（a）仅含 `{slide_id, seq, title}` 或缺失 `core_message`/`composition`/`visual_carrier`/非法 `pattern_id` 的简报，以及（b）包含完整 16 模式之一、单页表达简报字段与 `out_of_scope` 的计划并通过 `get-slide-brief` 查询
- **THEN** （a）MUST 以 `INVALID_PLAN` Fail-Closed 拒绝且零修改 `storyline_plan.json` 与 `run_state.json`；（b）成功落盘并通过 `get-slide-brief` 完整返回该页表达简报与契约上下文。

### Requirement: Deterministic Pre-Compile & Post-Compile QA Gates
系统 SHALL 提供 `qa_lint` 双阶段硬门禁：前置门（`--stage pre`）使用 `defusedxml` 解析属性、支持 `<tspan>` 多行与 `text-anchor`、按最内层包围背景框计算 WCAG 对比度、拦截非空缺页、G2 零基线截断、BT.709 灰度不可区分、文本余量溢出与占位符，解除默认 6 区坐标强锁（仅当合约显式声明 `legacy_6zone: true` 时校验 6 区 `> 0.5px` 坐标跳动），将 SVG `<filter>` 校验对齐 `third_party/ppt-master/skills/ppt-master/scripts/svg_quality_checker.py` 安全白名单（保留 `<mask>` 与未授权外部 URI 阻断），透传 `[CARRIERS]` 单调性诊断，并拦截“单页简报声明 `visual_carrier` 为 `chart`/`flow`/`topology`/`table` 却退化为 `>=3` 个 `<rect>` 纯卡片”的违约 SVG；同时在 `compile-slide` / `build-pptx` 自动调用 `stamp_native_fallbacks.py`（保持 `third_party/ppt-master` 只读）；后置门（`--stage post`）先筛查 `.pptx` OPC 安全边界并封装 `pptx_delivery_check.py`，校验 `p:sp`/`p:pic`/`p:graphicFrame` 越界、缺失 `<a:latin>`/`<a:ea>`、禁用 `normAutofit`、且强制校验声明的原生图表/表格未被静默降级。

#### Scenario: AC-11 前置门拦截零基线截断、6 区跳动与文本余量溢出
- **WHEN** 向 `qa_lint --stage pre` 提交包含截断零基线柱图、在 `legacy_6zone: true` 契约下标题带 Y 坐标偏移 `> 0.5px` 或文本超出 `12%` 余量边界的 SVG
- **THEN** 系统 MUST 返回非零退出码与结构化缺陷列表（含 `page_id`、`rule_id`），并阻止 `build-pptx` 导出最终 `.pptx`。

#### Scenario: AC-12 后置门拦截缺失 `<a:latin>`/`<a:ea>`、列宽与 `normAutofit` 并放行合规原生 PPTX
- **WHEN** 对合规 SVG 编译生成的 `.pptx` 执行 `qa_lint --stage post`，以及对人为移除 `<a:ea>`、缺失 `<a:gridCol>` 列宽或注入非公式 `normAutofit` 的异常 `.pptx` 执行检查
- **THEN** 合规 `.pptx` 通过 `pptx_delivery_check.py` 与 OOXML 检查；异常 `.pptx` MUST Fail-Closed 报错并指出缺失/违规节点。

#### Scenario: Detect single-quoted native chart and fail if degraded
- **WHEN** a slide SVG declares `data-pptx-replace-with='chart'`
- **THEN** `compiler` enables native chart compilation using `theme_colors.py` compatible slot names and verifies `/ppt/charts/chart*.xml` exists in the output `.pptx`
- **AND** if a declared native object is absent in the compiled `.pptx`, build/QA fails with `NATIVE_OBJECT_DEGRADED`.

#### Scenario: AC-27 解除默认 6 区死框并拦截图表退化为纯方格卡片
- **WHEN** 对符合 `mbb-consulting` 白底细线风格（无 `zone_*` 矩形、含白名单 `<filter>` 与原生折线/拓扑路径）的 SVG 运行 `qa-lint --stage pre`，随后对 `visual_carrier="chart"` 却仅包含 4 个 `<rect>` 卡片的退化 SVG 运行 `qa-lint --stage pre`
- **THEN** 前者在默认模式下通过校验并透传 `carriers_diagnostic`；后者 MUST 被 `CARRIER_DEGRADATION_CARDS` 阻断且明确报告页码与原因，而在显式声明 `legacy_6zone: true` 的兼容性契约下仍校验 `zones_6`。
