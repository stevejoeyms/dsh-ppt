# qa-and-patch-engine Specification

## Purpose
定义 PPT 运行态状态机、大纲确认门、基于 `ppt-master` 的双阶段确定性 QA 门禁（SVG 前置门与 OOXML 后置门）及上限 2 轮的定向局部返工闭环。

## Requirements

### Requirement: Idempotent Run State Machine & Confirmed Plan Gate
系统 SHALL 通过 `workflow.py` 维护加锁、原子化运行目录，在 `save-plan`/`confirm-plan` 将 Step 2 升级为单页表达简报（16 `pattern_id`、`core_message`、`audience_move`、`relationships`、`composition`、`visual_carrier`、`out_of_scope` 及数据页 `evidence_refs`/表格轴约束，保留 `"1.0"` 兼容），绑定 `confirmed_plan_sha256`、`contract_sha256` 与幂等载荷，并通过 `get-slide-brief` 与 `compile-slide --spec` 一致性透传至 Step 3 与 `qa_lint.py`。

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
系统 SHALL 提供 `qa_lint` 双阶段硬门禁：前置门（`--stage pre`）校验 WCAG 对比度、G2 零基线、BT.709 灰度、文本余量与占位符，默认解除 6 区坐标强锁（仅 `legacy_6zone: true` 时启用），`<filter>` 对齐 `svg_quality_checker.py` 白名单（禁 `<mask>`/外链），透传 `[CARRIERS]` 并拦截 `CARRIER_DEGRADATION_CARDS`；构建自动调用 `stamp_native_fallbacks.py`；后置门（`--stage post`）校验 `.pptx` OPC 安全、`<a:latin>`/`<a:ea>`、禁 `normAutofit` 与原生对象防降级。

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

### Requirement: Required Final Render Evidence & Pluggable Renderer Backend
系统 SHALL 通过 `ppt_expert_engine/render_preview.py` 提供 `RendererBackend` 协议与 `LibreOfficeRenderer`（隔离 profile、CJK 安全路径、进程组超时查杀与 stale PNG 清理），在 `--run-id --required`（`--pptx` 可选且须与 `build_manifest` 一致）下生成页数/尺寸/分页 Contact Sheet/Advisory `blank_suspect` 校验、不可变 `.review/renders/<render_id>/render_report.json`（`render_sha256` 排除 PDF 时间戳）及 `diff_render_pages`；无 `--required` 保持 `SKIPPED_NO_RENDERER`，无渲染器传 `--required` MUST 落盘 `UNVERIFIED` 并以 `RENDERER_UNAVAILABLE` 拒绝。

#### Scenario: AC-21 强制最终渲染绑定、无渲染器 Fail-Closed 与页变化 Diff
- **WHEN** 在无可用渲染器下调用 `render-preview --workspace <dir> --run-id <id> --required`；随后在模拟渲染后端下对已构建运行调用 `render-preview --workspace <dir> --run-id <id> --required --contact-sheet`，再修改其中 1 页并重建渲染
- **THEN** 无渲染器 `--required` MUST 写入 `status="UNVERIFIED"`、`delivery_eligible=false` 的 `render_report.json` 并返回 `RENDERER_UNAVAILABLE`（非零退出码）；模拟渲染通过时产出不可变 `.review/renders/<render_id>/render_report.json`、Contact Sheet 与 `pages` 映射，两次相同 PPTX 渲染的 `render_sha256` 保持稳定；修改单页后 `diff_render_pages` 准确识别 `changed_pages` 与 `unchanged_pages`，且不要求修改 `third_party/ppt-master`。

### Requirement: Read-Only Stateless Delivery Gate
系统 SHALL 新增纯只读模块 `ppt_expert_engine/delivery.py` 与 CLI 命令 `delivery-gate`（`--workspace <dir> --run-id <id>`），在不写任何磁盘文件、不获取写锁、不修改 `run_state.stage` 且不调用 `run_qa_gate()` 的前提下，交叉核验当前 `run_state.json`、`build_manifest.json`、`qa_report.json`、`render_report.json` 与 `review_report.json` 的哈希与状态（含调用前后 `run_state.json` 快照一致检测），输出正交的 `evidence_milestone`（`QA_READY | RENDERED | REVIEW_PASS | DELIVERABLE`）与 `delivery_decision`（`PASS | READY_FOR_HUMAN | NEEDS_PATCH | NEEDS_HUMAN | UNVERIFIED`）。

#### Scenario: AC-22 只读 Delivery Gate 精确拦截陈旧渲染/非隔离自检/未决高危缺陷并放行闭环
- **WHEN** 分别在（a）仅有 QA PASS 无渲染或 v1 非绑定评审（`delivery_eligible != true`）、（b）渲染通过但 `is_isolated=false` 评审通过、（c）补丁重建后未重新渲染导致 `render_report` 哈希过期、（d）存在未解决 `fatal`/`high`/`accept` 缺陷（轮次未满 vs 已满 `max_rework_rounds`）或 `needs_user`/`oscillation_detected`、（e）隔离渲染+隔离盲审全部 `PASS` 且无未决阻断缺陷时调用 `delivery-gate`
- **THEN** （a）与（c）MUST 返回 `UNVERIFIED`；（b）返回 `READY_FOR_HUMAN`（`evidence_milestone="REVIEW_PASS"`）；（d）轮次未满且无 `needs_user`/振荡时返回 `NEEDS_PATCH`，轮次已满或含 `needs_user`/振荡时返回 `NEEDS_HUMAN`；（e）返回 `PASS`（`evidence_milestone="DELIVERABLE"`）；所有调用前后工作区文件与 `run_state.stage` 保持零写入。

### Requirement: Finding-Bound Patch, Dual-Lane Snapshot & Roll-Forward Stack-Top Rollback
系统 SHALL 强化 `ppt_expert_engine/patcher.py`：传入 `--finding-ids` 或 `--base-export-sha256`（或 `origin="finding_bound"`）时校验所选 Finding 为 `accept`、禁止 `deck_wide`（`page_id == "deck"` 或 `scope == "deck_wide"` 返回 `DECK_WIDE_REQUIRES_REPLAN`）、限制单轮软缺陷 `<= 2`（SSOT `review_rules.yaml`）并核验 `base_export_sha256`（`user_requested` 仅旁路 Finding 选择）；为双通道均增量落盘 `.review/patches/<patch_id>/` 快照（保留既有 `.review/backup/` 与 `.review/roundtrip_*/` 兼容）并提供栈顶前滚 `rollback-review-patch`（不递减 `rework_round`、不清空 `op_receipts`）。

#### Scenario: AC-23 Finding 绑定校验、Roundtrip 快照栈顶前滚回滚与防死循环
- **WHEN** （a）向 `apply-review-patch` 提交 `decision="reject"` 的 `finding_id`、超过 2 个软缺陷、`deck_wide` 缺陷或过期的 `--base-export-sha256`；（b）对 `roundtrip_patch` 成功提交后调用 `rollback-review-patch --patch-id <top>` 并在同一 `patch_id` 已回滚或发生后续编译后再调用 `rollback-review-patch`；（c）连续两轮局部返修后验证 `rework_round` 在回滚后未递减
- **THEN** （a）MUST 各自 Fail-Closed 拒绝且零修改活跃导出与 `run_state.json`；（b）栈顶 `roundtrip` 回滚成功前滚为新 revision、恢复原导出与 `authoritative_mode` 且 `qa_passed=True`，而重复/陈旧 `patch_id` 回滚 MUST 返回 `STALE_PATCH_SNAPSHOT`；（c）回滚后 `rework_round` 保持单调不减，`op_receipts` 不被擦除，防止 `patch -> rollback` 无限循环。

### Requirement: Mandatory v5 Fact Base Gate & Qualitative/Threshold Facts
系统 SHALL 为新建 v5 run 写入 `run_schema: "5.0"` 与 `fact_gate: "required"`，提供 `save-fact-base` 与 `confirm-fact-base` 管理 `fact_base.json`（支持 `quantitative`、`qualitative`、`threshold` 三类事实或显式 `no_external_facts: true`）；v5 run 缺失、删除或未确认 `fact_base.json` 时 `confirm-plan` MUST 阻断（仅无 `run_schema: "5.0"` 的既有 v4 夹具保持向后兼容）。

#### Scenario: AC-36 权威事实基座确认门与定量/定性/阈值绑定
- **WHEN** 在 v5 run 中未确认事实基座即调用 `confirm-plan`、计划 `evidence_refs` 与 `fact_base` 不一致、或使用 `qualitative`/`threshold` 事实与 `no_external_facts: true` 确认一致后推进流程
- **THEN** 未确认或不一致均以 `FACT_BASE_NOT_CONFIRMED` / `EVIDENCE_MISMATCH` 零副作用拒绝；确认一致时正常放行。

#### Scenario: AC-42 v5 Run 删除 `fact_base.json` 仍阻断（Fail-Closed）
- **WHEN** 在 v5 run 确认事实基座后删除磁盘上的 `fact_base.json` 再执行 `confirm-plan` 或 `build-pptx`
- **THEN** 系统以 `FACT_BASE_NOT_CONFIRMED` 阻断，无法通过删文件绕过事实门。

### Requirement: No-Op Patch Rejection & Finding-Anchored Render Diff Evidence
系统 SHALL 在 `apply-review-patch` 阶段先校验 `caller_op_id`，再对原始字节或 XML C14N 未变化或重复页的请求在快照与递增轮次前整体拒绝（`NO_OP_PATCH`）；`save-review-report --strict` MUST 以每条 `resolved` 视觉 finding 自身的 `evidence_png_sha256` 为锚点核验当前页 `png_sha256` 已变化且与原渲染像素 diff 真实变化（渲染器不一致判 `INCOMPARABLE` 阻断）。

#### Scenario: AC-37 拒绝空改补丁与 Finding 锚定像素变化校验
- **WHEN** 向 `apply-review-patch` 提交字节或 C14N 未变的 SVG、提交像素未变（`NO_VISUAL_CHANGE`）或渲染器不一致（`INCOMPARABLE`）并将 finding 标为 `resolved`，以及提交真实改变像素的补丁并重渲染
- **THEN** 空改以 `NO_OP_PATCH` 零副作用拒绝；无视觉变化或不可比在 `--strict` 下禁止标 `resolved`；真实改变目标页像素后放行。

#### Scenario: AC-41 渲染两次或走重编译路径仍校验 Finding 原证据变化
- **WHEN** 同一 run 连续执行两次 `render-preview` 覆盖最新报告，或走 `compile-slide → build-pptx → render-preview` 未经 `apply-review-patch` 的主路径，并将未真正改变像素的 finding 标为 `resolved`
- **THEN** `save-review-report --strict` 仍因当前页 `png_sha256` 与 finding 的 `evidence_png_sha256` 相同或无像素变化而以 `REVIEW_EVIDENCE_INVALID` 阻断。

#### Scenario: AC-38 移除 `retokenize` 与维持 `design_contract.json` 唯一视觉 SSOT
- **WHEN** 检查 CLI 子命令、插件 `ALLOWED_COMMANDS` 与三端 `SKILL.md`
- **THEN** 不存在 `retokenize` 命令或 `style_contract.json` 第二真源，`third_party/ppt-master` `git diff` 为空，且 `SKILL.md` 包含超预算裁剪与 `--theme` 对比度修复指引。

### Requirement: Four-Layer Hard Binding Between Distilled Template and Generation Pipeline
系统 SHALL 在下游生成链路强制执行四层硬绑定：`init-run` 锁定整包模板资产摘要；`save-plan` 绑定合法 `expression_id`/`variant_id` 并注入设计语言卡；`compile-slide` / `build-pptx` 阻断 Track B 直编并强制继承 `clean_template.pptx` 底壳；`review --strict` 核验设计语言卡遵循与逐页 PNG 证据。

#### Scenario: AC-49 下游四层硬绑定正反例与真实生成 E2E
- **WHEN** 分别篡改运行中资产摘要（`init-run`/运行时）、提交不存在的 `expression_id` 或越组 `variant_id`（`save-plan`）、将 Track B 变体直接用于 `compile-slide`、提交未继承指定底壳的输出（`build-pptx`）或陈旧盲审卡（`review --strict`），以及执行完整合法的蒸馏→确认→派生换色→生成→严格盲审 E2E
- **THEN** 五类越权或篡改反例均在对应阶段 Fail-Closed 阻断且零写入新有效状态；合法正例最终产出具备匹配可编辑母版、布局、Logo、图表与逐页渲染证据的 `.pptx`。
