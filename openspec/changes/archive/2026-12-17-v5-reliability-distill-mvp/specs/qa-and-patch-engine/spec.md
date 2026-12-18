## ADDED Requirements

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
