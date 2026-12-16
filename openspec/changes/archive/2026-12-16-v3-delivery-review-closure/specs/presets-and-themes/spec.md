## MODIFIED Requirements

### Requirement: Context-Isolated Blind Review & Structured Adoption Table
系统 SHALL 提供 `presets/review_rules.yaml` SSOT 与 `ppt_expert_engine/review.py`（保留 `workflow.save_review_report` 兼容入口），维护不可变轮次归档 `.review/reviews/round_NNN.json` 与 `review_report.json` 最新指针：v1 非绑定调用保持向后兼容并标记 `delivery_eligible: false`；`--strict` / `schema_version >= "2.0"` / 绑定哈希调用 MUST 强校验 `qa_passed`、渲染哈希、逐页 PNG 证据（含 `page_id == "deck"` 绑定实际渲染页 PNG，禁 `contact-sheet.png` 佐证 `G1..G3` 或 `resolved`）、`G1..G6` 与 5 遍快扫 `CheckResult`、`statuses` 生命周期（`open|accepted|patched|resolved|regressed|waived|needs_user|rejected`）、未决 Finding 结转、未改动页仅凭显式前序绑定哈希继承（数值/结论变更强制复核 `G1`/`G4`）、新增/重开指纹跨轮复发振荡检测及非隔离上限 `READY_FOR_HUMAN`。

#### Scenario: AC-16 结构化盲审采纳表落盘与非隔离显式标记
- **WHEN** 调用 `save-review-report` 提交包含 `findings` 与采纳决策（`accept`/`reject`/`needs_user`）的 JSON，以及提交缺失 `decision`、非法 `decision` 或非布尔 `is_isolated: "true"` 的负例
- **THEN** 合法报告成功写入 `review_report.json` 并如实保留 `is_isolated` 标志；非法决策、缺失 `page_id` 或非布尔 `is_isolated` MUST 以 `INVALID_REVIEW_REPORT` 拒绝且零写入；即使只有 1 条合法 `accept` 项也允许正常通过，不被“至少 3 缺陷”硬卡。

#### Scenario: AC-24 严格评审证据链、Contact Sheet 禁令、未决结转与振荡熔断
- **WHEN** 在严格模式下分别提交（a）引用错误 `page_id` PNG 哈希或用 `contact-sheet.png` 佐证 `G1`/`resolved` 的报告、（b）`G1` 为 `UNKNOWN` 却声明 `overall_verdict="PASS"` 的报告、（c）Round 1 仅复审目标页但漏掉 Round 0 未决 `high` Finding 或重复触发相同 `finding_fingerprint` 的报告
- **THEN** （a）与（b）MUST 以 `INVALID_REVIEW_REPORT` Fail-Closed 拒绝且零修改既有 `.review/reviews/` 与 `review_report.json`；（c）系统自动结转 Round 0 未决 Finding（防止局部复审吞掉未决缺陷），并在相同指纹跨轮复发时标记 `oscillation_detected=true` 供 `delivery-gate` 阻断为 `NEEDS_HUMAN`；同时既有 v1 `AC-16` 兼容用例仍正常通过。
