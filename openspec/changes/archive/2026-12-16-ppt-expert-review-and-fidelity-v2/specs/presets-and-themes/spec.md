# presets-and-themes Specification Delta

## ADDED Requirements

### Requirement: Context-Isolated Blind Review & Structured Adoption Table
系统 SHALL 提供 `presets/blind_review.md` 与 `workflow.save_review_report()`（CLI `save-review-report --workspace <dir> --report-json <path_or_json>`），定义与生成推理隔离的盲审规约、反示例标题与「轴先于格」表格语义约束，并将评审结论落盘为结构化 `review_report.json`（含严格 bool `is_isolated`、`findings` 与 `accept|reject|needs_user` 采纳表）；`SKILL.md` 第 4 步 MUST 仅将 `accept` 项路由至 `apply-review-patch`，禁止把“至少 3 个缺陷”或 70 分制设为硬阻断门。

#### Scenario: AC-16 结构化盲审采纳表落盘与非隔离显式标记
- **WHEN** 调用 `save-review-report` 提交包含 `findings` 与采纳决策（`accept`/`reject`/`needs_user`）的 JSON，以及提交缺失 `decision`、非法 `decision` 或非布尔 `is_isolated: "true"` 的负例
- **THEN** 合法报告成功写入 `review_report.json` 并如实保留 `is_isolated` 标志；非法决策、缺失 `page_id` 或非布尔 `is_isolated` MUST 以 `INVALID_REVIEW_REPORT` 拒绝且零写入；即使只有 1 条合法 `accept` 项也允许正常通过，不被“至少 3 缺陷”硬卡。

### Requirement: Brand Compliance Metadata & Hash Isolation
系统 SHALL 支持主题配置中的 `brand_compliance` 元数据（`color_status: generic|approx|verified`、`source_reference`、`logo_policy: none|official_only|user_provided`、`rights_note`；缺省主题默认 `generic`），在 `theme_validator.py` 规范化阶段校验（`verified` 必须含非空 `source_reference`，非 dict 拒绝）并保留该字段，将其纳入 `effective_theme_hash`、`design_contract.json` 与 `list-assets` 输出，且确保模板几何 `tokens_hash` 不受主题 `brand_compliance` 变更影响。

#### Scenario: AC-17 品牌可信度元数据校验与几何哈希隔离
- **WHEN** 基于同一模板分别使用相同 `color_slots` 但不同合法 `brand_compliance`（`approx` vs `verified` 含 `source_reference`）的主题，以及 `color_status: "verified"` 但 `source_reference` 为空或非法 `color_status: "official_fake"` 的负例执行 `validate-theme` 与 `freeze-contract`
- **THEN** 合法主题保留 `brand_compliance` 并使两者 `effective_theme_hash` 不同而模板 `tokens_hash` 保持一致；缺来源的 `verified` 或非法 `color_status`/`logo_policy` MUST 以 `THEME_VALIDATION_FAILED` 拒绝且零副作用。
