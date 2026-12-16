# presets-and-themes Specification

## Purpose
定义全局可扩展的 PPT 方法论预设层（`L1` 锁定、3 套规则档案、16 Patterns 与 14 图表路由）及与母版几何解耦的多客户色系硬校验与契约冻结规范。

## Requirements

### Requirement: Decoupled Presets & Non-L1 Override Governance
系统 SHALL 维护全局共享的 `presets/` 结构化规则体系（`l1_locks.yaml`、3 套档案 `profiles/{consulting-async,keynote-oral,explanatory}.yaml`、`slide_patterns.yaml` 及配套人类可读文档），支持工作区 `preset_override.yaml` 对白名单 `L2–L5` 偏好进行受控覆盖，强制拦截任何 `L1` 越权、未知键、越界覆盖、非有限浮点（`NaN`/`Inf`）及非整数轮次，并按 `min(L1, profile)` 强制生效。

#### Scenario: AC-01 加载默认与指定规则档案及局部覆盖
- **WHEN** 调用 `freeze-contract` 或 `list-assets` 指定 `preset=consulting-async | keynote-oral | explanatory`（及可选合法 `L2–L5` `preset_override.yaml`）
- **THEN** 系统返回完整解析后的规则契约，包含对应媒介留白、字号底线、16 个核心 Patterns 与 14 种三层定量图表路由表，并同时记录 `base_preset_hash` 与 `effective_preset_hash`（有合法覆盖时 `base_preset_hash` 不变、`effective_preset_hash` 变化，且基础 `presets/` 文件不被修改）。

#### Scenario: AC-02 拒绝越权覆盖 L1、未知键或越界 L2（零副作用）
- **WHEN** `preset_override.yaml` 尝试修改 `L1` 规则（含顶层或嵌套键如 `l1.allow_3d_charts: true`）、传入未知字段或越界 L2 值（如 `whitespace_min: 0.02`）
- **THEN** 系统 MUST 以 `L1_OVERRIDE_FORBIDDEN` 或 `INVALID_PRESET_OVERRIDE` Fail-Closed 拒绝，零写入 `design_contract.json`。

#### Scenario: Reject non-finite profile overrides and enforce effective rework cap
- **WHEN** a profile override specifies `whitespace_min: .nan` or a non-integer `max_rework_rounds`
- **THEN** preset loading fails with `INVALID_PRESET_OVERRIDE`
- **AND** runtime rework enforcement uses `min(L1.max_rework_rounds_ceiling, profile.max_rework_rounds)`.

### Requirement: Multi-Client Color Theme Validation & Decoupling
系统 SHALL 支持独立于模板几何的 `themes/<theme_id>.json` 色系配置（强制包含完整 `color_slots` 与 `budget_ratio`），并在入库与冻结契约前执行 `validate-theme` 硬校验（缺槽拦截、有限数字与 `0..100` 单项预算范围、strict bool `series_patterns_or_markers`、WCAG 2.2 对比度含 `0.04045` sRGB 阈值与 BT.709 灰度可区分性），且所有 JSON 序列化禁用 `NaN`/`Inf`。

#### Scenario: AC-03 合法客户色系热切换与哈希隔离
- **WHEN** 基于同一已蒸馏模板 `corp-default` 分别绑定不同合法色系（如 `corp-navy` 与 `emerald-brief`）执行 `freeze-contract`
- **THEN** 系统分别写入独立目标路径（默认 `<workspace>/design_contract.<theme_id>.json` 或显式 `--output`），两者的 `tokens_hash` 保持一致、`effective_theme_hash` 不同（基于规范化 JSON 哈希，不受空白/键序影响），且 `clean_template.pptx` 与 `anchors/` 字节完全未变。

#### Scenario: AC-04 拒绝缺槽、超预算、低对比度或灰度不可区分色系（零副作用）
- **WHEN** 提交给 `validate-theme` 的色系缺少必填 `color_slots`、违反 `75-20-5` 面积预算（如 `accent > 10` 或 `bg_neutral < 75`）、存在正文对比度 `< 4.5:1` / 大字 `< 3.0:1`，或 `ibcs_pos`/`ibcs_neg`（或相邻图表序列）BT.709 灰度亮度差 `< 12` 且无双重编码标记
- **THEN** 系统 MUST 返回 `THEME_VALIDATION_FAILED` 及违规色槽明细，拒绝冻结契约且零副作用。

#### Scenario: Reject malformed theme budget or string boolean
- **WHEN** a theme specifies `{"bg_neutral": 110, "neutral": -15, "accent": 5}` or `series_patterns_or_markers: "false"`
- **THEN** `validate-theme` fails with `THEME_VALIDATION_FAILED`.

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
