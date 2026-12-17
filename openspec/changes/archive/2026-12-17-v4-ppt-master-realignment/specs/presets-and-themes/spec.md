## MODIFIED Requirements

### Requirement: Decoupled Presets & Non-L1 Override Governance
系统 SHALL 维护全局共享的 `presets/` 结构化规则体系（`l1_locks.yaml`、3 套档案 `profiles/{consulting-async,keynote-oral,explanatory}.yaml`、`slide_patterns.yaml` 及配套人类可读文档），支持可插拔 `rule_pack` 绑定（`style_ref`、`visual_style_ref`、`layout_mode`，其中 `consulting-async` 默认绑定 `mbb-consulting` + `swiss-minimal` 白底细线规范）及工作区 `preset_override.yaml` 对白名单 `L2–L5` 偏好进行受控覆盖，强制拦截任何 `L1` 越权（含通过 `rule_pack` 覆盖 `L1`）、未知键、越界覆盖、非有限浮点（`NaN`/`Inf`）及非整数轮次，并按 `min(L1, profile)` 强制生效；同时 `slide_patterns.yaml` 与 `storyline_blueprints.md` MUST 去除默认方格卡片引导词并补充多样化非卡片视觉载体说明。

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

#### Scenario: AC-28 Rulepack 可插拔绑定与 L1 不可覆盖
- **WHEN** 加载 `consulting-async` 预设及包含试图覆盖 `l1_locks` 的 `rule_pack` 覆盖配置
- **THEN** `consulting-async` 返回包含 `mbb-consulting` + `swiss-minimal` 的 `rule_pack` 并反映在 `effective_preset_hash`；试图通过 `rule_pack` 覆盖 `l1_locks` MUST 以 `L1_OVERRIDE_FORBIDDEN` 拒绝。

### Requirement: Multi-Client Color Theme Validation & Decoupling
系统 SHALL 支持独立于模板几何的 `themes/<theme_id>.json` 色系配置（强制包含完整 `color_slots` 与 `budget_ratio`），并在入库与冻结契约前执行 `validate-theme` 硬校验（缺槽拦截、有限数字与 `0..100` 单项预算范围、strict bool `series_patterns_or_markers`、WCAG 2.2 对比度含 `0.04045` sRGB 阈值与 BT.709 灰度可区分性），且所有 JSON 序列化禁用 `NaN`/`Inf`；并在 `contracts.py` 实现 `Theme -> Brand` 投影与 3 层不可逆优先级裁决（Tier 1 `L1 交付红线` > Tier 2 `客户模板壳与原色（显式指定 --theme 时保留母版壳并由 Theme 覆盖配色槽位）` > Tier 3 `咨询 Rulepack 表达规范`）。

#### Scenario: AC-03 合法客户色系热切换与哈希隔离
- **WHEN** 基于同一已蒸馏模板 `corp-default` 分别绑定不同合法色系（如 `corp-navy` 与 `emerald-brief`）执行 `freeze-contract`
- **THEN** 系统分别写入独立目标路径（默认 `<workspace>/design_contract.<theme_id>.json` 或显式 `--output`），两者的 `tokens_hash` 保持一致、`effective_theme_hash` 不同（基于规范化 JSON 哈希，不受空白/键序影响），且 `clean_template.pptx` 与 `anchors/` 字节完全未变。

#### Scenario: AC-04 拒绝缺槽、超预算、低对比度或灰度不可区分色系（零副作用）
- **WHEN** 提交给 `validate-theme` 的色系缺少必填 `color_slots`、违反 `75-20-5` 面积预算（如 `accent > 10` 或 `bg_neutral < 75`）、存在正文对比度 `< 4.5:1` / 大字 `< 3.0:1`，或 `ibcs_pos`/`ibcs_neg`（或相邻图表序列）BT.709 灰度亮度差 `< 12` 且无双重编码标记
- **THEN** 系统 MUST 返回 `THEME_VALIDATION_FAILED` 及违规色槽明细，拒绝冻结契约且零副作用。

#### Scenario: Reject malformed theme budget or string boolean
- **WHEN** a theme specifies `{"bg_neutral": 110, "neutral": -15, "accent": 5}` or `series_patterns_or_markers: "false"`
- **THEN** `validate-theme` fails with `THEME_VALIDATION_FAILED`.

#### Scenario: AC-29 客户模板壳与显式换肤 3 层优先级投影
- **WHEN** 使用带原生客户原色的模板分别以（a）`template-native` 默认主题和（b）显式 `--theme <client_theme>` 调用 `freeze-contract`
- **THEN** （a）保留客户模板原色与母版壳且 `l1_locks` 全量生效；（b）保留客户模板母版壳并由 `Theme -> Brand` 投影覆盖配色槽位，产出独立 `contract_sha256` 且未改变 `l1_locks`。
