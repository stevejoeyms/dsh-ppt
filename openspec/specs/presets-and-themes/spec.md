# presets-and-themes Specification

## Purpose
定义全局可扩展的 PPT 方法论预设层（`L1` 锁定、3 套规则档案、16 Patterns 与 14 图表路由）及与母版几何解耦的多客户色系硬校验与契约冻结规范。

## Requirements

### Requirement: Decoupled Presets & Non-L1 Override Governance
系统 SHALL 维护全局共享的 `presets/` 结构化规则体系（`l1_locks.yaml`、3 套档案 `profiles/{consulting-async,keynote-oral,explanatory}.yaml`、`slide_patterns.yaml` 及配套人类可读文档），并支持工作区 `preset_override.yaml` 对白名单 `L2–L5` 偏好进行受控覆盖，同时 MUST 严格拦截任何 `L1` 越权、未知键或越界覆盖。

#### Scenario: AC-01 加载默认与指定规则档案及局部覆盖
- **WHEN** 调用 `freeze-contract` 或 `list-assets` 指定 `preset=consulting-async | keynote-oral | explanatory`（及可选合法 `L2–L5` `preset_override.yaml`）
- **THEN** 系统返回完整解析后的规则契约，包含对应媒介留白、字号底线、16 个核心 Patterns 与 14 种三层定量图表路由表，并同时记录 `base_preset_hash` 与 `effective_preset_hash`（有合法覆盖时 `base_preset_hash` 不变、`effective_preset_hash` 变化，且基础 `presets/` 文件不被修改）。

#### Scenario: AC-02 拒绝越权覆盖 L1、未知键或越界 L2（零副作用）
- **WHEN** `preset_override.yaml` 尝试修改 `L1` 规则（含顶层或嵌套键如 `l1.allow_3d_charts: true`）、传入未知字段或越界 L2 值（如 `whitespace_min: 0.02`）
- **THEN** 系统 MUST 以 `L1_OVERRIDE_FORBIDDEN` 或 `INVALID_PRESET_OVERRIDE` Fail-Closed 拒绝，零写入 `design_contract.json`。

### Requirement: Multi-Client Color Theme Validation & Decoupling
系统 SHALL 支持独立于模板几何的 `themes/<theme_id>.json` 色系配置（强制包含完整 `color_slots` 与 `budget_ratio`），并在入库与冻结契约前执行 `validate-theme` 硬校验（缺槽拦截、75-20-5 面积预算、WCAG 2.2 对比度与 BT.709 灰度可区分性）。

#### Scenario: AC-03 合法客户色系热切换与哈希隔离
- **WHEN** 基于同一已蒸馏模板 `corp-default` 分别绑定不同合法色系（如 `corp-navy` 与 `emerald-brief`）执行 `freeze-contract`
- **THEN** 系统分别写入独立目标路径（默认 `<workspace>/design_contract.<theme_id>.json` 或显式 `--output`），两者的 `tokens_hash` 保持一致、`effective_theme_hash` 不同（基于规范化 JSON 哈希，不受空白/键序影响），且 `clean_template.pptx` 与 `anchors/` 字节完全未变。

#### Scenario: AC-04 拒绝缺槽、超预算、低对比度或灰度不可区分色系（零副作用）
- **WHEN** 提交给 `validate-theme` 的色系缺少必填 `color_slots`、违反 `75-20-5` 面积预算（如 `accent > 10` 或 `bg_neutral < 75`）、存在正文对比度 `< 4.5:1` / 大字 `< 3.0:1`，或 `ibcs_pos`/`ibcs_neg`（或相邻图表序列）BT.709 灰度亮度差 `< 12` 且无双重编码标记
- **THEN** 系统 MUST 返回 `THEME_VALIDATION_FAILED` 及违规色槽明细，拒绝冻结契约且零副作用。
