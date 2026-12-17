# Design: v4-ppt-master-realignment

## 1. 模块边界、有向无环依赖与 SSOT
保持严格无环拓扑与 **`third_party/ppt-master` 100% 只读**：
`security.py` → `contracts.py` / `preset_loader.py` / `theme_validator.py` → `distill.py` → `workflow.py` → `qa_lint.py` / `compiler.py` → `render_preview.py` / `review.py` / `patcher.py` / `delivery.py` → `cli.py`。

| 模块 | 职责与边界 | SSOT 唯一权威归属 | 显式不做 |
| --- | --- | --- | --- |
| `preset_loader.py` | 校验 `rule_pack`（`style_ref`、`visual_style_ref`、`layout_mode`）白名单存在性、禁止 L1 键、将内容摘要纳入 `effective_preset_hash` | `presets/profiles/*.yaml` + `l1_locks.yaml` | 不允许 `rule_pack` 覆盖 `l1_locks` |
| `distill.py` | 调 `pptx_template_import.py` 生成原生工作区（`clean_template.pptx`/`design_spec.md`/`spec_lock.md`/`native_theme.json`）+ 安全扫雷 + `FONT_FALLBACK_MAP` + 原子回滚 | `template_registry.yaml` + `<alias>/tokens.json` | 不修改 `third_party/ppt-master`；`staging` 用 `pid+uuid` 隔离 |
| `contracts.py` | `Theme -> Brand` 投影（`template-native` 默认校验原色 WCAG/灰度 L1，显式 `--theme` 覆盖色槽）+ 冻结 `design_spec_sha256`/`spec_lock_sha256` | `design_contract.<theme>.json` | 不在运行期动态改写冻结哈希；兼容旧版 `tokens.json` |
| `workflow.py` | Step 2 `plan_schema_version: "2.0"`（默认）单页表达简报强校验（保留 `"1.0"` 兼容旧夹具）+ `get-slide-brief` + `compile-slide --spec` 一致性校验 | `storyline_plan.json` + `run_state.json` | 不允许 `--spec` 与已确认 `storyline_plan.json` 冲突 |
| `qa_lint.py` | `require_6zones` 默认 `False`（`legacy_6zone: true` 时启用，含坐标抖动）、`<filter>` 对齐 `svg_quality_checker.py`、`carrier_receipt` 透传与 `CARRIER_DEGRADATION_CARDS` | `qa_lint.py` + `svg_quality_checker.py` | 豁免含原生图表/表格标记与数据路径的 SVG，排除背景矩形 |
| `compiler.py` | 删除 `_synthesize_spec_lock()`；消费真实 `design_spec.md` + `spec_lock.md`；支持 `structured` 编译与显式 `flat` + `fallback_reason`；自动 `stamp_native_fallbacks.py` | `build_manifest.json` + `spec_lock.md` | 不静默丢弃客户母版或省略 `fallback_reason` |
| `cli.py` + `index.js` | `get-asset` 放开 `third_party/ppt-master/skills/ppt-master/{references,templates/styles,templates/charts,templates/tables}/`（禁 `scripts/`）；新增 `get-slide-brief`/`recall-viz`/`preset-shape`/`sync-icons`/`measure-text`；`index.js <= 250 LOC` | `ALLOWED_COMMANDS` + `_ASSET_ALLOWLIST` | `sync-icons` 限工作区内写入；`preset-shape` 禁 `-` stdin |

## 2. 核心契约、3 层优先级与向后兼容
1. **3 层优先级裁决（不可逆）**：
   - **Tier 1（L1 交付红线）**：`l1_locks.yaml`（零基线、禁用 3D/雷达/超 4 块饼图、WCAG 对比度、灰度零丢失、G1–G6、Win/Mac/WPS 字体安全）最高，任何模板或换肤均不可覆盖。
   - **Tier 2（客户模板壳与原色）**：真实 `.pptx` 蒸馏产出经 WCAG/BT.709 校验的 `native_theme.json`（不合规则 `template-native` 在 `freeze-contract` 阻断，除非显式 `--theme` 换肤）；显式 `--theme <id>` 时保留客户母版壳并由 `Theme -> Brand` 投影覆盖配色槽位。`brand_compliance` 仍严格遵守 `source_reference` 校验（不自动伪造 `verified`）。
   - **Tier 3（咨询表达与 Rulepack）**：`presets/profiles/*.yaml` 声明可插拔 `rule_pack`（如 `consulting-async` 默认 `mbb-consulting` + `swiss-minimal`），向 Step 2/3 注入表达与版式策略。
2. **Step 2 单页表达简报与载体保真（SSOT）**：
   - 默认 `plan_schema_version: "2.0"` 强校验 16 `pattern_id`、`core_message`、`audience_move`、`relationships`、`composition`、`visual_carrier`、`out_of_scope`，拒绝纯空白字符串、错类型、重复/跳号 `seq`；显式 `plan_schema_version: "1.0"` 保留既有 `AC-09..24` 夹具兼容。
   - `qa_lint` 直接从 `storyline_plan.json` 读取 `visual_carrier`：当其为 `chart`/`flow`/`topology`/`table` 且前景仅为 `>=2` 个卡片 `<rect>` 而无原生图表/表格标记或数据路径/连接线时，以 `CARRIER_DEGRADATION_CARDS` 阻断。
3. **V2 `dsh.client` UI 前向兼容边界**：
   - `list-assets` 输出 `rule_pack`；`get-run-state`/`build_manifest` 输出 `pptx_structure_mode` 与 `fallback_reason`；`qa_report.json` 输出 `carriers_diagnostic`。

## 3. 写后故障恢复、回退与离线包约束
- **原子提交与回滚**：`distill_template()` 在 `<alias>.<pid>.<uuid>` 临时目录完成 `pptx_template_import.py` 与安全扫描（禁 `vbaProject.bin`、外部 URI、路径穿越），原子提交并同步更新 `template_registry.yaml` 哈希。
- **编译模式显式回退**：仅当合约模板含有效 `design_spec.md`、`spec_lock.md` 与 `layout_catalog.yaml` 时走 `structured`；缺件或结构校验失败时记录 `pptx_structure_mode: "flat"` 与明确 `fallback_reason`（不静默降级）。
- **Windows 离线包边界**：仅使用 stdlib 与现有 `wheels_win64`（`defusedxml`, `PyYAML`, `python-pptx`, `Pillow`, `lxml`, `xlsxwriter`），严禁引入 AGPL `PyMuPDF`、`playwright` 或 `skia-pathops`。
