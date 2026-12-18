# Design: V6 Governed Template Cleaning, Multi-Theme & 4-Layer Binding (M2)

## 1. Threat Model & Blast Radius
- **Tier**: `T1 单人本机受信任环境` / `T2 内网可信宿主代办`。源 `.pptx`（含嵌入 Excel/图表缓存/裁剪图片/Notes/XML）不可信；宿主绑定 `alias`，引擎按 `clients/<alias>` 与 `templates/<alias>` 隔离。
- **Blast Radius**: V5 默认 `standard` 路径、`AC-34`、`corp-default` allowlist（固定 `tokens_hash`）与既有 `v5` 生成链路保持兼容；`third_party/ppt-master` 只读零修改。
- **Forward Compatibility**: 版本化 `template_assets` 清单、候选版本指针 `r_NNN`、`themes/<name>.json` 与 `s3_semantic_spec.json` 为 M3 模型辅助与 V2 `dsh.client` UI 模板/色系管理预留稳定契约。

## 2. Invariants & SSOT Ownership
| ID | 不变量 | 唯一权威 (SSOT) | 消费点 |
|---|---|---|---|
| I-06 | S4 仅能消费已提交且哈希有效的 S3 语义产物 | `distill_pipeline.py` | S4、resume、局部重跑 |
| I-07 | 生产底壳/SVG/媒体不得残留未脱敏业务明细 | `distill_sanitize.py` | S4、S6、发布 |
| I-08 | Track B 仅作参考，禁止冒充 Track A 可编辑模板 | `distill_tracks.py` | `save-plan`、`compile-slide`、QA |
| I-09 | 色槽/预算/WCAG/BT.709/品牌元数据由同一校验器裁决 | `theme_validator.py::evaluate_theme_rules` | S5、`THEME_T2`、`freeze-contract`、QA |
| I-10 | `Tier 1 L1 > Tier 2 客户壳与有效主题 > Tier 3 Rulepack` | `contracts.py` | `save-plan`、`compile-slide`、Review |
| I-11 | 未确认、红灯、缺 Ack、资产漂移不可发布或消费 | `template_registry.py` | `confirm-template`、`init-run` |
| I-13 | 整包资产锁与运行快照摘要全程一致 | `template_assets.py` | `init-run`、`compile`、`build`、`review` |
| I-14 | 下游视觉与表达约束来自冻结契约与设计语言卡 | `contracts.py` | `workflow`、`compiler`、`review` |
| I-18 | 派生主题 0 扫源/0 重聚类、`tokens_hash`/`geometry_hash` 不变且确认前禁消费 | `theme_derivation.py` | `derive-theme`、`confirm-theme`、`freeze-contract`、`init-run`、QA |

## 3. Module Architecture & Boundaries
- **S3 (`distill_semantics.py`)**: 在 S4 前生成 `s3_semantic_spec.json`（含 `layout_usage_guide`、`design_language_card`、`cleaning_checklist` 与 `s3_sha256`）。
- **S4 (`distill_shell.py` + `distill_sanitize.py` + `distill_tracks.py`)**: A 轻清母版示例页并抽壳；B 留母版壳洗正文；C 提取公共 Logo/页眉/页脚重建母版壳；**三条路径均产出重开实测 `slide_count == 0` 的 `clean_template.pptx`**（示例页/参考页独立存放在 `representative_pages/`）。清洗替换文本/数字为 `[占位标签]`，剔除嵌入 Excel 工作簿、图表数值缓存、裁剪外像素、Notes、隐藏页、alt text 与孤儿关系，执行独立 `sweep_assets()` 零泄漏复扫；无法原生编辑页面显式标记 `track: B` 并产出脱敏参考 SVG。
- **S5 (`theme_validator.py` + `distill_trials.py`)**: 统一 9 色槽 + 受控品牌 RGB（Logo 锁定）、WCAG 2.2（正文 `>=4.5:1`、图形 `>=3.0:1`、BT.709 `>=12`）校验；每变体执行极简/正常/拥挤三档试写与渲染检查，溢出/遮挡/字号跌破底线阻断（`TRIAL_LAYOUT_FAILED` / `TRIAL_RENDER_FAILED`）。
- **S6 & 局部重跑 (`distill_preview.py` + `template_registry.py` + `attestation.py` + `distill_store.py`)**: 聚合 R/Y/G 门（红灯不可 Ack，黄灯逐项 `--ack`），生成生产候选 `preview_by_mode.pptx` 与 `template_health.png`（确认码仅印页眉）；`confirm-template` 校验 `--revision` 防并发覆盖（`REVISION_CONFLICT`）并原子切换生产指针；`--rerun-mode R-COLOR|R-SLIDE|R-TRACK|R-TABOO` 仅重跑受影响阶段并保护未点名资产摘要不变。
- **`THEME_T1~T3` 派生 (`theme_derivation.py`)**: 基于已确认生产骨架（`THEME_T1`）切新色系重涂与试跑（`THEME_T2`：0 扫源、0 重聚类、默认 0 模型，`tokens_hash`/`geometry_hash` 不可变，否则 `THEME_GEOMETRY_DRIFT`），待 `confirm-theme`（`THEME_T3`）人工确认后方可用于 `freeze-contract`/`init-run`（`THEME_NOT_CONFIRMED`）。
- **下游四层硬绑定 (`template_assets.py` + `contracts.py` + `workflow.py` + `compiler.py` + `review.py`)**:
  1. `init-run`: 校验整包 manifest 摘要，写运行快照（漂移报 `TEMPLATE_ASSET_DRIFT`）；
  2. `save-plan`: 强制每页引用目录合法 `expression_id` 与 `variant_id`（`INVALID_EXPRESSION_BINDING` / `SEMANTIC_BINDING_CONFLICT`），注入说明书与设计语言卡；
  3. `compile-slide` / `build-pptx`: 阻断 Track B 直接编译（`REFERENCE_ONLY_VARIANT`），以 `clean_template.pptx` 为底壳组装并校验母版/Logo/可编辑对象（`SHELL_BINDING_FAILED`）；
  4. `review --strict`: 核验 `design_language_card` 遵循与逐页 PNG 证据（`INVALID_REVIEW_REPORT`）。
