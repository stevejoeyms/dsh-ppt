# Tasks: V6 Governed Template Cleaning, Multi-Theme & 4-Layer Binding (M2)

**Impact Categories**: `template-distillation`, `qa-and-patch-engine`

## Adversarial & Boundary Test Matrix (Solidified for Audit & Blind Review)
1. **[真实 PPTX E2E] S3 先于 S4、零页底壳与全链路零泄漏扫雷（AC-46）**：在文本、图表数值缓存、隐藏 Excel 工作表、公式、裁剪外像素、Notes、隐藏页、alt text、孤儿关系与 SVG 中植入独立 canary，验证 Path A/B/C 清洗后 `clean_template.pptx` 重开实测 0 页且递归解包 canary 为 0；人为保留任一 canary 触发 `SANITIZATION_FAILED` 且 Track B 不可豁免。
2. **[契约 + 故障注入] S6 R/Y/G 门、并发版本晋升、跨客户隔离与局部重跑（AC-47）**：红灯不可 Ack、缺 `--ack` 拒绝、旧 `review_token` 拒绝、未确认候选禁止直接晋升/消费、跨 `alias` 读写/晋升/资产消费越权零副作用拒绝、并发晋升报 `REVISION_CONFLICT`、失败 `--force` 完整回滚（生产指针与旧版本摘要不变）；`R-COLOR / R-SLIDE / R-TRACK / R-TABOO` 局部重跑仅改声明依赖且未点名资产摘要不变；CLI/插件 JSON 零确认码。
3. **[单测 + 真实 PPTX E2E] 对比度精确边界、三档试写与 `THEME_T1~T3` 零重扫派生（AC-48）**：正文 `4.499`/`4.5`、图形 `2.999`/`3.0`、BT.709 `11.99`/`12`、NaN、伪布尔、未授权 RGB、拥挤档溢出、派生底壳几何漂移均阻断；合法派生 0 扫源、0 重聚类、默认 0 模型，`tokens_hash`/`geometry_hash` 不变、基础几何文件（`clean_template.pptx`/`tokens.json`/`layout_catalog.yaml`）字节不变、`effective_theme_hash` 变化，未确认派生拒绝用于生成。
4. **[契约 + 真实生成 E2E] 下游四层硬绑定正反例闭环（AC-49）**：篡改整包资产报 `TEMPLATE_ASSET_DRIFT`；非法/越组 `expression_id`/`variant_id` 报 `INVALID_EXPRESSION_BINDING`；覆盖受控语义报 `SEMANTIC_BINDING_CONFLICT`；Track B 直编报 `REFERENCE_ONLY_VARIANT`；未继承底壳报 `SHELL_BINDING_FAILED`；陈旧盲审卡报 `INVALID_REVIEW_REPORT`；正例全链路产出具备匹配布局、可编辑母版、Logo、图表与逐页 PNG 渲染证据的 PPTX。
5. **[回归] V5 兼容性与 vendor 只读保护**：V5 `AC-01..AC-43` 与 `corp-default` 全量通过，`third_party/ppt-master` 字节零修改。

## Implementation Steps
- [x] **T2.1 S3 确定性语义与契约冻结**：新增 `distill_semantics.py`，完善 `distill_schemas.py` 支持 `s3_semantic_spec`、`s4_cleaning`、`s5_theme_check`、`s6_review`、`track_manifest` 与 `theme_derivation` 校验，冻结 S4 对 S3 提交哈希的强依赖。
- [x] **T2.2 S4 模板清洗、零页底壳与双轨**：新增 `distill_shell.py`、`distill_sanitize.py`、`distill_tracks.py`，实现 A/B/C 零页底壳重建、全链路隐藏数据/裁剪图/Notes/canary 剥离、独立 `sweep_assets()` 复扫及 Track A/B 可编辑性证明。
- [x] **T2.3 S5 统一主题校验与三档试写**：重构 `theme_validator.py::evaluate_theme_rules()` 为唯一权威，新增 `distill_trials.py` 实现 9 色槽+品牌 RGB 锁+WCAG 2.2+极简/正常/拥挤三档试写与渲染布局检查。
- [x] **T2.4 S6 候选晋升、局部重跑与 T1~T3 派生**：扩展 `template_registry.py`、`attestation.py`、`distill_store.py`、`distill_preview.py` 与 `distill_pipeline.py` 支持版本化晋升、R/Y/G 门与 4 种局部重跑；新增 `theme_derivation.py` 与 CLI `derive-theme`/`confirm-theme`。
- [x] **T2.5 下游四层硬绑定**：新增 `template_assets.py`，扩展 `contracts.py`、`workflow.py`、`compiler.py`、`review.py` 与 `cli.py` 打通 `init-run -> save-plan -> compile-slide/build-pptx -> review --strict` 四层绑定。
- [x] **T2.6 M2 测试与真实生成 E2E**：编写 `tests/test_v6_m2_governance.py` 与 `tests/test_v6_m2_e2e_binding.py` 覆盖矩阵 1~5，跑通 Stage 1 快速门与 `openspec validate --all --strict`。
