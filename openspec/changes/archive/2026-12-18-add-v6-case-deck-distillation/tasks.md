# Tasks: V6 Case-Deck Distillation, Triage & Representative Preview (M1)

**Impact Categories**: `template-distillation`, `case-deck-routing`, `checkpoint-recovery`

## Adversarial & Boundary Test Matrix (Solidified for Audit & Blind Review)
1. **[单测 + 契约] 双入口精确边界与安全零副作用（AC-44）**：`standard` 20/21 页、4/5 母版、64/65 布局、128 MiB / 128 MiB+1；`case-deck` 20 页（`SOURCE_ENTRY_MISMATCH`）/ 21 页 / 116 页；4:3 非法比例、XXE、被篡改 vendor（`VENDOR_INTEGRITY_FAILED`）、宏/外链/重复 ZIP 成员。**断言**：0 vendor 导入、0 渲染、源文件 SHA/`clients/`/`.staging/`/`template_registry.yaml` 字节零修改。
2. **[契约 + 真实 PPTX E2E] B/C 零整稿导入/渲染与代表子包批控（AC-45）**：Spy 拦截所有 importer/renderer 实参，断言 `full_source_import_count == 0`、`full_source_render_count == 0`；代表页 **1 / 8 / 9 页** 均按每批 `<= 8` 页拆包，子包精确包含选定 `page_id` 且无未选页/隐藏页/Notes。
3. **[单测 + 契约] 自由画布分诊、`triage-v1` 阈值与角色互换保留（AC-45）**：`P/L/F` 临界值（0.70/0.80/0.30）、多空白布局不坍缩、标题正文交换保持独立、全隐藏/全排除/零可见页守恒（`source_slide_count = hidden + excluded_visible + assigned_visible`）、单样本长尾触发 `VARIANT_SCARCITY` 且不复制填数。
4. **[真实 PPTX E2E] 全量覆盖、隐私脱敏与 40+ 变体无截断预览（AC-45）**：构造 116 页案例与 >40 个精选变体，`coverage_ratio == 1.0`、跨组互斥、`preview_by_mode.pptx` 实测页数 `== selected_variant_count`、`template_health.png` 生成；`page_index.json` 无业务原文、原图或绝对路径。
5. **[契约 + 故障注入] 检查点恢复、损坏与源变更（AC-47M1）**：S2 后中断 `--resume` 跳过已完成阶段；`job.json`/检查点损坏报 `CHECKPOINT_CORRUPT`；源 SHA-256 变更报 `SOURCE_CHANGED` 且既有检查点零修改；`resume` 篡改 entry/mode 拒绝。
6. **[契约 + 回归] 跨客户作用域隔离、非生产保护与 V5 回归（AC-34/AC-43）**：客户 B 以相同 `job_id` 对客户 A 执行 `resume`/`job-status` 或软链穿越均 Fail-Closed 且双方零修改；`case-deck` 缺 `--analysis-only` 拒绝；`confirm-template`/`init-run` 消费分析产物拒绝；V5 默认 API/CLI 含 `layout_instances` 与 `visual_references` 及 `corp-default` 全量通过；CLI/插件 JSON 零 `review_token`。

## Implementation Steps
- [x] **T1.1 契约与预算策略**：在 `distill_geometry.py` 冻结 `SourceBudgetPolicy`（`standard` vs `case-deck`），在 `errors.py`、`attestation.py` 与 `runtime_paths.py` 增加 V6 错误码、`strip_review_tokens` 与 `clients/<alias>/jobs/<job_id>/` 隔离路径及跨平台锁。
- [x] **T1.2 检查点存储与 Schema**：新增 `distill_schemas.py` 与 `distill_store.py`，实现同卷原子提交、阶段校验、`job.json` 状态机与 `resume_job()`（严格区分缺失/摘要失效续跑、元数据损坏与 `SOURCE_CHANGED`）。
- [x] **T1.3 轻量索引与 A/B/C 分诊**：新增 `distill_index.py`，实现 S0 预检、按 `p:sldIdLst` 顺序流式提取脱敏 `page_index.json` 与 `TRIAGE_V1_POLICY`（A/B/C）分诊。
- [x] **T1.4 全量表达目录与覆盖门**：新增 `distill_catalog.py`，实现四级身份归并、自由画布特征距离分类、3~5 变体多样性精选与覆盖率守恒校验。
- [x] **T1.5 代表页最小子包渲染**：新增 `distill_render.py`，抽取选中页构造最小依赖 OPC 子包（批次 `<=8` 页）并调用隔离 LibreOffice 渲染；改造 `template_health.py` V6 模式仅消费已渲染 PNG。
- [x] **T1.6 预览生成、流水线与 CLI**：新增 `distill_preview.py` 与 `distill_pipeline.py`，产出 `preview_by_mode.pptx` 与 `template_health.png`，并在 `cli.py` 接入 `distill --entry case-deck --analysis-only`、`--resume` 与 `job-status`。
- [x] **T1.7 真实百页样本测试与 Stage 1 快速门**：编写 `tests/test_v6_m1_distill.py` 覆盖矩阵 1~6（含真实构造 116 页案例 PPTX E2E），并跑通 V5/V6 定向单测与 `openspec validate --all --strict`。
