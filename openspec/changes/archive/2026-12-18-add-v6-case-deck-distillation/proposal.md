# Change: V6 Case-Deck Distillation, Lightweight Triage & Representative Preview (M1)

**Threat Model & Trust Boundary**: `T1 单人本机受信任环境` / `T2 内网可信宿主代办`（输入 `.pptx` 视为不可信载荷，须在 `security.py` 完成路径/ZIP/XML/宏/外链校验；宿主负责调用方与 `alias` 绑定，引擎按 `clients/<alias>` 强制目录与 `job_id` 作用域隔离，拒绝跨客户引用与路径穿越）。
**Observable Outcome**: 在完整保留 V5 标准入口（`<=20` 页、`<=4` 母版、`<=64` 布局、`<=128 MiB`、`AC-34`）的前提下，新增显式 `--entry case-deck` 通道以消化 100+ 页案例/自由画布 `.pptx`；实现 S0 双入口预检、S1 轻量 XML 页索引与 A/B/C 三路分诊（B/C 禁止全稿导入或全稿渲染）、S2 全量表达方式去重归类（不设 6~8 页上限，每类精选 3~5 变体）、S3-prep 仅对代表页构造最小依赖子包渲染、`distill_store` 分阶段落盘与断点续跑，以及真实可审阅的 `analysis_only` 产物 `preview_by_mode.pptx` 与单张 `template_health.png`。
**Out of Scope (Deferred to M2/M3)**: S3/S4 完整语义清洗与零页底壳重建、Track A/B 生产发布、S5 换肤三档试写、T1~T3 主题派生、下游 `ppt-master` 四层绑定（M2），以及 S2/S3/S5 可选大模型裁判/视觉初审节点（M3）。

## Why
当前 V5 `distill_template()` 仅支持 `<=20` 页标准模板，对自由画布/混合稿（Path B/C）缺少页级 XML 索引与表达方式分组，且 `template_health.py` 直接传入完整 `src_path` 触发整稿 LibreOffice 渲染，无法安全处理 100+ 页大案例稿。

## What Changes
- **S0 双入口与客户端隔离**：保留 V5 默认 `standard` 入口与 `AC-34` 硬预算，新增显式 `case-deck` 入口（`>20` 页、`<=128 MiB`）与 `clients/<alias>/jobs/<job_id>/` 隔离存储。
- **S1 轻量 XML 索引与 A/B/C 分诊**：新增 `distill_index.py` 按 `presentation.xml` 真实页序流式采集 `page_index.json`（不存业务原文/原图），按可复现 `P/L/F` 指标路由 `Path A / B / C`，B/C 强制 `full_import_allowed=false` 与 `full_source_render_allowed=false`。
- **S2 全量表达目录与覆盖门**：新增 `distill_catalog.py` 跨母版/自由画布全量去重归并表达方式（无全局 6~8 页截断），每类精选 3~5 个非重复变体，满足成员互斥与全覆盖守恒。
- **S3-prep 代表页子包受控渲染与真实内部预览**：新增 `distill_render.py` 仅抽选代表页构造最小依赖 OPC 子包（受控批次 `<=8` 页）渲染 PNG；`template_health.py` 在 V6 下仅消费已渲染 PNG 与结构化报告；新增 `distill_preview.py` 生成 `preview_by_mode.pptx`（1 变体 = 1 页）与 `template_health.png`（标记 `analysis_only`，不入生产注册表）。
- **检查点与断点续跑**：新增 `distill_store.py` 与 `distill_schemas.py` 实现阶段检查点原子提交、`--resume <job_id>` 续跑及 CLI `--analysis-only` / `job-status`。

## Impact
- Affected specs: `template-distillation`
- Affected code: `ppt_expert_engine/{distill_store,distill_schemas,distill_index,distill_catalog,distill_render,distill_preview,distill_pipeline}.py`（新增）、`ppt_expert_engine/{distill,distill_geometry,template_health,runtime_paths,security,cli,errors}.py`（增量扩展）；`third_party/ppt-master` 零修改。
