# Design: V6 Case-Deck Distillation, Triage & Representative Preview (M1)

## 1. Threat Model & Blast Radius
- **Tier**: `T1 单人本机受信任环境` / `T2 内网可信宿主代办`。输入 `.pptx` 不可信；宿主完成调用方鉴权后传 `alias`，引擎按 `clients/<alias>` 强制隔离。
- **Blast Radius**: 行为变化仅限 V6 `--entry case-deck` / `--analysis-only` 路径；V5 共用代码（`distill.py`、`distill_geometry.py`、`template_health.py`、`cli.py`）须受 `AC-34`、`corp-default` allowlist 与 `AC-43` 全量回归保护。`third_party/ppt-master` 只读零修改。
- **M1 Non-Production Guard & Forward Compatibility**: M1 产物落盘于 `clients/<alias>/jobs/<job_id>/private/analysis/`（`analysis_only: true`），严禁写入 `template_registry.yaml` 或被 `confirm-template` / `freeze-contract` / `init-run` 消费；`job-status` 与 `s2_catalog.json` 为后续 M2 多模板/多色系/规则包绑定及 V2 `dsh.client` UI 进度展示预留稳定结构化字段。

## 2. Invariants & SSOT Ownership
| ID | 不变量 | 唯一权威 (SSOT) | 消费点 |
|---|---|---|---|
| I-01 | 路径/ZIP/XML/外链/宏安全先于任何下游解析 | `security.py` | S0、`distill_index`、`distill_render` |
| I-02 | `standard` 与 `case-deck` 预算互不回退/自动切换 | `distill_geometry.py::SourceBudgetPolicy` | S0、`cli.py` |
| I-03 | 客户任务/源/检查点严格按 `clients/<alias>` + `job_id` 作用域隔离 | `runtime_paths.py` | `distill_store`、CLI |
| I-04 | 每可见源页有唯一表达归属或显式排除原因 | `distill_catalog.py` | S2、S3-prep、`distill_preview` |
| I-05 | 有效表达方式全量入库，禁 6~8 页全局截断 | `distill_catalog.py` | S2、S6、预览 |
| I-12 | `review_token` 严禁出现在 CLI/插件 JSON | `attestation.py::strip_review_tokens` | CLI、插件响应 |
| I-16 | 失败或中断时既有生产模板、源 `.pptx` 与既有检查点字节不变 | `distill_store.py` | 全写事务 |
| I-17 | `analysis_only` 产物不可入生产注册表或跳过确认门 | `template_registry.py` | `confirm-template`、`init-run` |

## 3. Module Architecture & Boundaries
- `distill_schemas.py`: 集中校验 `s0_preflight.json`、`s1_triage.json`、`page_index.json`、`s2_catalog.json`、`distill_report.json`（禁用 `NaN`/`Inf`）。
- `distill_store.py`: 同卷 `.staging/` 原子提交、跨平台文件锁（`fcntl` / `msvcrt` 回退）、`job.json` 状态机与 `resume_job()`。**恢复确定性规则**：(a) 阶段产物缺失或 `stage_sha256` 不匹配 -> 从首个失效阶段续跑；(b) `job.json` 或检查点 JSON 损坏/Schema 非法 -> Fail-Closed `CHECKPOINT_CORRUPT`；(c) `source_sha256` 变更 -> Fail-Closed `SOURCE_CHANGED`，既有检查点零修改。
- `distill_index.py`: S0 双入口预检 + S1 流式解析 `presentation.xml` `p:sldIdLst` 顺序，采集逻辑 `1920x1080` 与原始 EMU 几何、对象与风险标记（禁存业务原文/原图/绝对路径）。**`TRIAGE_V1_POLICY` 唯一定义**：`P = 含有效标题/正文占位符绑定的可见页占比`、`L = 含有效内容布局且母版关系可解析的可见页占比`、`F = 无有效正文占位符且主要靠独立绘图表达的可见页占比`；仅 `standard` 且 `P>=0.70, L>=0.80, F<=0.30` 走 Path A；`F>=0.70` 或 `L<0.30` 走 Path C；其余走 Path B（`case-deck` 强制不进 Path A）。
- `distill_catalog.py`: S2 四级身份（`layout_instance_id` / `geometry_family_id` / `expression_id` / `variant_id`）；复用 `distill_geometry` 角色-位置签名，对自由画布补充主载体/拓扑/图表子类型/阅读顺序距离归并；每组精选 3~5 变体（不足保留并标 `VARIANT_SCARCITY`，禁复制填数）。
- `distill_render.py`: S3-prep 按 `p:sldIdLst` 抽取选定 `page_id` 构造最小依赖 OPC 子包（移除未选页/隐藏页/Notes，重算 `[Content_Types].xml` 与 `.rels`，批次 `<=8` 页），隔离 LibreOffice profile 渲染到 `private/source_renders/`；B/C 绝不调用 `pptx_template_import.py` 或传入完整源稿。
- `distill_preview.py` + `template_health.py`: V6 下 `template_health.py` 只消费已渲染 PNG 与结构化报告；`distill_preview.py` 生成 `preview_by_mode.pptx`（1 变体 = 1 页，40+ 变体无截断）与单张 `template_health.png`。
- `distill_pipeline.py`: 编排 `S0 -> S1 -> S2 -> S3_PREP -> PREVIEW`，对接 `cli.py` 新增 `distill --entry case-deck --analysis-only`、`--resume <job_id> --alias <alias>`、`job-status --alias <alias> --job-id <id>`（M1 中 `case-deck` 缺 `--analysis-only` 或 `resume` 篡改 entry/mode 均 Fail-Closed 拒绝）。
