# Spec Delta

## MODIFIED Requirements

### Requirement: Full Expression Mode Deduplication, Representative Sub-Package Rendering & Analysis Preview
系统 SHALL 在 S2 对所有可见源页执行去重与表达方式归并（全量保留所有有效表达方式，严禁 `max_pages=6` 或 `max_pages=8` 全局截断）；归并聚类 MUST 对量化几何网格漂移具备容差：逐字重复（或归一化文本一致）且硬切分键（`role_position_key`、`primary_visual_carrier`、`chart_or_table_subtype`）相同的页面，即使 `geometry_signature` 因 ±1 量化格位移而不同也 MUST 归并为同一表达模式（禁止把仅位置微移的重复页拆分为不同模式），而角色互换页 MUST 保持独立（AC-34 不变量不破坏）；每类精选 3~5 个非重复变体（不足 3 个全量保留并记 **info 级** `VARIANT_SCARCITY` 提示——单变体模式在真实企业 deck 中属常态，MUST NOT 计入黄灯 ack 清单；禁止复制同一页凑数）；归并后仍存在锚点特征近同（硬切分键相同且几何软距离低于阈值）的**不同**模式对时 MUST 触发非阻断黄色告警 `NEAR_DUPLICATE_MODE_SPLIT`（提示人工复核是否漏并）；满足 `source_slide_count = hidden + excluded_visible + assigned_visible` 且跨组页成员互斥；在 S3-prep 仅对选中代表页构造最小依赖 OPC 子包（受控批次 `<= 8` 页）执行隔离渲染；并生成与精选变体数量严格一致的 `preview_by_mode.pptx`（1 变体 = 1 页，支持 40+ 变体无截断，产物 MUST 标注 `human_preview_only` 用途）及单张 `template_health.png`；M1 `--analysis-only` 产物 MUST 隔离在 `clients/<alias>/jobs/<job_id>/private/`，不可注册为生产模板或供下游消费，且支持分阶段检查点与 `--resume` 断点续跑。

#### Scenario: AC-45 百页 B/C 案例全量表达覆盖、零整稿渲染与无截断预览
- **WHEN** 对包含多空白布局自由画布、标题正文交换、同图不同载体、近似重复及单样本长尾表达的 116 页（或 40+ 变体）案例 `.pptx` 执行 `distill --entry case-deck --analysis-only`
- **THEN** `page_index.json` 按 `p:sldIdLst` 真实页序记录且不包含业务原文；整稿 `pptx_template_import.py` 与全稿源渲染调用次数均为 `0`；所有有效表达方式均进入 `s2_catalog.json`（`coverage_ratio == 1.0`），长尾表达保留并标记 info 级 `VARIANT_SCARCITY`；`preview_by_mode.pptx` 实测页数等于 `selected_variant_count` 且标注 `human_preview_only`，`template_health.png` 生成；所有产物隔离在客户私有任务目录，未写入生产注册表。

#### Scenario: AC-47M1 检查点崩溃恢复与源摘要变更保护
- **WHEN** 任务在 S2 完成后中断并以 `--resume <job_id>` 恢复，以及在源文件被替换后尝试 `--resume` 同一任务
- **THEN** 合法恢复跳过已完成且摘要有效的 S0/S1/S2 阶段并从 S3-prep 继续完成预览产出；源 SHA-256 变更时 MUST 以 `SOURCE_CHANGED` Fail-Closed 拒绝且零修改既有检查点。

#### Scenario: AC-58 网格位移重复页归并、告警语义修正与近同模式漏并探测
- **WHEN** 提交含 4 张逐字重复、仅页码与元素位置微移（>20pt 但硬切分键相同）的 AGENDA 页与角色互换页对的源稿执行 S2 归并，并构造变体数 <3 的模式与锚点特征近同的相邻模式对
- **THEN** 4 张重复页归并为同一表达模式（模式计数较修正前下降且 `coverage_ratio == 1.0` 不变），角色互换页保持独立模式；`VARIANT_SCARCITY` 以 info 级出现且不在黄灯 `required_ack_codes` 中；近同模式对触发黄色 `NEAR_DUPLICATE_MODE_SPLIT`；`--resume` 与既有检查点行为不破坏。

## ADDED Requirements

### Requirement: Editability-Based Track Assignment
系统 SHALL 以「形状可编辑性 + 结构可抽象性」而非连接线/组数量判定 Track A/B：Track B MUST 仅保留真不可编辑载体（栅格化图片承载、`3d_chart`、`smartart`、`uneditable_vector`）；connector 密集或含 group 的原生 DrawingML 图示（流程图、用户旅程、拓扑）在形状级可编辑性验证通过时 SHALL 判为 Track A 候选；`track_manifest.json` MUST 为每个变体记录 `classification_reason`（判据命中明细），Track B 冒充可编辑资产的既有禁令与 `REFERENCE_ONLY_VARIANT` 编译阻断保持不变。

#### Scenario: AC-59 原生流程图升 Track A 与真不可编辑载体仍留 B
- **WHEN** 对含 connector 密集原生旅程图页（既有判据下为 B）、group 组合原生流程页与含 `smartart`/栅格化图片/3D 图表的页执行 Track 判定
- **THEN** 原生 DrawingML 图示页判为 Track A 且 `classification_reason` 记录可编辑性验证通过；`smartart`/图片/3D 页仍判 B 且 `classification_reason` 指明命中载体；对判 B 变体调用 `compile-slide` 仍返回 `REFERENCE_ONLY_VARIANT`。

### Requirement: Preview/Delivery Separation & Mode Review Manifest
系统 SHALL 分离蒸馏产物的两种用途：`preview_by_mode.pptx` 定位为人工审阅预览（渲染贴图，`human_preview_only`），交付路径 MUST 另行产出机器可读 `mode_review_manifest.json`——逐模式列出变体源页号、渲染 PNG 路径、Track 判定与 `classification_reason`、几何家族 id，构成「逐 mode 人工看图复核清单」；`confirm-template` 前的审阅流程 SHALL 消费该清单（聚类结果仅作缩小范围，人工复核结论经确认门固化），manifest MUST NOT 包含业务原文与绝对路径（沿用脱敏约束）。

#### Scenario: AC-60 mode 复核清单产出与预览用途标注
- **WHEN** 完成合法 case-deck 蒸馏并检查产物，随后以清单中某 Track A 模式页为源构建版式
- **THEN** `mode_review_manifest.json` 逐模式含变体页号/PNG 路径/Track 判定/`classification_reason` 且无业务原文与绝对路径；`preview_by_mode.pptx` 元数据标注 `human_preview_only`；manifest 所列 Track A 源页可被下游正常消费。

### Requirement: Actionable Entry Routing Guidance
系统 SHALL 在入口预算拒绝错误中给出可行路由：`standard` 入口因 `slide_count > 20` 拒绝时，若源稿满足 `case-deck` 预算（页数 >20 且 ≤128 MiB 等），错误 `details` MUST 携带 `suggested_entry: "case-deck"` 与可直接执行的命令提示；两入口均不可行时 MUST 明示各项超限维度（禁止只报一半让使用者原地打转）；错误码与零副作用语义保持既有 `SOURCE_BUDGET_EXCEEDED` / `SOURCE_ENTRY_MISMATCH` 契约不变。

#### Scenario: AC-61 21 页超预算报错给出 case-deck 路由与不可行明示
- **WHEN** 分别以 `standard` 入口提交 21 页合法源稿、提交 130 MiB 的 21 页源稿，以及以 `case-deck` 入口提交 20 页源稿
- **THEN** 第一种返回 `SOURCE_BUDGET_EXCEEDED` 且 `details.suggested_entry == "case-deck"` 附命令提示；第二种明示尺寸与入口双双不可行的具体维度；第三种保持既有 `SOURCE_ENTRY_MISMATCH` 行为；全部拒绝零副作用。
