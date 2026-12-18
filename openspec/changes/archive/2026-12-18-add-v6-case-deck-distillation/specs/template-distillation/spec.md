# template-distillation Specification (Delta: V6 M1 Case-Deck Distillation)

## MODIFIED Requirements

### Requirement: 0-Token Deterministic Distillation Fidelity
系统 SHALL 在默认 `standard` 入口继续执行 V5 输入预算校验（`<= 128 MiB`、`<= 20` 页、`<= 4` master、`<= 64` layouts），通过纯确定性 0-Token 算法生成跨母版 `geometry_families`（保留 `layout_instances`）、OOXML 真实用色与 WCAG 对比度统计、字体降级清单、最多 6 页代表页 SVG（并绑定入 `visual_references`）与单张 `template_health.png`；同时 SHALL 提供显式 `--entry case-deck` 通道支持 `> 20` 页且 `<= 128 MiB`（`134,217,728` 字节）的百页案例与自由画布 `.pptx`，两个入口的业务页数预算 MUST NOT 互相回退或隐式切换，且 V6 通道的 `template_health.py` MUST ONLY 消费已渲染代表页 PNG 与结构化报告而禁止整稿渲染源文件。

#### Scenario: AC-34 超预算输入零副作用拦截与跨母版几何去重/用色字体测量
- **WHEN** 向默认 `standard` 入口提交超过 128 MiB、20 页、4 个 master 或 64 个 layout 的 PPTX，以及包含多母版相同/角色互换版式与真实主题色/非主题色/降级字体的合法模板
- **THEN** 超限输入在调用上游前以 `SOURCE_BUDGET_EXCEEDED` 零副作用拒绝；合法模板精确产出不含 `master_index` 的 `geometry_families`（角色互换保持独立）、`observed_colors`、`font_downgrades`、`representative_pages`（`<= 6` 含 `representative_svg`）及 `template_health.png`。

#### Scenario: AC-39 `clean_template` 实测页数与三指标分离
- **WHEN** 对合法模板完成蒸馏并检查 `distill_report.json`
- **THEN** 报告明确分离 `source_slide_count`、`clean_template_slide_count`（重开 `clean_template.pptx` 实测 `0` 页纯净母版壳）与 `layout_instance_count`，不再以源文件页数冒充可用样例页数。

## ADDED Requirements

### Requirement: V6 Dual-Entry Preflight & Lightweight XML Triage
系统 SHALL 在 S0 执行安全校验（`security.validate_pptx_archive()`、16:9 比例、`verify_vendor_integrity()`）并按 `standard` vs `case-deck` 实施互斥入口路由（`<= 20` 页传入 `case-deck` 返回 `SOURCE_ENTRY_MISMATCH`；`> 128 MiB` 或宏/XXE/重复 ZIP 成员零副作用拒绝）；在 S1 对通过预检的案例/混合稿按 `presentation.xml` `p:sldIdLst` 真实页序流式生成脱敏 `page_index.json`（禁止保存业务原文、原图或绝对路径），并依据可复现 `P/L/F` 指标执行 A/B/C 三路分诊；Path B 与 Path C（及所有 `case-deck` 任务）MUST NOT 调用整稿 `pptx_template_import.py` 或向渲染器传入完整源 `.pptx`。

#### Scenario: AC-44 双入口边界裁决与安全零副作用拒收
- **WHEN** 分别提交 `standard` 20 页（放行）/ 21 页（拒绝）、4/5 母版、64/65 布局、恰好 128 MiB（放行）/ 128 MiB+1（拒绝），以及 `case-deck` 20 页（拒绝 `SOURCE_ENTRY_MISMATCH`）/ 21 页 / 116 页、含宏或重复 ZIP 成员或外链关系的 `.pptx`
- **THEN** 边界裁决严格按入口策略执行；所有拒绝情形在调用 vendor 导入与渲染器前 Fail-Closed 终止，零候选目录与 `template_registry.yaml` 写入。

### Requirement: Full Expression Mode Deduplication, Representative Sub-Package Rendering & Analysis Preview
系统 SHALL 在 S2 对所有可见源页执行去重与表达方式归并（全量保留所有有效表达方式，严禁 `max_pages=6` 或 `max_pages=8` 全局截断），每类精选 3~5 个非重复变体（不足 3 个全量保留并触发非阻断黄色告警 `VARIANT_SCARCITY`，禁止复制同一页凑数），满足 `source_slide_count = hidden + excluded_visible + assigned_visible` 且跨组页成员互斥；在 S3-prep 仅对选中代表页构造最小依赖 OPC 子包（受控批次 `<= 8` 页）执行隔离渲染；并生成与精选变体数量严格一致的 `preview_by_mode.pptx`（1 变体 = 1 页，支持 40+ 变体无截断）及单张 `template_health.png`；M1 `--analysis-only` 产物 MUST 隔离在 `clients/<alias>/jobs/<job_id>/private/`，不可注册为生产模板或供下游消费，且支持分阶段检查点与 `--resume` 断点续跑。

#### Scenario: AC-45 百页 B/C 案例全量表达覆盖、零整稿渲染与无截断预览
- **WHEN** 对包含多空白布局自由画布、标题正文交换、同图不同载体、近似重复及单样本长尾表达的 116 页（或 40+ 变体）案例 `.pptx` 执行 `distill --entry case-deck --analysis-only`
- **THEN** `page_index.json` 按 `p:sldIdLst` 真实页序记录且不包含业务原文；整稿 `pptx_template_import.py` 与全稿源渲染调用次数均为 `0`；所有有效表达方式均进入 `s2_catalog.json`（`coverage_ratio == 1.0`），长尾表达保留并标记 `VARIANT_SCARCITY`；`preview_by_mode.pptx` 实测页数等于 `selected_variant_count` 且 `template_health.png` 生成；所有产物隔离在客户私有任务目录，未写入生产注册表。

#### Scenario: AC-47M1 检查点崩溃恢复与源摘要变更保护
- **WHEN** 任务在 S2 完成后中断并以 `--resume <job_id>` 恢复，以及在源文件被替换后尝试 `--resume` 同一任务
- **THEN** 合法恢复跳过已完成且摘要有效的 S0/S1/S2 阶段并从 S3-prep 继续完成预览产出；源 SHA-256 变更时 MUST 以 `SOURCE_CHANGED` Fail-Closed 拒绝且零修改既有检查点。
