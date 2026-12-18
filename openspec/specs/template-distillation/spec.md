# template-distillation Specification

## Purpose
定义公司 `.pptx` 模板显式别名注册表、安全路径与宏格式拦截，以及基于 `ppt-master` 的 6 步离线模板蒸馏与双正交认证锚点规范。

## Requirements

### Requirement: Explicit Template Alias Registry & Path/Format Containment
系统 SHALL 通过 `templates/template_registry.yaml` 管理可用模板别名，MUST 禁止模糊猜测，在所有入口执行路径 containment、宏格式拦截及 OPC `.rels` 与 ZIP 成员安全筛查（禁止 `TargetMode="External"`、包外相对路径与重复 ZIP 成员），并在 `list-assets` 与 `freeze-contract` 时校验已注册资产哈希一致性。

#### Scenario: AC-05 未注册别名、路径穿越、越界软链与 `.pptm` 宏拒绝
- **WHEN** 请求未注册别名、包含 `..` 或指向工作区/资产根外软链的路径，或传入 `.pptm` / 含 `vbaProject.bin` 的宏文件
- **THEN** 系统 MUST 返回 `UNKNOWN_TEMPLATE_ALIAS`、`INVALID_PATH` 或 `UNSUPPORTED_MACRO_FORMAT`，立即中止且零副作用；`list-assets` 仅返回已注册合法模板及 `anchor_a_svg` 预览引用。

#### Scenario: Reject PPTX with external OOXML relationship
- **WHEN** an input `.pptx` contains a `.rels` entry with `TargetMode="External"` or duplicate ZIP member names
- **THEN** `validate_pptx_archive()` fails with `INVALID_PPTX_ARCHIVE` before `python-pptx` or vendor scripts open it.

### Requirement: 6-Step Offline Template Distillation Pipeline
系统 SHALL 提供 `distill <source.pptx> --alias <alias>` 离线流水线：预检 `attribution_guard.py` 与 16:9 比例，调用 `pptx_template_import.py` 生成原生工作区（`clean_template.pptx`、`layout_catalog.yaml`、`design_spec.md`、`spec_lock.md`、`native_theme.json`）与去方格化正交锚点；`compiler.py` 消费真实 `design_spec.md` + `spec_lock.md` 并支持 `structured` 真母版编译（客户母版/Logo/页眉页脚可编辑）与显式 `flat` 回退。

#### Scenario: AC-06 标准公司模板成功蒸馏与 `ppt-master` 自检
- **WHEN** 对合法 `.pptx` 模板运行 `distill`
- **THEN** 生成完整目录 `templates/<alias>/`；`tokens.json` 含坐标锁、安全字体栈与无本机绝对路径的规范 `tokens_hash`；`svg_quality_checker.py --template-mode` 与 `lint_pre_svgs` 对 `anchors/` 校验通过；`template_registry.yaml` 原子注册该别名与资产摘要。

#### Scenario: AC-07 百页大模板去重与 Pattern 映射
- **WHEN** 对包含大量重复/装饰性版式的多布局 `.pptx` 运行 `distill`
- **THEN** `layout_catalog.yaml` 按 `(master, role, idx, quantized_bbox)` 去重归类并保留几何边界框，将主力版式映射到 16 个核心 Patterns，标记 `tier: core | long_tail`。

#### Scenario: AC-08 损坏文件、XML/XXE 攻击、篡改依赖与 `--force` 事务回滚
- **WHEN** 传入损坏 `.pptx`、含 `<!ENTITY>`/外部引用的恶意 XML、被篡改的 `ppt-master`（`attribution_guard.py` 非零退出），或对已有别名使用 `--force` 配合损坏源执行 `distill`
- **THEN** 系统 MUST Fail-Closed 报错（`DISTILL_FAILED` / `VENDOR_INTEGRITY_FAILED` / `TEMPLATE_EXISTS`），清理 `.staging/`，并在 `--force` 失败时事务性回滚，保证源 `.pptx`、既有 `templates/<alias>/` 及 `template_registry.yaml` 字节完全不变。

#### Scenario: Reject non-16:9 template and preserve role-to-position dedup
- **WHEN** a 4:3 `.pptx` is passed to `distill`
- **THEN** distillation fails with `UNSUPPORTED_ASPECT_RATIO` rather than emitting fabricated 16:9 geometry
- **AND** two layouts that swap title and body positions remain distinct in `layout_catalog.yaml`.

#### Scenario: AC-30 原生模板导入、真实 spec_lock 消费与 structured 真母版编译
- **WHEN** 对合法带母版布局与 Logo 的 `.pptx` 执行 `distill` → `freeze-contract` → `init-run` → `save-plan` → `confirm-plan` → `compile-slide` → `build-pptx`（以及向 `distill` 提交含 `vbaProject.bin` 宏的恶意 `.pptx`）
- **THEN** 合法模板生成原生工作区且 `build-pptx` 在 `structured` 模式下保留母版结构与可编辑对象并产出 `build_manifest.json`（含 `pptx_structure_mode: "structured"`）；恶意 `.pptx` MUST 以 `UNSUPPORTED_MACRO_FORMAT` Fail-Closed 拒绝且原子回滚、零污染 `template_registry.yaml`。

### Requirement: 0-Token Deterministic Distillation Fidelity
系统 SHALL 在默认 `standard` 入口继续执行 V5 输入预算校验（`<= 128 MiB`、`<= 20` 页、`<= 4` master、`<= 64` layouts），通过纯确定性 0-Token 算法生成跨母版 `geometry_families`（保留 `layout_instances`）、OOXML 真实用色与 WCAG 对比度统计、字体降级清单、最多 6 页代表页 SVG（并绑定入 `visual_references`）与单张 `template_health.png`；同时 SHALL 提供显式 `--entry case-deck` 通道支持 `> 20` 页且 `<= 128 MiB`（`134,217,728` 字节）的百页案例与自由画布 `.pptx`，两个入口的业务页数预算 MUST NOT 互相回退或隐式切换，且 V6 通道的 `template_health.py` MUST ONLY 消费已渲染代表页 PNG 与结构化报告而禁止整稿渲染源文件。

#### Scenario: AC-34 超预算输入零副作用拦截与跨母版几何去重/用色字体测量
- **WHEN** 向默认 `standard` 入口提交超过 128 MiB、20 页、4 个 master 或 64 个 layout 的 PPTX，以及包含多母版相同/角色互换版式与真实主题色/非主题色/降级字体的合法模板
- **THEN** 超限输入在调用上游前以 `SOURCE_BUDGET_EXCEEDED` 零副作用拒绝；合法模板精确产出不含 `master_index` 的 `geometry_families`（角色互换保持独立）、`observed_colors`、`font_downgrades`、`representative_pages`（`<= 6` 含 `representative_svg`）及 `template_health.png`。

#### Scenario: AC-39 `clean_template` 实测页数与三指标分离
- **WHEN** 对合法模板完成蒸馏并检查 `distill_report.json`
- **THEN** 报告明确分离 `source_slide_count`、`clean_template_slide_count`（重开 `clean_template.pptx` 实测 `0` 页纯净母版壳）与 `layout_instance_count`，不再以源文件页数冒充可用样例页数。

### Requirement: Unified Human Template Attestation & Legacy Allowlist
新蒸馏模板 SHALL 处于 `review_pending`（`selectable: false`），工具返回 JSON MUST NOT 回传确认 `review_token`；经 `confirm-template`（要求 `thumbnails_rendered > 0` 且覆盖所有警告 `--ack`）写入 `template_review.json` 晋升 `production_ready` 后方可用于 `freeze-contract`/`init-run`，支持 `reject-template` 置为 `rejected`；`legacy_v4` 仅对显式内置 allowlist 开放。

#### Scenario: AC-35 模板确认门、警告 Ack、`--force` 回滚与 `legacy_v4` Allowlist
- **WHEN** 对未确认模板执行 `init-run`/`freeze-contract`、对有警告模板未传 `--ack` 执行 `confirm-template`、执行 `reject-template`、传入有效 token 与 `--ack` 确认后 `init-run`、执行失败的 `distill --force`，以及使用 `corp-default`
- **THEN** 未确认、缺 `--ack` 与 `rejected` 模板均零副作用拒绝；确认后晋升 `production_ready`；失败的 `--force` 完整回滚；`corp-default` 按内置 allowlist 兼容可用，且未在 allowlist 的条目无法靠删除字段降级为 `legacy_v4`。

#### Scenario: AC-43 工具返回结果不回传人工确认 Token
- **WHEN** 通过 CLI 或插件调用 `distill` 与 `save-fact-base`
- **THEN** 返回的 JSON 载荷中不包含 `review_token` 明文字段（仅通过面向人工的 `template_health.png` 页眉或人工通道展示）。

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

### Requirement: Semantic Extraction Before Template Cleaning & Zero-Leakage Dual-Track Output
系统 SHALL 严格按 `S3 -> S4` 顺序执行：S3（`distill_semantics.py`）先基于代表页产出带摘要锁的 `s3_semantic_spec.json`（含《版式使用说明书》《客户设计语言卡》与 S4 清洗清单），S4 仅在校验 S3 有效提交哈希后执行；S4 SHALL 按 Path A/B/C 构建并重开实测 `clean_template_slide_count == 0` 的纯净底壳，彻底清洗业务文本/数值（转为 `[占位标签]`）、嵌入 Excel 工作簿、图表数值缓存、裁剪图片像素、Notes、隐藏页、alt text 与孤儿关系，执行独立零泄漏复扫（发现残留即 `SANITIZATION_FAILED` 且禁止豁免）；并输出 Track A（可编辑原生对象）与 Track B（仅参考 SVG），禁止 Track B 冒充可编辑资产。

#### Scenario: AC-46 S3 先于 S4、零页底壳重建与全链路零业务残留扫雷
- **WHEN** 在源稿文本、图表缓存、隐藏 Excel 工作表、公式、裁剪区域、Notes、隐藏页、alt text、孤儿关系与 SVG 中植入独立 canary 标记执行 V6 完整蒸馏，以及人为保留任一未清洗载荷执行 S4
- **THEN** 合法清洗后所有生产底壳重开实测为 0 页且递归解包与媒体复扫 canary 残留计数为 `0`；保留任一未清洗载荷 MUST 以 `SANITIZATION_FAILED` 阻断发布，Track B 不得豁免泄漏检查。

### Requirement: S6 Versioned Candidate Promotion, Partial Reruns & S5 3-Tier Trials
系统 SHALL 在 S5 通过统一 `theme_validator.py::evaluate_theme_rules()` 校验 9 色槽、品牌 RGB 锁、WCAG 2.2（正文 `>= 4.5:1`、图形 `>= 3.0:1`）与 BT.709（`>= 12`）并执行极简/正常/拥挤三档试写与渲染检查；在 S6 聚合 R/Y/G 门（红灯 `TEMPLATE_RED_FLAGS` 不可 Ack，黄灯逐项 `--ack`），生成生产候选 `preview_by_mode.pptx` 与单张 `template_health.png`（确认码仅印页眉），支持原子版本晋升（`--revision` 冲突报 `REVISION_CONFLICT`）、失败 `--force` 完整回滚，以及 `R-COLOR / R-SLIDE / R-TRACK / R-TABOO` 定向局部重跑（未点名资产摘要保持不变）。

#### Scenario: AC-47 S6 版本化晋升、局部重跑、并发冲突与跨客户隔离
- **WHEN** 对未确认/红灯/缺 `--ack` 候选执行 `confirm-template`、对已变更基线版本执行并发晋升或 `--force` 失败、执行 `R-COLOR`/`R-SLIDE`/`R-TRACK`/`R-TABOO` 局部重跑，以及使用旧确认码或跨客户越权调用
- **THEN** 未确认/红灯/缺 Ack/并发冲突/跨客户均零副作用拒绝，旧生产版本摘要保持不变；合法局部重跑仅更新声明依赖阶段的产物；确认码在 `distill`/CLI/插件响应中永不泄露。

### Requirement: Multi-Theme Derivation Without Re-Scan or Geometry Drift
系统 SHALL 支持基于已确认生产骨架的 `derive-theme` 与 `confirm-theme`（T1~T3）：复用已确认几何骨架（0 次源稿扫描、0 次重聚类、默认 0 次大模型调用），校验 `tokens_hash` 与 `geometry_hash` 严禁漂移（`THEME_GEOMETRY_DRIFT`），确保 `effective_theme_hash` 发生变化且 Logo RGB 锁及基础几何文件字节不变；派生主题在经 `confirm-theme` 人工视觉确认前 MUST NOT 用于 `freeze-contract` 或 `init-run`（`THEME_NOT_CONFIRMED`）。

#### Scenario: AC-48 色系对比度精确边界、三档试写阻断与 T1~T3 零重扫派生
- **WHEN** 提交正文对比度 `4.499`/`4.5`、图形 `2.999`/`3.0`、BT.709 `11.99`/`12`、NaN、伪布尔、未授权 RGB、拥挤档溢出，以及基于已确认模板执行合法 `derive-theme` 与 `confirm-theme`
- **THEN** 边界违规与溢出均 Fail-Closed 阻断；合法派生 0 扫源、0 重聚类、默认 0 模型，`tokens_hash` 与 `geometry_hash` 不变、`effective_theme_hash` 变化，未确认派生主题被下游拒绝，确认后可正常冻结与生成。

### Requirement: Bounded Optional LLM Assistance With Deterministic Offline Fallback
系统 SHALL 支持通过 `distill_assist.py` 与 `--assist-nodes` 在 S2（同组候选排序）、S3（视觉修辞与软建议）与 S5（三档试写视觉初审）接入可选大模型节点，但默认关闭（`llm_call_count == 0`）且 MUST NOT 依赖公网模型完成核心蒸馏：断网、超时、非法 JSON、虚构/越组 `page_id`、尝试注入 `hard_taboos` 或将红灯改绿时，系统 SHALL 自动降级至确定性结果并维持完整表达覆盖与硬门禁不变；发送给模型的载荷 MUST 经过脱敏校验（无业务原文、绝对路径或 `review_token`），且模型缓存 MUST 严格按 `clients/<alias>` 隔离。

#### Scenario: AC-50 模型断网/超时/非法输出/越权降级、合法增效与脱敏缓存隔离
- **WHEN** 分别执行（a）未启用 assist 或 `client_fn is None` 或超出 `max_calls_per_job` 预算、（b）启用 `--assist-nodes s2,s3,s5` 并注入断网、超时、非法 JSON、虚构 `page_id`、跨组重分派、注入 `hard_taboos`、试图将 S5/S6 红灯改绿、（c）合法模型响应（S2 同组重排、S3 软建议、S5 软告警与同客户缓存命中 vs 跨客户未命中）
- **THEN** （a）与（b）均自动降级或保持确定性基线（默认 `llm_call_count == 0`、`assist_status` 准确记录），完整表达类别与硬门禁裁决不变，软建议不升格为 `hard_taboos`；（c）合法重排/软建议/软告警生效且同客户命中缓存、跨客户不命中；最终序列化外发载荷与脱敏图像（已剥离 PNG/EXIF 元数据与页眉 token）不包含原始业务文本、绝对路径或 `review_token`。

### Requirement: Full V5+V6 Regression, Legacy Allowlist & Vendor Immutability
系统 SHALL 在 V6 全量上线后继续保证全部 V5 既有契约（`AC-01..AC-43`，含默认入口 `AC-34`、`corp-default` 内置 allowlist 及 `AC-43` 无明文 `review_token`）与插件契约全量通过，禁止通过伪造同名或删除版本字段绕过确认门，且 `third_party/ppt-master` 字节保持零修改。

#### Scenario: AC-51 全量回归、Legacy Allowlist 防伪造与 Vendor 只读校验
- **WHEN** 运行包含 `AC-01..AC-50` 的全量门禁、验证 `corp-default` 可用性与伪造同名/删字段降级拒绝、验证未确认候选不可选及 CLI/插件 JSON 无 `review_token`，并核查 `third_party/ppt-master` 完整性
- **THEN** 全量回归与插件契约全部通过；合法 `corp-default` 可用而伪造/删字段被拒绝；任何 CLI/插件响应无确认码；`third_party/ppt-master` 零修改。
