# Design

## Context

动机见 proposal.md - Why。当前约束：引擎 41 模块 ~1.9 万行，全部确定性门禁 Fail-Closed；`design_contract.json` 是视觉唯一真源（AC-38 禁止第二真源）；事实基座已有确认门 + 哈希冻结 + 改动作废下游机制（`facts.py`/`workflow.py`）；渲染已有 `RendererBackend` 协议与 LibreOffice 实现；蒸馏 S2 聚类以 `exp_key`（含 40pt 取整 `geometry_signature` 精确相等）先分簇、软距离（阈值 0.12）后归并；SKILL.md 三端字节一致由 gate 校验；`third_party/ppt-master` 字节零修改；`index.js` ≤250 LOC。

## Goals / Non-Goals

**Goals:**
- 语义事实获得 SSOT：实体/时点入事实基座，表达处声明绑定，QA 时勾稽——F01 类错误在构建前被确定性阻断
- 形式层检查补齐版式完整性与标题风格（黄灯，不破坏既有红灯体系）
- 人工改稿后可重验（只读 recheck，不伪造交付证书）
- 蒸馏聚类精度修复（重复页不拆、告警不淹没、Track 不误杀、报错指路）

**Non-Goals:**
- 不做渲染产物事后三元组提取、不自动生成 .potx、不做改稿完整重入 patch 流（二期）
- 不改既有 AC-01..51 语义、不动 vendor、不新增第三方依赖

## Decisions

1. **对齐表并入事实基座，不建 alignment.json**。`facts.py` 增加 `entity`/`timing` 事实类型与可选 `alignment` 块（topic_sentence/audience/voice_samples）。理由：复用确认门、`confirmed_fact_base_sha256`、改动作废机制；SSOT 先例（AC-38）。备选（独立文件）被拒：第二真源必然口径分叉。
2. **声明式绑定，双层载体**。计划层：slide 增加可选 `fact_refs[]`；SVG 层：元素 `data-fact-id`/`data-fact-value`（复用既有 `[CARRIERS]`/`data-pptx-*` 属性透传通道）。qa-lint pre 新增绑定勾稽 pass：未知 ref → `UNKNOWN_FACT_REF` 红灯；同 fact 跨页值冲突或与台账不符 → `FACT_BINDING_CONFLICT` 红灯；结构化载体页零绑定 → 黄灯清单。理由：确定性、可定位页码；事后提取的泳道 x 区间→相位映射脆弱。
3. **版式完整性全黄灯、阈值契约化**。结论线位置/空洞阈值优先读 `design_contract.json`（冻结时从模板骨架 tokens 投影，缺省 150px + `threshold_source: default` 标注）。理由：结论线是模板骨架属性，写死即漂移；黄灯避免误伤既有红灯 AC。
4. **标题规则放 `confirm-plan`**（全册标题唯一可见点），`title_style_warnings[]` + `--ack-title-style <ids>` 逐项放行，回执落盘；阈值可被 presets profile L2 覆盖（受既有 override 治理）。理由：save-plan 单页看不到全册统计；红灯会卡死启发式误报。
5. **`recheck-deck` 复用只读模式**。薄命令：`lint_post_pptx` + 版式完整性（结构解析）+ 绑定勾稽（可读属性），报告落 `.review/rechecks/<recheck_id>/`；对 run_state 快照一致校验照抄 `delivery-gate` 的实现不变量；不出 `delivery_eligible` 字段。
6. **F1 两层修复**。(a) `distill_index.py` 增加文本感知 `dup_key`：归一化文本（剔除纯数字 token 如页码、压缩空白）+ 硬切分键；同 `dup_key` 页在 S2 强制同模式锚族。(b) `distill_catalog.py` `_expression_distance` 的 `geom_dist` 改 ±1 量化格容差匹配（稀疏页不再因单格位移判 1.0）。仅归一化文本**精确一致**才走 (a) 合并；近似文本不自动并，交 `NEAR_DUPLICATE_MODE_SPLIT` 黄灯人工复核。`role_position_key` 等硬切分保持——角色互换页天然独立（AC-34 不破坏）。
7. **F2 告警分级**。warning 条目增加 `severity: info|warning`；`VARIANT_SCARCITY` → info，S6 黄灯聚合（`required_ack_codes`）按 severity 过滤；`NEAR_DUPLICATE_MODE_SPLIT`（硬切分键相同且锚点软距离 < 阈值的不同模式对）→ warning。受影响既有 fixtures 同步更新，spec delta 已固化语义。
8. **F3 Track 判据 = 可编辑性验证**。`_UNEDITABLE_CARRIERS` 收窄为真不可编辑（栅格贴图承载、3d_chart、smartart、uneditable_vector）；connector/group 页走形状级检查（原生 `p:sp`/`p:pic`/`p:graphicFrame` 可编辑占比、无全页单图覆盖）通过即 A；`track_manifest` 每变体记 `track_reason` 命中明细。
9. **COM 渲染后端 = PowerShell 子进程**。win32 guard；内嵌脚本经 `-EncodedCommand` 下发（规避 .ps1 编码坑 E3）；调用前 `taskkill` 卡死 POWERPNT、finally Quit；后端顺序 LibreOffice → COM → 无。macOS 上以 mock 子进程单测，不做真 COM E2E。
10. **preview 分离 = 标注 + manifest**。`preview_by_mode.pptx` 元数据/报告标注 `human_preview_only`；新增 `mode_review_manifest.json`（模式→变体页号/渲染 PNG 相对路径/Track/track_reason/geometry_family_id，脱敏无业务原文与绝对路径）。
11. **F4 = 报错 details 补路由**。standard 超限且 case-deck 可行 → `details.suggested_entry` + 命令提示；双不可行 → 逐维度明示。错误码不变。
12. **SKILL.md 三端同步**。主副本 `plugins/ppt-expert/skills/ppt-expert/SKILL.md` 修订后字节复制到 `.dsh/`、`.agents/`；插入对齐阶段（第 1 步内前置小节）与 recheck-deck 指引；`index.js` 白名单 +1 后复核 ≤250 LOC。

## Risks / Trade-offs

- [F1 合并过激：不同内容页被并] → 仅归一化文本精确一致或容差距离达标才并；硬切分键不动；新黄灯提示人工复核；`distill_report` 记 `clustering_algorithm_version` 便于区分新旧口径
- [标题启发式中文误报] → 黄灯 ack 放行 + presets 可调阈值，永不红灯
- [COM 后端本机不可 E2E] → win32 guard + mock 单测 + 失败落 `checks[]` 不静默；非 win32 零行为变化
- [VARIANT_SCARCITY 语义变更破坏既有测试面] → 变更集中在 severity 过滤一处 SSOT；全量 pytest + node 契约测试封板验证
- [绑定属性被编译链路丢弃] → 在 compile-slide 透传处加契约测试（AC-53 负例覆盖）
- [SKILL.md 三端漂移] → 复制后以 gate 的字节哈希校验兜底
- [同源二修熔断] → 若 F1 修复后仍出现重复页拆分复发，禁止继续打局部补丁，退回重审聚类权威归属（config.yaml apply 规则）

## Migration Plan

小步提交：Wave-1 蒸馏 bug 修复（T1–T5，行为变更均有 severity/version 标注可回退）→ Wave-2 语义真源（T6–T9，纯增量，旧 fact_base/计划零迁移）→ Wave-3 闭环与补课（T10–T12）→ 封板全量 Gate 一次（T13）。回滚策略：每 Wave 独立 commit，`git revert` 即回退；既有 v5 run 夹具全程保持通过（向后兼容即回归门）。

## Open Questions

- `alignment` 块中 voice_samples 的最小条数（3）是否需要 presets 化——可后置，不影响 spec 与任务拆解
- COM 后端导出 DPI 默认值与 LibreOffice 对齐（150dpi）——实现时按 render_report 尺寸校验兜底
