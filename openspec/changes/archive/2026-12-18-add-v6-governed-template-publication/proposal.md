# Change: V6 Governed Template Cleaning, Multi-Theme Derivation & 4-Layer Generation Binding (M2)

**Threat Model & Trust Boundary**: `T1 单人本机受信任环境` / `T2 内网可信宿主代办`（输入 `.pptx` 及其嵌入对象/媒体/图表缓存均视为不可信载荷；宿主绑定 `alias`，引擎按 `clients/<alias>` 与 `templates/<alias>` 强制作用域隔离，禁止跨客户或未确认候选晋升生产）。
**Observable Outcome**: 在 M1 基础上打通完整离线生产发布闭环：先执行 S3 确定性语义提炼（《版式使用说明书》《客户设计语言卡》与 S4 清洗清单），再执行 S4 模板清洗（A 轻清、B 留壳洗正文、C 重建公共 Logo/页脚，三路均产出重开实测 0 页的 `clean_template.pptx` 底壳，剥离隐藏 Excel/裁剪像素/Notes/业务明细，输出 Track A/B 双轨与零泄漏复扫）；S5 绑定 9 色槽+品牌 RGB 锁+WCAG 2.2+三档试写；S6 输出 `preview_by_mode.pptx` 与 `template_health.png` 人工确认晋升修订版及 `R-COLOR/R-SLIDE/R-TRACK/R-TABOO` 局部重跑；`THEME_T1~T3` 派生新色系（0 扫源、0 重聚类、默认 0 模型、几何不变）；以及下游 `init-run -> save-plan -> compile-slide/build-pptx -> review --strict` 四层硬绑定。
**Out of Scope (Deferred to M3)**: S2/S3/S5 可选大模型辅助节点（`distill_assist.py`）。

## Why
M1 仅完成了分析预览（`analysis_only`），尚无“先理解后清洗”的模板净化、Track A/B 轨道治理、独立换色派生以及与下游 `ppt-master` 生成链路的硬绑定，仍存在蒸馏与生成“两张皮”及业务明细残留风险。

## What Changes
- **S3 先语义提炼**：新增 `distill_semantics.py`，先理解每页表达角色、设计语言与清洗清单，再交付带摘要锁的 `s3_semantic_spec.json` 给 S4。
- **S4 清洗模板与双轨**：新增 `distill_shell.py`、`distill_sanitize.py`、`distill_tracks.py`，支持 A/B/C 零页底壳、全链路去业务明细扫雷（`SANITIZATION_FAILED`）与 Track A 可编辑 / Track B 只读参考分离。
- **S5 换肤与三档试写**：统一 `theme_validator.py::evaluate_theme_rules()`，新增 `distill_trials.py` 执行 9 色槽+Logo RGB 锁+WCAG 2.2+极简/正常/拥挤三档试写与几何/对比度硬门。
- **S6 人工拍板、局部重跑与 T1~T3 派生**：扩展 `template_registry.py`、`attestation.py`、`distill_pipeline.py` 与 `distill_store.py` 支持版本化候选晋升、`R-COLOR/R-SLIDE/R-TRACK/R-TABOO` 局部重跑，及 `theme_derivation.py` 独立派生色系与人工视觉确认。
- **下游四层硬绑定**：新增 `template_assets.py`，扩展 `contracts.py`、`workflow.py`、`compiler.py`、`review.py` 与 `cli.py` 实现 `init-run` 整包锁、`save-plan` 表达 ID 与设计语言卡绑定、`compile-slide/build-pptx` Track B 阻断与底壳继承、`review --strict` 设计语言卡核验。

## Impact
- Affected specs: `template-distillation`, `qa-and-patch-engine`
- Affected code: `ppt_expert_engine/{distill_semantics,distill_shell,distill_sanitize,distill_tracks,distill_trials,template_assets,theme_derivation}.py`（新增）、`ppt_expert_engine/{distill_pipeline,distill_store,distill_schemas,distill_preview,theme_validator,template_registry,attestation,contracts,workflow,compiler,review,cli,errors}.py`（增量扩展）；`third_party/ppt-master` 零修改。
