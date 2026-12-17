# Proposal: v4-ppt-master-realignment

> **Threat Model & Scope**: `T1 单人本机受信任环境 / T2 团队内网可信工作区`（本地 DSH 桌面工作区与离线工具包）；**可观测结果**：Step 2 输出带单页表达意图、版式/视觉载体与受控变化轴的“单页表达简报”，Step 3 解锁 `third_party/ppt-master` 只读规范与图表/图形/图标/文本测量工具箱、消除默认 6 区死框与方格卡片毒化、支持客户端真母版 `structured` 编译与 3 层优先级投影，且全量保留 DSH 侧 L1/G1–G6、多客户主题、Win/Mac/WPS 防雷、隔离盲审、2 轮定向返工与只读 `delivery-gate`；**Out of Scope**：修改 `third_party/ppt-master` 任何源码、引入 AGPL `PyMuPDF` 或 `playwright` 到 Windows 离线包、自动生成 AI 光栅配图。

## 1. Why（第一性原理问题定义）
实测暴露两类根因性系统失配：
1. **策划契约过薄**：`validate_storyline_plan()` 仅校验 `{slide_id, title}`，导致 Step 2 确认门缺失单页表达简报（`pattern_id`、`core_message`、`audience_move`、`relationships`、`composition`、`visual_carrier`），`compile-slide` 也未向 Step 3 透传单页结构化意图。
2. **过度自建导致“满屏小方格”并架空 `ppt-master`**：`qa_lint.py` 默认全册强锁 6 个等大 `<rect id="zone_*">`；`distill.py` 合成方格样板 `anchor_a/b.svg` 与 `policy.yaml` 白名单；`compiler.py` 的 `_synthesize_spec_lock()` 强制 `mode: flat`，屏蔽了 `ppt-master` 的真母版继承、14 套样式（含 `mbb-consulting`/`swiss-minimal`）、33 个图表模板、6 个表格模板、`preset_shape_svg`/`icon_sync`/`text_measure`/`visualization_recall` 与 `[CARRIERS]` 单调性诊断。

## 2. What Changes（Phase 1 + Phase 2）
- **Phase 1（立竿见影解决表达不清与满屏小方格）**：
  1. 升级 Step 2 `save-plan` / `get-slide-brief` / `compile-slide --spec` 为结构化单页表达简报（保留 `out_of_scope`、`evidence_refs` 与表格“轴先于格”）。
  2. 解除 `qa_lint.py` 默认 `require_6zones`（仅显式 `legacy_6zone` 时开启），`<filter>` 校验对齐 `svg_quality_checker.py` 白名单，新增“宣称图表/流程却退化为纯 `<rect>` 卡片”的载体保真拦截与 `[CARRIERS]` 诊断透传；清除 `corp-default` 方格样板与卡片引导词；在 `presets/profiles/*.yaml` 引入可插拔 `rule_pack` 绑定（默认 `mbb-consulting` + `swiss-minimal`）。
  3. `cli.py`（`get-asset` + 工具子命令）与 `plugins/ppt-expert/index.js`（`<= 250 LOC`）开放 `ppt-master` 只读参考、图表/表格/样式模板及 `visualization_recall`、`preset_shape_svg`、`icon_sync`、`text_measure`；`compile-slide`/`build-pptx` 自动调用 `stamp_native_fallbacks.py`。
- **Phase 2（真母版合龙、客户模板优先级与离线包闭环）**：
  1. 重构 `distill.py` 调用 `pptx_template_import.py` 沉淀原生 `Brand`/`Layout`/`Deck` 工作区，保留安全扫雷、`FONT_FALLBACK_MAP` 跨端映射与原子回滚。
  2. 实现 `Theme -> Brand` 投影与 3 层优先级（`L1 交付红线 > 客户模板壳与原色（显式换肤可覆盖） > 咨询表达规范`）。
  3. 删除 `compiler.py` `_synthesize_spec_lock()` 存根，消费完整 `design_spec.md` + `spec_lock.md`，支持 `pptx_structure.mode: structured` 真母版编译（客户母版/Logo/页眉页脚可编辑）并保留 `flat` 回退；同步更新 OpenSpec、测试、3 份 `SKILL.md` 与 Windows 离线包校验。
