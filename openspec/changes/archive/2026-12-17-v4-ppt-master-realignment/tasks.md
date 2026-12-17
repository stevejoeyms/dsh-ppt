# Tasks: v4-ppt-master-realignment

> **影响类别**：`content-budget` + `template-distillation` + `qa-and-patch-engine` + `dsh-plugin-and-packaging`
> **执行模型分工**：架构左移与盲审 = Neon (research) + Kimi 3.1 Pro；编码 = Hydrogen M；测试执行与杂活 = Gemini Flash。

## 对抗与边界测试矩阵（AC-26 .. AC-32 + M1..M4）
1. **AC-26（单测 + 契约）**：`save-plan`（默认 v2.0）缺失/空白 `core_message`/`composition`/`visual_carrier`、非法 `pattern_id`、重复/跳号 `seq` → `INVALID_PLAN` Fail-Closed；`compile-slide --spec` 与已确认计划冲突 → `SPEC_CONFLICT`；合法计划经 `get-slide-brief` 完整透传（`tests/test_qa_patch_e2e.py`）。
2. **AC-27（单测 + E2E）**：默认模式下无 `zone_*` 且含白名单 `<filter>` 的 SVG 通过 `qa-lint`（`carriers_diagnostic` 透传）；不安全滤镜/`<mask>`/外链 URI 仍报 `SVG_FORBIDDEN_EFFECT`；`visual_carrier="flow"`/`"chart"` 退化为卡片 `<rect>`（含装饰分割线）→ `CARRIER_DEGRADATION_CARDS` 阻断，而合法柱图（含 10 `<rect>` + 2 `<line>`）放行；`legacy_6zone: true` 仍强检 `zones_6`（`tests/test_qa_patch_e2e.py`）。
3. **AC-28（单测）**：`consulting-async` 默认绑定 `mbb-consulting` + `swiss-minimal`；不存在的 `rule_pack` 拒绝；`rule_pack` 尝试覆盖 `l1_locks` → `L1_OVERRIDE_FORBIDDEN`（`tests/test_presets_themes_distill.py`）。
4. **AC-29（单测 + M1 契约）**：合规原生 `.pptx` 模板默认走 `template-native` 保留客户原色与母版壳；低对比度/违背 75-20-5 的原生模板在 `template-native` 下被 `freeze-contract` 阻断，而显式 `--theme` 保留母版壳并投影替换配色槽位，L1 锁定不变（`tests/test_presets_themes_distill.py`）。
5. **AC-30（真实 PPTX E2E + M2 对抗负例）**：真实带母版 `.pptx` 走 `distill` → `structured` `build-pptx`（含 `stamp_native_fallbacks` 幂等与 roundtrip 可编辑对象保留）记录 `pptx_structure_mode: "structured"`；无 `clean_template.pptx`/`spec_lock` 的旧模板显式记录 `pptx_structure_mode: "flat"` + `fallback_reason`；含 `vbaProject.bin` 宏 PPTX 触发 `UNSUPPORTED_MACRO_FORMAT` 并原子回滚（`tests/test_presets_themes_distill.py` + `tests/test_qa_patch_e2e.py`）。
6. **AC-31（Node 契约 + M4 安全负例）**：`get-asset` 放开白名单 `third_party/ppt-master/skills/ppt-master/{references,templates/styles,templates/charts,templates/tables}/` 且拒绝 `scripts/*` 与 `../` 越权；`recall-viz`/`preset-shape`（禁 `-` stdin）/`sync-icons`（限工作区内）/`measure-text`（禁 `--st`..`--stdin` 且 `calibrate` 限工作区内）正常执行；`index.js <= 250 LOC`；3 份 `SKILL.md` 字节一致（`tests/test_plugin_contract.mjs` + `tests/test_qa_patch_e2e.py`）。
7. **AC-32（Gate + 打包审计）**：`run_gate.py`（覆盖 `AC-01..AC-32`）、`archive_check.py`、Windows 离线包依赖无 AGPL `PyMuPDF`/`playwright`/`skia-pathops`、`dist/*.tgz` 与工作区载荷 SHA-256 一致、`third_party/ppt-master` 零改动（`scripts/run_gate.py`）。

## Phase 1：立竿见影解决「表达不清 + 满屏小方格」
- [x] **T1.1 Step 2 单页表达简报与透传**（Hydrogen M）：修改 `ppt_expert_engine/workflow.py`（`validate_storyline_plan` 默认 v2.0 + `1.0` 兼容、`get_slide_brief`、`compile_slide` 支持 `--spec` 与计划一致性校验）、`presets/storyline_blueprints.md`、`ppt_expert_engine/cli.py`。
- [x] **T1.2 清除方格卡片毒化源与死框限制**（Hydrogen M）：修改 `ppt_expert_engine/qa_lint.py`（`require_6zones` 默认 `False`、`<filter>` 对齐 `svg_quality_checker.py`、`carrier_receipt` 透传、`CARRIER_DEGRADATION_CARDS` 拦截）、`templates/corp-default/anchors/{policy.yaml,anchor_a.svg,anchor_b.svg}` + `templates/template_registry.yaml` 哈希、`presets/slide_patterns.yaml`、`presets/profiles/*.yaml` + `ppt_expert_engine/preset_loader.py`（`rule_pack` SSOT）。
- [x] **T1.3 开放 `ppt-master` 只读规范与工具箱**（Hydrogen M）：修改 `ppt_expert_engine/cli.py`（`get-asset` 精确白名单 + `get-slide-brief` / `recall-viz` / `preset-shape` / `sync-icons` / `measure-text` + 工作区/stdin 防护）、`plugins/ppt-expert/index.js`（`<= 250 LOC`）、`compile-slide` / `build-pptx` 自动调用 `stamp_native_fallbacks.py`。
- [x] **T1.4 Phase 1 同步与快门验证**（Gemini Flash）：同步 3 份 `SKILL.md`，迁移既有测试夹具并跑通 `AC-26..AC-28, AC-31` 单测与 Node 契约测试。

## Phase 2：真母版合龙、客户模板优先级与离线包更新
- [x] **T2.1 Step 0 & Step 1 原生模板工作区与 3 层优先级**（Hydrogen M）：重构 `ppt_expert_engine/distill.py` 调用 `pptx_template_import.py` 生成原生工作区（`clean_template.pptx`/`design_spec.md`/`spec_lock.md`/`native_theme.json`）并保留安全扫雷、`FONT_FALLBACK_MAP` 与原子回滚；在 `ppt_expert_engine/contracts.py` 实现 `Theme -> Brand` 投影、`template-native` L1 校验与 `design_spec_sha256`/`spec_lock_sha256` 冻结。
- [x] **T2.2 Step 3 & Step 4 真母版 `structured` 编译**（Hydrogen M）：删除 `ppt_expert_engine/compiler.py` `_synthesize_spec_lock()` 存根，消费真实 `design_spec.md` + `spec_lock.md`，支持 `pptx_structure.mode: structured`（注入 `master`/`layout` SVG 图层保留客户母版图形/Logo/页脚）与显式 `fallback_reason` 的 `flat` 回退。
- [x] **T2.3 Phase 2 门禁、离线包审计与全量测试**（Gemini Flash）：更新 `tests/test_presets_themes_distill.py`、`tests/test_qa_patch_e2e.py`、`tests/test_plugin_contract.mjs`、`scripts/run_gate.py`、`scripts/archive_check.py`，重建并审计 `dist/*.tgz` 与 `wheels_win64`。

## 收敛审查与归档（1+1 + Stage 2 Gate）
- [x] **T3.1 左移架构审计（模板 A）**：Neon + Kimi 3.1 Pro 完成审查，全部 P0/P1 已收敛至 `design.md` 与 `tasks.md`。
- [x] **T3.2 右移独立只读盲审（模板 B，1+1 轮）**：Codex + Neon Round 1 发现的 P1/P2 与 Neon Round 2 锁靶复审发现的 3 项残留已全部修复并验证闭环。
- [x] **T3.3 Stage 2 封板终门与归档**：`run_gate.py`、`archive_check.py`、`.gate/latest/report.json` 全部 `PASS`，完成归档与 `openspec validate --all --strict`。
