# Proposal: `ppt-expert-dsh-plugin-and-qa`

**Threat Model & Scope**: `T1 单人本机 / T2 团队内网可信工作区`（基于已归档 `presets-and-themes` 与 `template-distillation` 规格基线）。

## Why
在完成规则预设、多色系校验与 6 步模板蒸馏底座后，需要落地完整的运行态状态机、基于 `third_party/ppt-master` 的原生编译与双阶段确定性 QA 门禁（含 Win/Mac/WPS 跨端 OOXML 检查）、Review 定向返工闭环（上限 2 轮），以及可打包安装到本机 DeepSeek Harness（DSH）的 Cordis 插件与 `SKILL.md`。

## What Changes
1. **UI 前向兼容的工作区状态机（`ppt_expert_engine/workflow.py`）**：落地 `run_state.json`、`storyline_plan.json`（单次确认门）、`design_contract.json`、`pages/pXX/`、`qa_report.json`、`review_patch_request.json` 与 `exports/`，所有写操作幂等且原子提交。
2. **双阶段确定性 QA 门禁与编译封装（`ppt_expert_engine/qa_lint.py` & `compiler.py`）**：封装 `svg_quality_checker.py`、`svg_to_pptx.py --native-charts-and-tables` 与 `pptx_delivery_check.py`，新增前置阻断（G2 零基线、WCAG 2.2、灰度差、6 区零跳动、12% 文本余量、G3/G6 卫生）与后置 OOXML 检查（`<a:latin>`+`<a:ea>`、禁 `normAutofit`、列宽与 OPC 完整性）。
3. **Review 定向局部返工闭环（`ppt_expert_engine/patcher.py`）**：支持 SVG 定向重做与回传 `.pptx` `--roundtrip` 局部重建，SHA-256 锁定未点名页且强制 `rework_round <= 2`。
4. **DSH Cordis 插件、Skill、Gate 与本机安装**：落地 `plugins/ppt-expert/`（`index.js`、`package.json`、`cordis.patch.yml`）、`.dsh/skills/ppt-expert/SKILL.md`、`scripts/run_gate.py`、`scripts/archive_check.py`，并打包链接至本机 `~/.dsh/profiles/desktop`。

## Observable Outcomes
- 真实端到端可从业务大纲生成原生可编辑 `.pptx`，通过 `qa_lint` 前后双门禁与局部返工闭环，并在本机 DSH Desktop profile 中可解析加载与执行 `ppt_expert_exec`。

## Out of Scope
- 本变更不开发 V2 `dsh.client` Web 前端面板代码（仅固化其所需契约文件与服务边界）。
- 不启用默认多 Executor 并发画 SVG，不引入网页 PPT 编辑器或商业 API。
