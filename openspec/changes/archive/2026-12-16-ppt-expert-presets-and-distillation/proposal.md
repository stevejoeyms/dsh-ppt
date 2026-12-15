# Proposal: `ppt-expert-presets-and-distillation`

**Threat Model & Scope**: `T1 单人本机 / T2 团队内网可信工作区`（输入为本地受信任业务材料与公司 `.pptx` 模板，无公网多租户或不可信宏 `.pptm`）。

## Why
当前专业 PPT 生成能力需要将方法论（五层裁决栈、双起点 Storyline、16 个核心 Patterns、14 种定量图表、交付质检红线）与公司具体模板、客户色系彻底解耦，并复用 `third_party/ppt-master`（v7.1.0，MIT）的模板导入与校验脚本，避免每换一套模板或客户色系就重复造轮子。

## What Changes
1. **全局可扩展预设层（`presets/`）**：落地 3 套开箱即用规则档案（`consulting-async` 默认、`keynote-oral`、`explanatory`）及统一核心规则文件（`constitution_and_qa.md`、`storyline_blueprints.md`、`slide_patterns.yaml`），并支持工作区级非 L1 覆盖（`preset_override.yaml`）。
2. **多客户色系与硬校验引擎（`themes/` + `ppt_expert_engine/theme_validator.py`）**：支持独立于母版几何之外的客户色系配置（含 75-20-5 面积比、IBCS 语义色、WCAG 2.2 对比度与灰度零丢失校验），并提供内置示例色系（如 `corp-navy`、`tech-slate`、`emerald-brief`）。
3. **模板注册表与 6 步离线蒸馏流水线（`templates/` + `ppt_expert_engine/distill.py`）**：封装 `third_party/ppt-master` 的 `pptx_template_import.py` 与 `python-pptx`，将公司 `.pptx` 模板蒸馏为 `clean_template.pptx`、`tokens.json`（含 6 大固定功能区坐标锁、Win/Mac/WPS 安全字体降级表、`tokens_hash`）、`style_card.md`、可选 `layout_catalog.yaml`（适配 50–100+ 页大模板）与 2 张正交中性认证锚点（Anchor A/B + 继承黑白名单），并注册到 `template_registry.yaml`。
4. **内置基准模板 `corp-default`**：使用上述蒸馏流水线生成并认证一套可直接开箱运行的默认企业模板资产。

## Observable Outcomes
- `ppt-expert` CLI 可执行 `list-assets`、`validate-theme`、`distill` 与 `freeze-contract`，输出结构化 JSON。
- 非法色系（对比度不达标、灰度不可区分、75-20-5 超限）、未注册模板别名、L1 越权覆盖均 Fail-Closed 拒绝且不产生部分落盘产物。

## Out of Scope
- 本变更不含 DSH Cordis JS 插件封装、单页 SVG 串行生产调度、`qa_lint` 全套门禁及 Review 局部返工闭环（均在下一个变更 `ppt-expert-dsh-plugin-and-qa` 中基于本变更归档契约实现）。
- 不从零自研 PPTX 编译器、不解析宏 `.pptm`、不处理外网不可信 SVG 抓取。
