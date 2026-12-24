# DSH Presentation Expert (`@local/ppt-expert`)

DSH Presentation Expert 是一个面向 DSH 宿主的原生可编辑 PPT 生成与返工插件，基于 `ppt-master` SVG→PPTX 编译底座，结合企业模板蒸馏、多客户主题、双阶段确定性 QA、隔离对抗盲审与只读交付闸口，构建 5 步闭环交付流水线。

## 核心能力

1. **模板蒸馏与正交锚点 (`distill`)**：从企业 `.pptx` 提取色板、字体、版心网格与正交锚点（`anchor_a.svg` / `anchor_b.svg`），结合 `brand_compliance` 护栏避免自绘禁用 Logo。
2. **多客户色系与 5 层规范 (`presets/` & `themes/`)**：内置 `corp-navy`、`tech-slate`、`emerald-brief` 主题及 `consulting-async` / `keynote-oral` / `explanatory` 消费模式，支持 16 个核心版式 Pattern 与 14 种定量图表路由。
3. **单门人工确认 (`save-plan` → `confirm-plan`)**：先锁定 `out_of_scope`、论点标题与「轴先于格」结构，通过纯标题通读后再串行生成 SVG。
4. **双阶段 QA 与强制渲染核验 (`qa-lint` / `qa-gate` / `render-preview`)**：检查 XML 安全、字体配对、边界溢出、G1–G6 红线，并强制生成逐页 PNG 与分页 Contact Sheet（无可用渲染器时 Fail-Closed）。
5. **隔离盲审、定向返工与只读交付闸口 (`save-review-report` / `apply-review-patch` / `rollback-review-patch` / `delivery-gate`)**：支持 `accept / reject / needs_user` 结构化采纳表、单轮软缺陷上限与防震荡检测、支持局部 `svg_patch` 与外部 `.pptx` `roundtrip_patch`（未点名页字节级不动）、栈顶回滚，以及纯只读交付门禁。

## 仓库结构

- `plugins/ppt-expert/`：DSH Cordis 薄插件适配器（`@local/ppt-expert`，`index.js <= 250` LOC，含 `cordis.patch.yml` 与 `skills/ppt-expert/SKILL.md`）
- `ppt_expert_engine/`：Python 引擎与 CLI（`cli.py`、`workflow.py`、`distill.py`、`compiler.py`、`qa_lint.py`、`render_preview.py`、`review.py`、`patcher.py`、`delivery.py` 等）
- `presets/` & `themes/` & `templates/`：交付宪法、盲审规约、规则 SSOT（`review_rules.yaml`）、主题色系与蒸馏模板资产
- `third_party/ppt-master/`：只读集成的上游 SVG→PPTX 编译底座
- `openspec/`：OpenSpec 规格、设计与归档文档

## 快速开始

### 1. 初始化 Python 环境

```bash
python3 scripts/bootstrap_env.py
```

Windows 离线安装包（`local-ppt-expert-win-offline-0.1.0.tgz`）解压后可直接以管理员 PowerShell 一键安装渲染器、离线依赖与环境变量：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install_win_offline.ps1
```

**免安装直用（Windows，三文件）**：受限环境无法执行安装脚本时，将三个文件放在同一目录 —— `local-ppt-expert-full-0.1.0.tgz`（纯插件包，DSH 侧装配）、`local-ppt-expert-win-offline-0.1.0.tgz`（约 493 MB 软件包）、`use_ppt_expert.cmd`（外部命令）——然后执行：

```cmd
use_ppt_expert.cmd
```

命令一次性完成：解压软件包 → 依赖装到包内 `.deps`（`pip --no-index --find-links wheels_win64 --target`，不建全局 venv）→ 解出便携 Poppler（`renderers\poppler`）→ 复用已有 LibreOffice 或用 `msiexec /a` 解出便携版（`renderers\libreoffice`，不安装）→ 设置用户级 `PPT_EXPERT_ENGINE_ROOT` / `PPT_EXPERT_PYTHON`（可选 `PPT_EXPERT_SOFFICE` / `PPT_EXPERT_PDFTOPPM` / `PYTHONPATH=.deps`）→ 跑 `preflight` 冒烟。不装 MSI、不改 PATH、不要求管理员。可选参数：`-SessionOnly`、`-SkipSmoke`、`-PythonExe <path>`、`-PackageTar <path>`、`-ForceExtract`。用户级环境变量生效需重启 DSH。命令源码：`scripts/use_offline.ps1`（`scripts/build_use_cmd.py` 生成自包含 `scripts/use_ppt_expert.cmd`）。

### 2. 装配到 DSH Desktop

在 `~/.dsh/profiles/desktop/package.json` 中添加插件依赖并加入 `dsh.profile.bundles`：

```json
{
  "dependencies": {
    "@local/ppt-expert": "link:/path/to/dsh-ppt/plugins/ppt-expert"
  },
  "dsh": {
    "profile": {
      "bundles": ["@local/ppt-expert"]
    }
  }
}
```

同步 Skill 到本机 DSH 目录（与 `plugins/ppt-expert/skills/ppt-expert/SKILL.md` 保持一致）：

```bash
mkdir -p ~/.dsh/skills/ppt-expert
cp .dsh/skills/ppt-expert/SKILL.md ~/.dsh/skills/ppt-expert/SKILL.md
```

如需打包独立 `.tgz` 插件包：

```bash
mkdir -p dist
cd plugins/ppt-expert && npm pack --pack-destination ../../dist
```

> 注：若独立安装 `.tgz` 到外部目录，请设置环境变量 `PPT_EXPERT_ENGINE_ROOT=/path/to/dsh-ppt` 指向引擎根目录。

## 路线图与 Backlog

后续优化统一记录在 [`docs/BACKLOG.md`](docs/BACKLOG.md)。当前封板版本（v7-semantic-truth-mvp）已交付语义真源 MVP（对齐前置并入事实基座、声明式跨页绑定、版式与标题黄灯门、recheck-deck、COM 实验后端、蒸馏侧修复）；下一批重点候选：

- **整篇语义理解闭环**：计划顶层新增 `deck_thesis`（全册主旨）/ `storyline_arc`（论证链），`get-slide-brief` 返回 `deck_context`（全册标题链/核心主张/四表摘要/本页事实），并增加意图对齐黄灯检查——让“模型理解整篇要表达的内容”从隐性上下文变成显式资产与可校验项。
- **离线包免安装直用**（已实现）：三文件 **插件 tar（`local-ppt-expert-full-0.1.0.tgz`）+ 外部 `use_ppt_expert.cmd` + 493 MB 软件包（`local-ppt-expert-win-offline-0.1.0.tgz`）**；`use_ppt_expert.cmd` 一次性解压 + 装配，不装 MSI、不改 PATH、不建全局 venv、不要求管理员（用法见上方“快速开始 → 免安装直用”）。
- 其他延期项：COM 后端真机 E2E、`confirm-template` 机器侧消费 mode 复核清单、recheck 语义读回、Gate 多证据表等，详见 backlog。

## 测试与门禁验证

```bash
.venv/bin/python3 -m unittest tests/test_presets_themes_distill.py tests/test_qa_patch_e2e.py
node --test tests/test_plugin_contract.mjs
.venv/bin/python3 scripts/run_gate.py --run-id verify_gate
.venv/bin/python3 scripts/archive_check.py --require-committed .gate/verify_gate/report.json
```
