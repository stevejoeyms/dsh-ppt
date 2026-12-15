# dsh-plugin-and-packaging Specification

## Purpose
定义 DSH Cordis 薄插件适配器、`SKILL.md` 渐进式披露、`.gate/<runId>/report.json` 门禁报告与本机 DSH Desktop 装配规范。

## Requirements

### Requirement: Thin Cordis Plugin & Progressive-Disclosure Skill
系统 SHALL 提供 `plugins/ppt-expert/`（`package.json`、`cordis.patch.yml`、`index.js`、`skills/ppt-expert/SKILL.md`），其中 `index.js` MUST 保持薄适配器定位（`<= 250` LOC、无业务逻辑、命令白名单、`shell: false`、`PYTHONSAFEPATH=1`、`HOST_EXEC_FAILED` Fail-Closed），并通过 `.dsh/skills/ppt-expert/SKILL.md` 暴露渐进式工作流。

#### Scenario: AC-14 插件工具白名单、独立工作目录解析与 Fail-Closed Python 探测
- **WHEN** 从任意无关工作目录加载 `plugins/ppt-expert/index.js` 并调用 `ppt_expert_exec`（传入合法命令 `list-assets`、非法命令 `rm_all` 或损坏 `pythonBin`）
- **THEN** `list-assets` 成功返回 JSON；非法命令被白名单拒绝；损坏 `pythonBin` 立即返回 `HOST_EXEC_FAILED` 而不静默降级。

### Requirement: Gate Report (`openspec-gate-report-v1`), Archive Check & Local DSH Installation
系统 SHALL 提供 `scripts/run_gate.py`（产出 `.gate/<runId>/report.json`）与 `scripts/archive_check.py`（带拒绝自测），并将 `@local/ppt-expert` 与 `ppt-expert` Skill 打包链接至本机 `~/.dsh/profiles/desktop` 与 `~/.dsh/skills/ppt-expert`。

#### Scenario: AC-15 Gate 报告、归档校验与本机 DSH Profile 装配验证
- **WHEN** 运行 `run_gate.py`、`archive_check.py`（含伪造缺失场景的负例）及本机 `~/.dsh/profiles/desktop` 依赖解析检查
- **THEN** 完整 Gate 生成通过报告；`archive_check` 正确拒绝残缺报告并放行完整报告；`~/.dsh/profiles/desktop/package.json` 与 `node_modules/@local/ppt-expert`、`~/.dsh/skills/ppt-expert/SKILL.md` 全部就位且可解析加载。
