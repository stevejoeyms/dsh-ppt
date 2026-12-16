## MODIFIED Requirements

### Requirement: Thin Cordis Plugin & Progressive-Disclosure Skill
系统 SHALL 提供 `plugins/ppt-expert/`（`package.json` 兼容 DSH `>=0.2.2-rc.5 || >=0.3.0-rc.1`、`cordis.patch.yml`、`index.js`、`skills/ppt-expert/SKILL.md`）及仓库级 Python 依赖清单（`pyproject.toml`、`requirements.txt`、`scripts/bootstrap_env.py`），其中 `index.js` MUST 保持薄适配器定位（`<= 250` LOC、命令白名单含 `unpack-roundtrip`/`get-asset`、传递宿主授权 `--workspace-root`、支持 `PPT_EXPERT_ENGINE_ROOT` 与 macOS `Contents/Resources/` 探测、`ctx.inject` 订阅 `tools`、`shell: false`、`PYTHONSAFEPATH=1`、`HOST_EXEC_FAILED` Fail-Closed），CLI 统一输出结构化 JSON 错误，并通过 `SKILL.md` 暴露完整参数契约与 `svg_font_family` 指引。

#### Scenario: AC-14 插件工具白名单、独立工作目录解析与 Fail-Closed Python 探测
- **WHEN** 从任意无关工作目录加载 `plugins/ppt-expert/index.js` 并调用 `ppt_expert_exec`（传入合法命令 `list-assets`、非法命令 `rm_all` 或损坏 `pythonBin`）
- **THEN** `list-assets` 成功返回 JSON；非法命令被白名单拒绝；损坏 `pythonBin` 立即返回 `HOST_EXEC_FAILED` 而不静默降级。

#### Scenario: Root Python packaging and structured CLI error containment
- **WHEN** `runEngineCli` or `cli.py` receives malformed inline JSON or an invalid path outside the authorized workspace
- **THEN** `cli.py` returns a structured JSON error (exit non-zero, no traceback)
- **AND** `pyproject.toml`, `requirements.txt`, and `scripts/bootstrap_env.py` declare and bootstrap all pinned Python dependencies.

### Requirement: Gate Report (`openspec-gate-report-v1`), Archive Check & Local DSH Installation
系统 SHALL 提供 `scripts/run_gate.py`（产出 `.gate/<runId>/report.json`）与 `scripts/archive_check.py`（带拒绝自测），将 `AC-01..AC-15` 映射到具体测试证据，把 `ppt_expert_engine/`、`presets/`、`themes/`、`plugins/`、`tests/`、`scripts/`、`openspec/specs/` 与依赖清单纳入树摘要，拒绝 `UNCOMMITTED` 发布认证，并将 `@local/ppt-expert` 与 `ppt-expert` Skill 打包链接至本机 `~/.dsh/profiles/desktop` 与 `~/.dsh/skills/ppt-expert`。

#### Scenario: AC-15 Gate 报告、归档校验与本机 DSH Profile 装配验证
- **WHEN** 运行 `run_gate.py`、`archive_check.py`（含伪造缺失场景的负例）及本机 `~/.dsh/profiles/desktop` 依赖解析检查
- **THEN** 完整 Gate 生成通过报告；`archive_check` 正确拒绝残缺报告或 `UNCOMMITTED` 状态并放行完整报告；`~/.dsh/profiles/desktop/package.json` 与 `node_modules/@local/ppt-expert`、`~/.dsh/skills/ppt-expert/SKILL.md` 全部就位且可解析加载。
