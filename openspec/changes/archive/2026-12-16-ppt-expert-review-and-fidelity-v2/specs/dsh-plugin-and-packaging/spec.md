# dsh-plugin-and-packaging Specification Delta

## MODIFIED Requirements

### Requirement: Thin Cordis Plugin & Progressive-Disclosure Skill
系统 SHALL 提供 `plugins/ppt-expert/`（兼容 `>=0.2.2-rc.5 || >=0.3.0-rc.1`）及仓库级 Python 依赖清单（`pyproject.toml`、`requirements.txt`、`scripts/bootstrap_env.py`），`index.js` 保持薄适配器（`<= 250` LOC、白名单含 `save-review-report` 与 `render-preview`、`--host-workspace` 隔离、`Contents/Resources/` 与 `PPT_EXPERT_ENGINE_ROOT` 探测、`shell: false`、`PYTHONSAFEPATH=1`、`HOST_EXEC_FAILED`），CLI 返回结构化 JSON 错误，并通过 `SKILL.md`（保持 `.dsh/skills/ppt-expert/SKILL.md`、`plugins/ppt-expert/skills/ppt-expert/SKILL.md` 与本机 `~/.dsh/skills/ppt-expert/SKILL.md` 同步）暴露完整契约。

#### Scenario: AC-14 插件工具白名单、独立工作目录解析与 Fail-Closed Python 探测
- **WHEN** 从任意无关工作目录加载 `plugins/ppt-expert/index.js` 并调用 `ppt_expert_exec`（传入合法命令 `list-assets`、非法命令 `rm_all` 或损坏 `pythonBin`）
- **THEN** `list-assets` 成功返回 JSON；非法命令被白名单拒绝；损坏 `pythonBin` 立即返回 `HOST_EXEC_FAILED` 而不静默降级。

#### Scenario: Root Python packaging and structured CLI error containment
- **WHEN** `runEngineCli` or `cli.py` receives malformed inline JSON or an invalid path outside the authorized workspace
- **THEN** `cli.py` returns a structured JSON error (exit non-zero, no traceback)
- **AND** `pyproject.toml`, `requirements.txt`, and `scripts/bootstrap_env.py` declare and bootstrap all pinned Python dependencies.

### Requirement: Gate Report (`openspec-gate-report-v1`), Archive Check & Local DSH Installation
系统 SHALL 提供 `scripts/run_gate.py`（产出 `.gate/<runId>/report.json`）与 `scripts/archive_check.py`（带拒绝自测），将 `AC-01..AC-20` 映射到具体测试证据，把 `ppt_expert_engine/`、`presets/`、`themes/`、`plugins/`、`tests/`、`scripts/`、`openspec/specs/`、`templates/**`、`third_party/ppt-master/**`（忽略 `__pycache__`/`.pyc`）与依赖清单纳入树摘要，校验自有发布载荷（`templates/`、`themes/`、`presets/`、`plugins/`、`.dsh/`）全 ASCII 路径（不阻断用户中文工作区/输入文件）、双副本 `SKILL.md` 字节一致性、必需步骤集完整性及 `--require-committed` 下 `report.head == git HEAD`，拒绝 `UNCOMMITTED` 发布认证，并将 `@local/ppt-expert` 与 `ppt-expert` Skill 打包链接至本机 `~/.dsh/profiles/desktop` 与 `~/.dsh/skills/ppt-expert`。

#### Scenario: AC-15 Gate 报告、归档校验与本机 DSH Profile 装配验证
- **WHEN** 运行 `run_gate.py`、`archive_check.py`（含伪造缺失场景的负例）及本机 `~/.dsh/profiles/desktop` 依赖解析检查
- **THEN** 完整 Gate 生成通过报告；`archive_check` 正确拒绝残缺报告或 `UNCOMMITTED` 状态并放行完整报告；`~/.dsh/profiles/desktop/package.json` 与 `node_modules/@local/ppt-expert`、`~/.dsh/skills/ppt-expert/SKILL.md` 全部就位且可解析加载。

#### Scenario: AC-20 发布门校验载荷 ASCII、双副本 Skill 一致性与拒绝残缺步骤报告
- **WHEN** 运行 `run_gate.py` 与 `archive_check.py`，并对 `archive_check.py` 注入缺失必需步骤（如仅 1 个 step）、`head` 与当前 `HEAD` 不一致、双副本 `SKILL.md` 不一致或自有发布载荷含非 ASCII 路径的负例（同时验证用户中文工作区/输入 PPTX 路径仍被允许）
- **THEN** 真实门禁通过并验证自有发布载荷全 ASCII、扩展树摘要与 `SKILL.md` 双副本字节一致；任一负例（残缺步骤、`HEAD` 不匹配、Skill 不一致、载荷非 ASCII）MUST 被 `archive_check.py` 显式拒绝（exit 2），而用户中文工作区/输入 PPTX 不被阻断。
