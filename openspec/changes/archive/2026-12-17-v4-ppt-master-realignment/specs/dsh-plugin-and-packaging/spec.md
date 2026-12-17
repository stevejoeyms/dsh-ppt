## MODIFIED Requirements

### Requirement: Thin Cordis Plugin & Progressive-Disclosure Skill
系统 SHALL 提供 `plugins/ppt-expert/`（兼容 `>=0.2.2-rc.5 || >=0.3.0-rc.1`）与仓库级 Python 依赖清单，`index.js` 保持 `<= 250` LOC 薄适配器（白名单含 `save-review-report`、`render-preview`、`delivery-gate`、`rollback-review-patch` 以及 `get-slide-brief`、`recall-viz`、`preset-shape`、`sync-icons`、`measure-text`，支持 `--host-workspace` 隔离、`PYTHONSAFEPATH=1`、`shell: false`、`execFile` 超时护栏及 `PIL` 预检），`get-asset` 只读白名单放开 `third_party/ppt-master/skills/ppt-master/references/` 与 `third_party/ppt-master/skills/ppt-master/templates/{styles,charts,tables}/`（严禁 `scripts/`），扩展 `get-run-state` 返回 `history` 与 `delivery_decision`（损坏归档显式报错），并保持 3 处 `SKILL.md` 字节一致。

#### Scenario: AC-14 插件工具白名单、独立工作目录解析与 Fail-Closed Python 探测
- **WHEN** 从任意无关工作目录加载 `plugins/ppt-expert/index.js` 并调用 `ppt_expert_exec`（传入合法命令 `list-assets`、非法命令 `rm_all` 或损坏 `pythonBin`）
- **THEN** `list-assets` 成功返回 JSON；非法命令被白名单拒绝；损坏 `pythonBin` 立即返回 `HOST_EXEC_FAILED` 而不静默降级。

#### Scenario: Root Python packaging and structured CLI error containment
- **WHEN** `runEngineCli` or `cli.py` receives malformed inline JSON or an invalid path outside the authorized workspace
- **THEN** `cli.py` returns a structured JSON error (exit non-zero, no traceback)
- **AND** `pyproject.toml`, `requirements.txt`, and `scripts/bootstrap_env.py` declare and bootstrap all pinned Python dependencies.

#### Scenario: AC-25 插件白名单扩展、Skill 三端一致与损坏归档显式报错
- **WHEN** 通过 `plugins/ppt-expert/index.js` 调用 `delivery-gate` 与 `rollback-review-patch`，检查 `index.js` 行数与 3 份 `SKILL.md` 字节一致性，以及在 `.review/reviews/` 中注入损坏 JSON 后调用 `get-run-state`
- **THEN** `delivery-gate` 与 `rollback-review-patch` 通过白名单校验并成功转发至 `cli.py`；`index.js` 行数 `<= 250` 且 3 份 `SKILL.md` 字节完全一致；`get-run-state` 对损坏归档以结构化 `EngineError`（非零退出码、无堆栈泄露）拒绝而非静默忽略。

#### Scenario: AC-31 只读资产白名单、ppt-master 工具箱暴露与三端 SKILL 字节一致
- **WHEN** 通过 `ppt_expert_exec` / `cli.py` 请求 `get-asset --path third_party/ppt-master/skills/ppt-master/references/executor-chart.md`、调用 `recall-viz`/`preset-shape`/`measure-text`、以及尝试越权读取 `../../etc/passwd` 或 `ppt_expert_engine/` 源码
- **THEN** 白名单资产与工具箱子命令正常返回结构化 JSON，`plugins/ppt-expert/index.js` 行数 `<= 250`，三份 `SKILL.md` 字节哈希完全一致，且越权路径 MUST 以 `INVALID_PATH` 或 `ASSET_NOT_ALLOWED` 拒绝。

### Requirement: Gate Report (`openspec-gate-report-v1`), Archive Check & Local DSH Installation
系统 SHALL 提供 `scripts/run_gate.py` 与 `scripts/archive_check.py`，校验 `AC-01..AC-32` 证据、含 `templates/**` 与 `third_party/ppt-master/**` 的树摘要、自有载荷全 ASCII 路径（不阻断用户中文路径）、`SKILL.md` 三端一致、Windows 离线包无 AGPL `PyMuPDF` / `playwright` 依赖、必需步骤集与 `--require-committed` `HEAD` 一致，并完成本机 DSH 装配。

#### Scenario: AC-15 Gate 报告、归档校验与本机 DSH Profile 装配验证
- **WHEN** 运行 `run_gate.py`、`archive_check.py`（含伪造缺失场景的负例）及本机 `~/.dsh/profiles/desktop` 依赖解析检查
- **THEN** 完整 Gate 生成通过报告；`archive_check` 正确拒绝残缺报告或 `UNCOMMITTED` 状态并放行完整报告；`~/.dsh/profiles/desktop/package.json` 与 `node_modules/@local/ppt-expert`、`~/.dsh/skills/ppt-expert/SKILL.md` 全部就位且可解析加载。

#### Scenario: AC-20 发布门校验载荷 ASCII、双副本 Skill 一致性与拒绝残缺步骤报告
- **WHEN** 运行 `run_gate.py` 与 `archive_check.py`，并对 `archive_check.py` 注入缺失必需步骤（如仅 1 个 step）、`head` 与当前 `HEAD` 不一致、双副本 `SKILL.md` 不一致或自有发布载荷含非 ASCII 路径的负例（同时验证用户中文工作区/输入 PPTX 路径仍被允许）
- **THEN** 真实门禁通过并验证自有发布载荷全 ASCII、扩展树摘要与 `SKILL.md` 双副本字节一致；任一负例（残缺步骤、`HEAD` 不匹配、Skill 不一致、载荷非 ASCII）MUST 被 `archive_check.py` 显式拒绝（exit 2），而用户中文工作区/输入 PPTX 不被阻断。

#### Scenario: AC-32 离线依赖边界审计与全量门禁闭环
- **WHEN** 运行 `scripts/run_gate.py`、`scripts/archive_check.py` 及 Windows 离线包依赖审计
- **THEN** 全部单测、插件契约测试与真实 PPTX E2E 场景 `PASS`，`wheels_win64/` 不包含 `PyMuPDF`/`fitz`/`playwright`，`third_party/ppt-master` `git diff` 为空，产出 `.gate/<runId>/report.json`。
