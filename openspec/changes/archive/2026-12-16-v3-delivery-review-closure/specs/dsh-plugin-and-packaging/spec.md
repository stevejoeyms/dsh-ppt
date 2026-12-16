## MODIFIED Requirements

### Requirement: Thin Cordis Plugin & Progressive-Disclosure Skill
系统 SHALL 提供 `plugins/ppt-expert/`（兼容 `>=0.2.2-rc.5 || >=0.3.0-rc.1`）与仓库级 Python 依赖清单，`index.js` 保持 `<= 250` LOC 薄适配器（白名单含 `save-review-report`、`render-preview`、`delivery-gate` 与 `rollback-review-patch`，支持 `--host-workspace` 隔离、`PYTHONSAFEPATH=1`、`shell: false`、`execFile` 超时护栏及 `PIL` 预检），扩展 `get-run-state` 返回 `history` 与 `delivery_decision`（损坏归档显式报错），并保持 3 处 `SKILL.md` 字节一致。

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
