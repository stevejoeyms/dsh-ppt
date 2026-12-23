# Spec Delta

## MODIFIED Requirements

### Requirement: Thin Cordis Plugin & Progressive-Disclosure Skill
系统 SHALL 提供 `plugins/ppt-expert/`（兼容 `>=0.2.2-rc.5 || >=0.3.0-rc.1`）与仓库级 Python 依赖清单：`index.js` 保持 `<= 250` LOC 薄适配器（白名单含 `get-slide-brief`、`recall-viz`、`preset-shape`、`sync-icons`、`measure-text`、`recheck-deck` 等，隔离 `--host-workspace` 与 `PYTHONSAFEPATH=1`），`get-asset` 仅放开 `ppt-master` 只读 `references/` 与 `templates/{styles,charts,tables}/`，扩展 `get-run-state`，并保持 3 端 `SKILL.md` 字节一致；`SKILL.md` 工作流 MUST 在模板确认与契约冻结之前包含「主题与背景对齐」阶段（七必问、四张对齐表并入事实基座、退出条件：术语无低置信/时点无空缺/语气样本 ≥3/主题句可复述），并包含 `recheck-deck` 人工改稿重验指引。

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

#### Scenario: AC-62 recheck-deck 白名单转发与对齐阶段 Skill 三端一致
- **WHEN** 通过 `plugins/ppt-expert/index.js` 调用 `recheck-deck`（合法 workspace/run-id/pptx 参数与越界 `--pptx` 路径各一次），并校验 3 份 `SKILL.md` 的字节哈希与对齐阶段内容
- **THEN** 合法调用经白名单转发至 `cli.py` 并返回结构化 JSON；越界路径 Fail-Closed 拒绝；`index.js` 行数仍 `<= 250`；3 份 `SKILL.md` 字节完全一致且均包含「主题与背景对齐」阶段与 `recheck-deck` 指引。
