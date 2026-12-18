## ADDED Requirements

### Requirement: Runtime Path Budget, Layered Template Roots & Fail-Fast Preflight
系统 SHALL 将模板分为内置只读层与可写数据层（`PPT_EXPERT_DATA_ROOT` / 插件 `config.dataRoot`），支持同卷 `PPT_EXPERT_STAGING_ROOT` / `config.stagingRoot` 与 `worst_relative=200` 真实嵌套写探针（`win32` 超 240 阻断、POSIX 警告），并通过 `preflight` 与 `plugins/ppt-expert/runtime.js` 一次性探活 Python/`._pth`/依赖/`attribution_guard`/渲染器/中文字体，显式错误 `pythonBin` 不静默回退；`index.js` 保持 `<= 250` LOC 且三端 `SKILL.md` 字节一致。

#### Scenario: AC-33 嵌入式 Python 隔离识别、跨卷/超预算嵌套探针与 Preflight 探活
- **WHEN** `runtime.js` 或 `preflight` 遇到模拟 `python*._pth` 隔离的解释器、显式错误的 `pythonBin`、跨卷 `PPT_EXPERT_STAGING_ROOT` 或在 `win32`/强制预算模式下超过 240 字符嵌套探针的路径
- **THEN** 插件返回带逐候选具体错误与 `PYTHON_EMBEDDED_PTH` 诊断的 `HOST_EXEC_FAILED`（显式 `pythonBin` 不回退），引擎以 `STAGING_CROSS_VOLUME` / `PATH_BUDGET_EXCEEDED` 零副作用拒绝，并在正常短路径环境下通过真实嵌套写探针返回 `checks[]`。

#### Scenario: AC-40 分层模板根合并与 `get-asset` 跨层可见性
- **WHEN** 配置自定义 `PPT_EXPERT_DATA_ROOT` 并注册新模板后，分别调用 `list-assets`、`get-asset`、与 `init-run` 引用内置 `corp-default` 及数据层新模板
- **THEN** `corp-default` 仍作为内置只读层模板可用，数据层新模板对 `list-assets` 与 `get-asset` 可见，且 `design_contract.json` 准确记录 `template_root_kind`（`builtin` | `data`）。
