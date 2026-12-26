# Delta Spec: dsh-plugin-and-packaging

## ADDED Requirements

### Requirement: COM 实验后端交付隔离、统一渲染器发现与离线包零污染闭环
系统 SHALL 禁止 `auto` 模式选择 `experimental=True` 后端，显式 COM 渲染报告 MUST 标记 `experimental: true, delivery_eligible: false` 且被 `delivery-gate` 拒绝，PID 快照失败 MUST 禁止清理 `POWERPNT`；`preflight` 与 `render_preview` MUST 共用 `runtime_paths` 发现服务且 `preflight` 失败退出码 MUST 非零；`runtime.js` MUST 自动挂载包内 `.deps`，`use_offline.ps1` MUST NOT 写用户级 `PYTHONPATH`；`run_gate.py` 离线包审计 MUST 覆盖 `locale/*.json`；三端 `SKILL.md` MUST 同步更新并保持字节一致。

#### Scenario: AC-67 COM 隔离、preflight 非零退出、.deps 自动挂载与 locale 审计
- **WHEN** `backend="auto"` 无 LibreOffice 时、显式 COM 报告送入 `delivery-gate`、`preflight` 阻断失败、`runtime.js` 探测含 `.deps` 的包目录、或离线包缺失 `locale/zh.json`
- **THEN** `auto` 不回落 COM；`delivery-gate` 绝不放行 COM 报告；`preflight` CLI 退出码为 `1`；`runtime.js` 自动拼入 `.deps` 且 `use_offline.ps1` 不写用户级 `PYTHONPATH`；`run_gate.py` 审计检出缺失 locale 并失败；`index.js <= 250 LOC` 且 `third_party/ppt-master` 字节零修改。
