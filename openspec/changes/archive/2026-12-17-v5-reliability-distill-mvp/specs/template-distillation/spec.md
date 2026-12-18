## ADDED Requirements

### Requirement: 0-Token Deterministic Distillation Fidelity
系统 SHALL 在打开大文件前及调用 `third_party/ppt-master` 前执行输入预算校验（`<= 128 MiB`、`<= 20` 页、`<= 4` master、`<= 64` layouts），通过纯确定性 0-Token 算法生成跨母版 `geometry_families`（保留 `layout_instances`）、OOXML 真实用色与 WCAG 对比度统计、字体降级清单、最多 6 页代表页 SVG（并绑定入 `visual_references`）与单张 `template_health.png`。

#### Scenario: AC-34 超预算输入零副作用拦截与跨母版几何去重/用色字体测量
- **WHEN** 向 `distill` 提交超过 128 MiB、20 页、4 个 master 或 64 个 layout 的 PPTX，以及包含多母版相同/角色互换版式与真实主题色/非主题色/降级字体的合法模板
- **THEN** 超限输入在调用上游前以 `SOURCE_BUDGET_EXCEEDED` 零副作用拒绝；合法模板精确产出不含 `master_index` 的 `geometry_families`（角色互换保持独立）、`observed_colors`、`font_downgrades`、`representative_pages`（`<= 6` 含 `representative_svg`）及 `template_health.png`。

#### Scenario: AC-39 `clean_template` 实测页数与三指标分离
- **WHEN** 对合法模板完成蒸馏并检查 `distill_report.json`
- **THEN** 报告明确分离 `source_slide_count`、`clean_template_slide_count`（重开 `clean_template.pptx` 实测 `0` 页纯净母版壳）与 `layout_instance_count`，不再以源文件页数冒充可用样例页数。

### Requirement: Unified Human Template Attestation & Legacy Allowlist
新蒸馏模板 SHALL 处于 `review_pending`（`selectable: false`），工具返回 JSON MUST NOT 回传确认 `review_token`；经 `confirm-template`（要求 `thumbnails_rendered > 0` 且覆盖所有警告 `--ack`）写入 `template_review.json` 晋升 `production_ready` 后方可用于 `freeze-contract`/`init-run`，支持 `reject-template` 置为 `rejected`；`legacy_v4` 仅对显式内置 allowlist 开放。

#### Scenario: AC-35 模板确认门、警告 Ack、`--force` 回滚与 `legacy_v4` Allowlist
- **WHEN** 对未确认模板执行 `init-run`/`freeze-contract`、对有警告模板未传 `--ack` 执行 `confirm-template`、执行 `reject-template`、传入有效 token 与 `--ack` 确认后 `init-run`、执行失败的 `distill --force`，以及使用 `corp-default`
- **THEN** 未确认、缺 `--ack` 与 `rejected` 模板均零副作用拒绝；确认后晋升 `production_ready`；失败的 `--force` 完整回滚；`corp-default` 按内置 allowlist 兼容可用，且未在 allowlist 的条目无法靠删除字段降级为 `legacy_v4`。

#### Scenario: AC-43 工具返回结果不回传人工确认 Token
- **WHEN** 通过 CLI 或插件调用 `distill` 与 `save-fact-base`
- **THEN** 返回的 JSON 载荷中不包含 `review_token` 明文字段（仅通过面向人工的 `template_health.png` 页眉或人工通道展示）。
