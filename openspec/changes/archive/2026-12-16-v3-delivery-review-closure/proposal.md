# Proposal: v3-delivery-review-closure

> **威胁模型**：`T1 单人本机受信任环境`（macOS / Windows DSH Desktop 本机工作区与 Cordis 插件进程，输入 PPTX/YAML/JSON 可能存在格式错误、哈希陈旧或非隔离自检，禁止修改 `third_party/ppt-master`）。
> **可观测结果**：将当前仅停留在确定性 QA 通过（`stage="ready"`）的流程升级为「强制最终 PPTX 渲染证据 → 版本化隔离盲审与 G1–G6 结构化判定 → Finding 绑定返修与栈顶回滚 → 只读无副作用 `delivery-gate` 终验」闭环，同时保持 `AC-01..AC-20` 与无渲染器环境向后兼容。
> **Out of Scope**：不修改 `third_party/ppt-master`；不做多 Agent VLM 评审团投票、每轮 27/54/237 项全量 VLM 检查、自训视觉评分模型、`.NET OpenXmlValidator` 容器、自动字体嵌入或 Win/Mac/WPS 真机自动化循环。

## Why

当前 `dsh-ppt-expert` 的主链在 `qa-gate` 通过后即标记 `stage="ready"`，但存在 4 个交付闭环缺口：
1. `render-preview` 为可选且未绑定 `run_id` / `revision` / `export_sha256` / 逐页 PNG 哈希与 Contact Sheet；
2. `save-review-report` 直接覆盖单份 `review_report.json`，未强制校验 `qa_passed`、render 哈希一致、`G1–G6` / 5 遍快扫与非隔离上限；
3. 缺少只读 `delivery-gate` 统一聚合 QA、渲染、盲审、未决 Finding 与防振荡状态；
4. `apply-review-patch` 未绑定具体 `finding_id` 与 `base_export_sha256`，且 `roundtrip_patch` 缺少快照回滚能力。

## What Changes

1. **P0-1 强制最终渲染证据与可插拔渲染后端**（`render_preview.py`、`security.py`、`cli.py`）：引入 `RendererBackend` 协议与 `LibreOfficeRenderer`（支持 `--required`、`--run-id`、`--contact-sheet`、CJK 安全临时路径、进程组超时查杀与独立 profile）；复用已固定依赖 `pillow` 完成页数/尺寸/分页 Contact Sheet/像素 diff 与 `blank_suspect` 诊断；生成不可变 `.review/renders/<render_id>/render_report.json`（`render_sha256` 不含易变 PDF 时间戳）。
2. **P0-2 可扩展评审规则包与版本化盲审闭环**（`presets/review_rules.yaml`、`review.py`、`workflow.py`、`contracts.py`）：将 `G1–G6`、5 遍快扫、`categories`/`severities`/`decisions`/`statuses` 抽离至 `presets/review_rules.yaml` SSOT；新增 `review.py` 维护 `.review/reviews/round_NNN.json` 不可变轮次归档、未决 Finding 结转、严格哈希与逐页 PNG 证据绑定、振荡检测及 V2 UI 历史投影。
3. **P0-3 无状态只读交付闸口**（`delivery.py`、`cli.py`）：纯只读计算 `evidence_milestone` 与 `delivery_decision`（`PASS | READY_FOR_HUMAN | NEEDS_PATCH | NEEDS_HUMAN | UNVERIFIED`），不写盘、不改 `run_state.stage`、不调用 `run_qa_gate()`，通过快照前后比对防止并发读取漂移。
4. **P0-4 Finding 绑定返修、双通道快照与栈顶前滚回滚**（`patcher.py`、`workflow.py`、`plugins/ppt-expert/index.js`、3 份 `SKILL.md`）：`apply-review-patch` 支持 `--finding-ids` / `--base-export-sha256` 校验与软问题上限 `<= 2`；为 `svg_patch` 与 `roundtrip_patch` 均落盘 `.review/patches/<patch_id>/` 快照；新增 `rollback-review-patch`（栈顶前滚、不递减 `rework_round`、不清空 `op_receipts`）；更新插件白名单与技能说明。
