# Design: v5-reliability-distill-mvp

## 1. 模块边界、无环依赖与 SSOT
保持严格无环拓扑与 **`third_party/ppt-master` 100% 只读**，消除 `sys.modules` 嗅探与延迟导入循环：
`errors.py` → `security.py` → `runtime_paths.py` → `attestation.py` / `run_state.py` → `preflight.py` → `distill_geometry.py` / `distill_style.py` / `template_health.py` / `template_registry.py` → `distill.py` / `contracts.py` → `facts.py` → `workflow.py` → `rework_evidence.py` → `patcher.py` / `render_preview.py` / `review.py` / `delivery.py` → `cli.py`。

| 模块 | 唯一职责 | SSOT 唯一权威归属 | 显式不做 |
| --- | --- | --- | --- |
| `runtime_paths.py` | 分层模板根（只读 builtin + 可写 dataRoot）、`stagingRoot` 同卷校验、`worst_relative=200` 真实嵌套写探针 | 路径解析与分层发现 | 不改注册表、不建 Junction |
| `attestation.py` | 统一确认原语 `{subject_kind, subject_sha256, revision, approver_channel, ack_codes}`；工具返回不回传 token | 人工确认记录与校验 | 不允许空 ack 豁免警告 |
| `run_state.py` | `run_dir_for`、`run_lock`、`load_run_state`、`save_run_state` | 运行态锁与读写 | 不耦合业务逻辑 |
| `preflight.py` | 生效运行时配置的 Python/`._pth`/依赖/`attribution_guard`/渲染器/CJK 字体/平台感知路径探活 | 运行时能力 `checks[]` | POSIX 不强阻 240 预算 |
| `plugins/ppt-expert/runtime.js` | 候选发现、`._pth` 诊断、逐候选 stderr、注入 `config.dataRoot`/`stagingRoot` | 插件运行时诊断 | 显式 `pythonBin` 不静默回退 |
| `distill_geometry.py` / `distill_style.py` | `stat` 先行体积与预算拦截、跨 master 几何族、代表页 SVG、OOXML 色频/WCAG/字体降级 | 几何与样式测量 | 不调用 LLM/VLM |
| `template_health.py` / `template_registry.py` | `template_health.png`（页眉印 token 与 `thumbnails_rendered`）、`review_pending`/`production_ready`/`rejected`/`legacy_v4` 状态推导 | 模板健康证明与状态 | 不在 registry 存双真源状态 |
| `facts.py` | `quantitative`/`qualitative`/`threshold` 事实、`save-fact-base`、`confirm-fact-base` | 权威事实与绑定 | v5 run 删文件仍阻断 |
| `rework_evidence.py` | `NO_OP_PATCH`（含 XML C14N）、以 finding `evidence_png_sha256` 为锚点做像素 diff（含 `INCOMPARABLE`） | 补丁与像素变化证据 | 不依赖“最近一次渲染”启发式 |

## 2. 核心状态机与不变量

1. **分层模板根与平台感知路径预算**：
   - 模板分**内置只读层**（`engine_root/templates`）与**可写数据层**（`data_root/templates`）；`resolve_template_dir`、`list-assets`、`get-asset` 优先查数据层并合并内置层，确保设置 `PPT_EXPERT_DATA_ROOT` 后 `corp-default` 仍可用。`template_shell` 记录 `template_root_kind`（`builtin` | `data`）。
   - `worst_relative_len` 标定为 `200`（覆盖上游 `.generated.convert/generated/images/source-object-previews/semantic-table-preview-<64hex>.svg`），对暂存根与最终发布目标均执行等长真实嵌套 mkdir/write/rename 探针；`win32`（或显式测试开关）超 `240` UTF-16 阻断 `PATH_BUDGET_EXCEEDED`，POSIX 给 `WARN`。
2. **0-Token 蒸馏（Scheme B）与人工确认门**：
   - 明确采用 **Scheme B（0 页纯净母版壳 + 代表页 SVG/PNG 参考库）**：`distill_report.json` 分别输出 `source_slide_count`、`clean_template_slide_count`（用 `python-pptx` 重开实数）、`layout_instance_count`、`geometry_family_count`、`representative_page_count`、`thumbnails_rendered`（`k/n`）。
   - 新模板蒸馏后为 `review_pending`；工具返回 JSON **不回传 `review_token`**（仅渲染于 `template_health.png` 页眉供人查看）。`confirm-template` 校验 `thumbnails_rendered > 0`（无头测试标记除外）且所有警告已被 `--ack` 覆盖（否则 `UNACKED_WARNINGS`），通过后写入 `template_review.json` 晋升 `production_ready`；支持 `reject-template` 进入 `rejected`。
   - `legacy_v4` 仅对显式内置 allowlist（`corp-default` 及其固定 `tokens_hash`）开放，新模板不可降级逃逸。
3. **v5 强制事实门（含定性/阈值）**：
   - `init-run` 写入 `run_schema: "5.0"`、`fact_gate: "required"`（仅无该标记的既有 v4 夹具兼容豁免）。v5 run 缺失或删除 `fact_base.json` 时 `confirm-plan` 阻断 `FACT_BASE_NOT_CONFIRMED`。
   - `facts[]` 支持 `kind: quantitative | qualitative | threshold`、`comparator`、`allowed_wording[]`。`save-fact-base` 不在工具返回值中回传 `review_token`。
4. **Finding 锚定返工证据链**：
   - `apply-review-patch` 先校验 `caller_op_id`，再对原始字节与 XML C14N 比对拦截 `NO_OP_PATCH`。
   - `save-review-report --strict` 对每条 `status == "resolved"` 的视觉 finding，校验当前页 `png_sha256 != finding.evidence_png_sha256` 且对比该 finding 原渲染图的像素 diff 为已变化（渲染器 `backend_id`/dpi 不一致判 `INCOMPARABLE` 并阻断），彻底封堵“渲染两次”与“重编译绕过”。
