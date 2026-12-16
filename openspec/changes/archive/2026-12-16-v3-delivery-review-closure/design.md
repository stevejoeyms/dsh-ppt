# Design: v3-delivery-review-closure

## 1. 模块边界与无环依赖（YAGNI / 零改 `ppt-master`）

依赖拓扑保持严格有向无环：`security.py`（迁入 `file_sha256`）→ `contracts.py` / `preset_loader.py` → `workflow.py` → `render_preview.py` / `review.py` / `qa_lint.py` / `compiler.py` → `patcher.py` → `delivery.py` → `cli.py`。`third_party/ppt-master` 全量保持只读。

| 模块 | 职责与边界 | 显式不做 |
| --- | --- | --- |
| `render_preview.py` | `RendererBackend` 协议（`probe()`/`render()`）+ `LibreOfficeRenderer`；Pillow 页数/尺寸/分页 Contact Sheet/像素 diff/`blank_suspect`；落盘不可变 `.review/renders/<render_id>/render_report.json` | 不修改 `workflow` 状态机；`render_sha256` 不包含 PDF 字节（规避 LibreOffice 时间戳抖动） |
| `presets/review_rules.yaml` | 评审与闸口唯一真源（SSOT）：`fatal_gates (G1..G6)`、`five_passes`、`categories`、`severities`、`decisions`、`statuses`、`max_soft_findings_per_round: 2`、`cross_platform_targets` | 不污染 `l1_locks.yaml` 现有键值，不改变 `tokens_hash` / `effective_theme_hash` / `base_preset_hash` |
| `review.py` | 评审校验、不可变 `.review/reviews/round_NNN.json`、未决 Finding 结转、指纹振荡检测、V2 `history` 投影 | 不触发渲染或 patch；兼容由 `workflow.save_review_report` 委托 |
| `delivery.py` | 纯只读聚合校验 `evaluate_delivery_gate()`；输出 `evidence_milestone` 与 `delivery_decision` | 零写盘、零 `run_lock`、零 `run_qa_gate()`；不定义写状态的 `DELIVERED` |
| `patcher.py` | `--finding-ids` / `--base-export-sha256` 校验；`svg_patch` 与 `roundtrip_patch` 统一快照 `.review/patches/<patch_id>/`；栈顶前滚 `rollback_review_patch()` | 不允许跳版本任意回滚；回滚绝不递减 `rework_round` 或清空 `op_receipts` |
| `plugins/ppt-expert/index.js` | 白名单新增 `delivery-gate`、`rollback-review-patch`；`execFile` 设超时；`preflightPython` 检 `PIL`；维持 `<= 250` LOC | 不内联回传 PNG/PDF base64；3 份 `SKILL.md` 字节一致 |

## 2. 核心不变量与防漂移（SSOT）

1. **导出与渲染绑定**：`render_sha256 = canonical_sha256({export_sha256, backend_id, pages: [{page_id, png_sha256, width, height}]})`；所有最新指针文件（`render_report.json`、`review_report.json`）均通过与当前 `build_manifest.export_sha256` 及 `render_sha256` 比对实时判定有效性，**绝不原地篡改历史不可变归档**。
2. **状态机正交与防死锁**：`run_state.stage` 继续负责构建/熔断生命周期（`stage="needs_human"` 仅保留给 `rework_round >= cap` 硬熔断）；`delivery_decision`（`PASS | READY_FOR_HUMAN | NEEDS_PATCH | NEEDS_HUMAN | UNVERIFIED`）为只读计算投影，确保发现 `deck_wide` 问题时仍允许回到 `save-plan -> confirm-plan`。
3. **Finding 连续性与防漏审**：每轮 `round_NNN.json` 必须结转上一轮未解决（`open`/`accepted`/`needs_user`）的 Finding（`statuses` 枚举：`open | accepted | patched | resolved | regressed | waived | needs_user | rejected`）；目标页或像素变化页以外的 `unchanged` 页仅在有显式前序绑定哈希时可继承，且修改量化数值或结论时强制复核 `G1`/`G4`；仅当**新增/重开**的 Finding 命中既有 `finding_fingerprint`（经 patch/resolved/rollback 后复发，不含被动结转的 `needs_user`/`rejected`）才触发 `oscillation_detected=true`；`page_id == "deck"` 须绑定实际渲染页 PNG 哈希，且禁止用 `contact-sheet.png` 作为 `G1..G3` 或 `resolved` 的唯一证据。
4. **回滚防环**：`rollback_review_patch` 仅支持当前栈顶补丁（`revision` 与 `export_sha256` 未漂移），通过**前滚新 revision** 恢复代码/模式/导出并重跑 QA，保留已消耗的 `rework_round` 与 `op_receipts`（标记该 `patch_id` 为 `rolled_back`），从根源封死 `patch -> fail -> rollback` 无限循环。
5. **向后兼容边界**：
   - `render-preview` 无 `--required` 且无 `--run-id` 时保持 `ok: true, status: "SKIPPED_NO_RENDERER"`（兼容 `AC-19` / 插件契约 #8）；传 `--required` 且无可用渲染器时，若有 `--run-id` 写入 `UNVERIFIED` 并以 `RENDERER_UNAVAILABLE` Fail-Closed。
   - `save-review-report` 对未带 `--strict` / `schema_version < "2.0"` / 未提供导出与渲染哈希的 v1 调用保留兼容并标记 `delivery_eligible: false`（兼容 `AC-16`）；`delivery-gate` 始终拒绝 `delivery_eligible != true`。
   - `apply-review-patch` 对未传 `--finding-ids` 且无严格绑定要求的既有调用保留兼容（兼容 `AC-10/13/19`）；`origin="user_requested"` 仅旁路 Finding 选择，不旁路 `base_export_sha256`（若提供）、QA 与 `rework_round` 上限。

## 3. 扩展点与写后故障恢复

- **多渲染器扩展**：通过 `_RENDERER_REGISTRY` 注册新后端（如未来 `powerpoint_win` / `wps_headless`），无需修改 `delivery.py` 或 `cli.py`。
- **多模板/多规则包与 V2 UI 前向兼容**：`presets/review_rules.yaml` 预留独立 `rule_pack` 扩展边界供未来 V2 扩展（MVP 保持 `preset_override.yaml` 既有 `AC-02` 严格白名单不变）；`get-run-state` 与 `delivery-gate` 输出增量版本化字段（`history: {renders, reviews, patches}` 与相对路径描述符 `{page_id, path, media_type, sha256}`），并显式以结构化错误上报损坏 `.review` JSON 而非静默吞错。
- **写后故障恢复**：渲染、评审与补丁快照均先写 `.review/...` 临时文件并原子 `os.replace()`；`roundtrip_patch` 与 `svg_patch` 共享原子提交顺序，任何阶段失败均保持活跃导出、`build_manifest` 与 `run_state` 一致。
