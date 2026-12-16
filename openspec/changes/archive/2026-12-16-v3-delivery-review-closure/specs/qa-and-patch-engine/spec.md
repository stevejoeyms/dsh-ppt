## ADDED Requirements

### Requirement: Required Final Render Evidence & Pluggable Renderer Backend
系统 SHALL 通过 `ppt_expert_engine/render_preview.py` 提供 `RendererBackend` 协议与 `LibreOfficeRenderer`（隔离 profile、CJK 安全路径、进程组超时查杀与 stale PNG 清理），在 `--run-id --required`（`--pptx` 可选且须与 `build_manifest` 一致）下生成页数/尺寸/分页 Contact Sheet/Advisory `blank_suspect` 校验、不可变 `.review/renders/<render_id>/render_report.json`（`render_sha256` 排除 PDF 时间戳）及 `diff_render_pages`；无 `--required` 保持 `SKIPPED_NO_RENDERER`，无渲染器传 `--required` MUST 落盘 `UNVERIFIED` 并以 `RENDERER_UNAVAILABLE` 拒绝。

#### Scenario: AC-21 强制最终渲染绑定、无渲染器 Fail-Closed 与页变化 Diff
- **WHEN** 在无可用渲染器下调用 `render-preview --workspace <dir> --run-id <id> --required`；随后在模拟渲染后端下对已构建运行调用 `render-preview --workspace <dir> --run-id <id> --required --contact-sheet`，再修改其中 1 页并重建渲染
- **THEN** 无渲染器 `--required` MUST 写入 `status="UNVERIFIED"`、`delivery_eligible=false` 的 `render_report.json` 并返回 `RENDERER_UNAVAILABLE`（非零退出码）；模拟渲染通过时产出不可变 `.review/renders/<render_id>/render_report.json`、Contact Sheet 与 `pages` 映射，两次相同 PPTX 渲染的 `render_sha256` 保持稳定；修改单页后 `diff_render_pages` 准确识别 `changed_pages` 与 `unchanged_pages`，且不要求修改 `third_party/ppt-master`。

### Requirement: Read-Only Stateless Delivery Gate
系统 SHALL 新增纯只读模块 `ppt_expert_engine/delivery.py` 与 CLI 命令 `delivery-gate`（`--workspace <dir> --run-id <id>`），在不写任何磁盘文件、不获取写锁、不修改 `run_state.stage` 且不调用 `run_qa_gate()` 的前提下，交叉核验当前 `run_state.json`、`build_manifest.json`、`qa_report.json`、`render_report.json` 与 `review_report.json` 的哈希与状态（含调用前后 `run_state.json` 快照一致检测），输出正交的 `evidence_milestone`（`QA_READY | RENDERED | REVIEW_PASS | DELIVERABLE`）与 `delivery_decision`（`PASS | READY_FOR_HUMAN | NEEDS_PATCH | NEEDS_HUMAN | UNVERIFIED`）。

#### Scenario: AC-22 只读 Delivery Gate 精确拦截陈旧渲染/非隔离自检/未决高危缺陷并放行闭环
- **WHEN** 分别在（a）仅有 QA PASS 无渲染或 v1 非绑定评审（`delivery_eligible != true`）、（b）渲染通过但 `is_isolated=false` 评审通过、（c）补丁重建后未重新渲染导致 `render_report` 哈希过期、（d）存在未解决 `fatal`/`high`/`accept` 缺陷（轮次未满 vs 已满 `max_rework_rounds`）或 `needs_user`/`oscillation_detected`、（e）隔离渲染+隔离盲审全部 `PASS` 且无未决阻断缺陷时调用 `delivery-gate`
- **THEN** （a）与（c）MUST 返回 `UNVERIFIED`；（b）返回 `READY_FOR_HUMAN`（`evidence_milestone="REVIEW_PASS"`）；（d）轮次未满且无 `needs_user`/振荡时返回 `NEEDS_PATCH`，轮次已满或含 `needs_user`/振荡时返回 `NEEDS_HUMAN`；（e）返回 `PASS`（`evidence_milestone="DELIVERABLE"`）；所有调用前后工作区文件与 `run_state.stage` 保持零写入。

### Requirement: Finding-Bound Patch, Dual-Lane Snapshot & Roll-Forward Stack-Top Rollback
系统 SHALL 强化 `ppt_expert_engine/patcher.py`：传入 `--finding-ids` 或 `--base-export-sha256`（或 `origin="finding_bound"`）时校验所选 Finding 为 `accept`、禁止 `deck_wide`（`page_id == "deck"` 或 `scope == "deck_wide"` 返回 `DECK_WIDE_REQUIRES_REPLAN`）、限制单轮软缺陷 `<= 2`（SSOT `review_rules.yaml`）并核验 `base_export_sha256`（`user_requested` 仅旁路 Finding 选择）；为双通道均增量落盘 `.review/patches/<patch_id>/` 快照（保留既有 `.review/backup/` 与 `.review/roundtrip_*/` 兼容）并提供栈顶前滚 `rollback-review-patch`（不递减 `rework_round`、不清空 `op_receipts`）。

#### Scenario: AC-23 Finding 绑定校验、Roundtrip 快照栈顶前滚回滚与防死循环
- **WHEN** （a）向 `apply-review-patch` 提交 `decision="reject"` 的 `finding_id`、超过 2 个软缺陷、`deck_wide` 缺陷或过期的 `--base-export-sha256`；（b）对 `roundtrip_patch` 成功提交后调用 `rollback-review-patch --patch-id <top>` 并在同一 `patch_id` 已回滚或发生后续编译后再调用 `rollback-review-patch`；（c）连续两轮局部返修后验证 `rework_round` 在回滚后未递减
- **THEN** （a）MUST 各自 Fail-Closed 拒绝且零修改活跃导出与 `run_state.json`；（b）栈顶 `roundtrip` 回滚成功前滚为新 revision、恢复原导出与 `authoritative_mode` 且 `qa_passed=True`，而重复/陈旧 `patch_id` 回滚 MUST 返回 `STALE_PATCH_SNAPSHOT`；（c）回滚后 `rework_round` 保持单调不减，`op_receipts` 不被擦除，防止 `patch -> rollback` 无限循环。
