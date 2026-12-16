# Tasks: v3-delivery-review-closure

> **影响类别**：`qa-and-patch-engine`, `presets-and-themes`, `dsh-plugin-and-packaging`
> **必测场景**：`AC-01..AC-20`（既有回归护城河） + `AC-21..AC-25`（新增交付闭环与负例）

## 对抗与边界测试矩阵（Audit-Ready）

| 用例 ID | 边界 / 对抗场景 | 测试层级 |
| --- | --- | --- |
| T-01 (`AC-21`) | 无渲染器调用 `render-preview --run-id --required` 落盘 `UNVERIFIED` 并 Fail-Closed；不传 `--required/--run-id` 仍返回 `SKIPPED_NO_RENDERER`；模拟超时触发进程组查杀 | 单测 + CLI 契约 |
| T-02 (`AC-21`) | CJK 路径 `.pptx` 复制至 ASCII 临时目录渲染；stale PNG 清理与 `slide-10` 数值排序；同 `.pptx` 两次渲染 `render_sha256` 稳定；Pillow 页数/尺寸校验与 `blank_suspect` 诊断；单页修改后 `diff_render_pages` 精准识别变化页 | 真实 PPTX + 模拟渲染 E2E |
| T-03 (`AC-24`) | 严格模式拒绝错页 PNG 哈希、`contact-sheet.png` 冒充 `G1`/`resolved` 证据、`G1=UNKNOWN` 宣称 `PASS`；`is_isolated=false` 最高 `READY_FOR_HUMAN`；v1 `AC-16` 向后兼容 | 契约 + 负例回归 |
| T-04 (`AC-24`) | Round 1 局部复审自动结转 Round 0 未决 `high` Finding（防静默消失且不误触振荡）；新增/重开相同 `finding_fingerprint` 跨轮复发触发 `oscillation_detected=true`；未改动页仅在有前序绑定哈希时继承，数值/结论变更强制复核 `G1`/`G4` | 闭环 E2E |
| T-05 (`AC-22`) | 只读 `delivery-gate` 分别拦截未渲染、v1 非绑定、陈旧渲染、非隔离、未决 High/Fatal（含轮次已满转 `NEEDS_HUMAN`）与振荡，全部 PASS 时输出 `DELIVERABLE`/`PASS`，且调用前后工作区文件与 `stage` 零写入 | 契约 + 零副作用断言 |
| T-06 (`AC-23`) | `apply-review-patch` 拒绝 `decision="reject"`、`--finding-ids` 页号与 `target_patches` 失配、陈旧 `review_report.json`、超过 2 个软缺陷、`deck_wide` 缺陷及过期 `base_export_sha256`；`origin="user_requested"` 仍受 `base_export_sha256` 与轮次上限约束 | 契约 + 负例回归 |
| T-07 (`AC-23`) | `svg_patch` 与 `roundtrip_patch` 栈顶 `rollback-review-patch`（含 `rework_round == 2` 时）前滚新 revision 并恢复原导出与 `authoritative_mode`，重复/过时 `patch_id` 或 `stage == "needs_human"` 拒绝；回滚后 `rework_round` 不递减、`op_receipts` 不清空 | 真实 PPTX 双通道 E2E |
| T-08 (`AC-25`) | `plugins/ppt-expert/index.js <= 250` LOC、白名单含新命令、3 份 `SKILL.md` 字节一致、损坏 `.review` JSON 在 `get-run-state` 以 `EngineError` 显式报错（`run_gate.py` 映射 `AC-21..AC-25`） | Node 契约 + Gate |

## 实施拆解

- [x] 1. **SSOT 规则包与预设加载**（`presets/review_rules.yaml`, `preset_loader.py`, `contracts.py`, `presets/blind_review.md`, `presets/constitution_and_qa.md`）：落地 `review_rules.yaml`，嵌入冻结契约且不漂移既有哈希；同步更新评审文档。
- [x] 2. **P0-1 可插拔渲染器与校验**（`security.py`, `render_preview.py`, `cli.py`）：迁移 `file_sha256`；实现 `RendererBackend`、`LibreOfficeRenderer`、Pillow 页数/尺寸/分页 Contact Sheet/像素 diff/`blank_suspect`、`.review/renders/` 不可变归档与 `--required`/`--run-id` 契约。
- [x] 3. **P0-2 版本化评审与结转模块**（`review.py`, `workflow.py`, `cli.py`）：实现 `.review/reviews/round_NNN.json`、严格证据链校验、未决结转、振荡检测、v1/v2 兼容边界与 `get_run_details().history`。
- [x] 4. **P0-3 无状态只读 `delivery-gate`**（`delivery.py`, `cli.py`）：实现零写盘、零锁、快照一致检测的 `evaluate_delivery_gate()`。
- [x] 5. **P0-4 Finding 绑定补丁与栈顶前滚回滚**（`patcher.py`, `workflow.py`, `cli.py`）：统一 `invalidate_downstream_artifacts()`；实现 `--finding-ids`/`--base-export-sha256`/软缺陷上限校验；为 `svg_patch` 与 `roundtrip_patch` 统一落盘 `.review/patches/<patch_id>/` 快照并实现栈顶前滚 `rollback_review_patch()`。
- [x] 6. **插件、Skill 与门禁接入**（`plugins/ppt-expert/index.js`, 3 份 `SKILL.md`, `tests/test_qa_patch_e2e.py`, `tests/test_plugin_contract.mjs`, `scripts/run_gate.py`）：更新白名单、超时与 `PIL` 预检；同步 3 份 `SKILL.md`；补齐 `T-01..T-08` 与 `AC-21..AC-25` 证据映射。
- [x] 7. **Stage 1 快门 + Kimi 3.1 Pro H 1+1 盲审 + Stage 2 全量门禁归档**：收敛后执行唯一一次完整 `run_gate.py` 与 `archive_check.py`，同步主规格、归档并提交 Git。
