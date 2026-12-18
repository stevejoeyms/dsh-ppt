# Tasks: v5-reliability-distill-mvp

**Impact Categories**: `runtime-paths`, `distill-fidelity`, `fact-gate`, `rework-evidence`, `dsh-plugin`

## 1. Runtime, Windows Short Paths & Preflight
- [x] 1.1 新增 `ppt_expert_engine/runtime_paths.py` 与 `vendor.py` 短路径环境变量支持。
- [x] 1.2 新增 `ppt_expert_engine/preflight.py` 并在 `cli.py` 注册 `preflight`。
- [x] 1.3 新增 `plugins/ppt-expert/runtime.js` 并更新 `index.js`、`package.json`。
- [x] 1.4 校准 `worst_relative=200` 真实嵌套写探针（`win32` 阻断 / POSIX 警告）与发布目标路径预算校验；插件增加 `config.dataRoot`/`config.stagingRoot` 注入；`runtime_paths`、`template_registry`、`get-asset` 与 `contracts` 实现「内置只读层 + 可写数据层」分层合并与 `template_root_kind`。

## 2. 0-Token Distillation Fidelity & Human Review Gate
- [x] 2.1 新增 `ppt_expert_engine/distill_geometry.py`。
- [x] 2.2 新增 `ppt_expert_engine/distill_style.py`。
- [x] 2.3 新增 `ppt_expert_engine/template_health.py`、`template_registry.py`，重构 `distill.py`、`contracts.py`。
- [x] 2.4 新增 `ppt_expert_engine/attestation.py` 统一确认原语并禁止工具 JSON 回传 `review_token`；拆分 `source_slide_count`、`clean_template_slide_count`、`layout_instance_count`（`distill.py` 先 `stat` 后打开文件）；校验 `thumbnails_rendered > 0`、逐条 warning `--ack`（`UNACKED_WARNINGS`）、`reject-template` 与显式 `legacy_v4` allowlist；消除 `sys.modules` 嗅探。

## 3. Fact Base, No-Op Patch Rejection, Render Diff & SKILL Alignment
- [x] 3.1 新增 `ppt_expert_engine/facts.py` 并接入 `workflow.py`。
- [x] 3.2 新增 `ppt_expert_engine/rework_evidence.py` 并接入 `patcher.py`、`render_preview.py`、`review.py`。
- [x] 3.3 同步三端 `SKILL.md`、更新 `scripts/run_gate.py` 与 `AC-33..AC-38` 测试。
- [x] 3.4 抽取 `run_state.py` 消除延迟导入循环；`init-run` 写入 `run_schema: "5.0"` 与 `fact_gate: "required"`（v5 run 删 `fact_base.json` 仍阻断），`facts.py` 支持 `quantitative`/`qualitative`/`threshold`；`NO_OP_PATCH` 增加 XML C14N 比对；`review --strict` 改为以 finding `evidence_png_sha256` 为锚点做像素 diff（含 `INCOMPARABLE`）；`SKILL.md` 补齐超预算裁剪与 `--theme` 对比度修复指引，并更新 `run_gate.py` 纳入 `AC-39..AC-43`。

## 4. Adversarial & Boundary Test Matrix (Left-Shift Locked)
- [x] 4.1 跨卷 `PPT_EXPERT_STAGING_ROOT` 与 `win32`/强制模式下 `worst_relative=200` 真实嵌套探针超 240 阻断 + POSIX 警告 + 分层模板根 (`corp-default` 在自定义 `dataRoot` 下仍可用且 `get-asset` 可见)。
- [x] 4.2 模拟 `._pth` 隔离 Python 与错误显式 `pythonBin` 负例（`PYTHON_EMBEDDED_PTH` 与不静默回退）。
- [x] 4.3 `>128 MiB`（`stat` 先行）、`>20` 页、`>4` master、`>64` layouts 在调上游前被 `SOURCE_BUDGET_EXCEEDED` 拦截（零副作用）。
- [x] 4.4 跨 master 相同几何合并 + 角色互换不合并 + 已知色槽/WCAG/字体降级精确复算 + `clean_template_slide_count == 0` 实测。
- [x] 4.5 未确认/缺 `--ack`/`rejected` 模板零副作用拒绝、`review_token` 不在工具 JSON 返回、`--force` 回滚、`corp-default` `legacy_v4` allowlist 钉住。
- [x] 4.6 v5 run 删 `fact_base.json` 仍阻断、`qualitative`/`threshold` 与 `no_external_facts: true` 放行、旧版无 `run_schema: "5.0"` 兼容。
- [x] 4.7 `NO_OP_PATCH`（含 C14N 与重复页）拒绝 + 渲染两次 / 重编译路径下 finding `evidence_png_sha256` 锚定校验 + `INCOMPARABLE` 阻断 + 真实像素变化放行。
- [x] 4.8 全量 Gate (`run_gate.py` + `archive_check.py` + `openspec validate --all --strict`) 与 `third_party/ppt-master` 零 diff 验证。
