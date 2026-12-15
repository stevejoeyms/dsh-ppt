# Design: `ppt-expert-dsh-plugin-and-qa`

## 1. 威胁模型与边界
运行前提为 `T1/T2` 本机/团队内网受信任工作区。Node 插件 `index.js` 对 `ppt_expert_exec` 强制命令白名单（`list-assets`, `validate-theme`, `distill`, `init-run`, `get-run-state`, `save-plan`, `confirm-plan`, `freeze-contract`, `compile-slide`, `qa-lint`, `build-pptx`, `qa-gate`, `apply-review-patch`）、`shell: false`、`PYTHONUTF8=1`、`PYTHONSAFEPATH=1`、`4MB` 输出上限与有界 `stderrTail`。`engineRoot` 由 `index.js` 真实路径解析，`workspaceRoot` 独立传入 `--workspace` 执行 containment 校验。

## 2. 模块边界与唯一权威归属（SSOT）
| 模块 | 职责 | 唯一权威（SSOT） | 消费方 |
|---|---|---|---|
| `ppt_expert_engine/workflow.py` | 运行态状态机、大纲确认门与 `caller_op_id` 幂等锁 | `run_state.json`, `storyline_plan.json` | CLI / `index.js` / V2 UI |
| `ppt_expert_engine/compiler.py` | Staging 桥接与封装 `svg_to_pptx.py` | `compiler.py` | `build-pptx`, `patcher` |
| `ppt_expert_engine/qa_lint.py` | 前置 SVG + 后置 OOXML 确定性硬门禁 | `qa_lint.py`（重算 `design_contract.json` SHA-256） | `qa-gate`, `patcher`, `run_gate` |
| `ppt_expert_engine/patcher.py` | SVG 局部重做与 `.pptx --roundtrip` 返工 | `patcher.py` | `apply-review-patch` |
| `plugins/ppt-expert/index.js` | 薄 Cordis 宿主适配器（`<= 250` 行，零业务逻辑） | `index.js`, `cordis.patch.yml` | DSH Desktop Host |
| `.dsh/skills/ppt-expert/` | 渐进式披露工作流（单源同步至 `plugins/` 与 `~/.dsh/skills/`） | `.dsh/skills/ppt-expert/SKILL.md` | DSH Agent |

## 3. 核心不变量（Invariants）
1. **契约冻结与防篡改**：`compile-slide`、`build-pptx`、`qa-gate` 均重算 `design_contract.json` 的规范 SHA-256 并校验其与 `run_state.json["contract_sha256"]` 一致；大纲未确认（`confirmed_at is null` 或 `out_of_scope` 为空）禁止进入生产阶段；`caller_op_id` 重复且载荷一致时幂等返回，载荷冲突则 Fail-Closed 拒绝。
2. **`ppt-master` 编译 Staging 桥接**：`compiler.py` 将 `pages/pXX/slide.svg` 同步到临时 `svg_output/`，从 `design_contract.json` 合成 `spec_lock.md`（`canvas.viewBox`、`## typography`、`## colors`），先跑 `svg_quality_checker.py --canonical-authoring --stage final --json` 产出 `validation/svg_quality_report.json`，并**仅当存在** `data-pptx-replace-with="chart|table"` 标记时才传 `--native-charts-and-tables`。
3. **双阶段确定性门禁（SSOT 在 `qa_lint.py`）**：
   - `--stage pre`：封装 `svg_quality_checker.py` 并发阻断 G2 零基线截断（SVG 图柱/`<metadata>` `y_min`）、WCAG 2.2 对比度、BT.709 灰度差、6 区 `<= 0.5px` 跳动、12% 文本宽度余量、禁用 `<filter>`/`<mask>` 及 `TBD`/`Lorem`/`{{...}}`。
   - `--stage post`：封装 `pptx_delivery_check.py`（阻断 `errors` 及 `external_media` 告警）并阻断缺失 `<a:latin>`/`<a:ea>`（覆盖普通文本、`<a:tbl>` 与 `ppt/charts/*.xml`）、非 `<a14:m>` 公式容器的 `normAutofit`、缺失 `<a:gridCol>` 列宽及越界非组内形状 `xfrm`。
4. **双轨局部返工与 `rework_round <= 2`**：Mode A（SVG 重做 `pages/pXX/`）与 Mode B（`pptx_to_svg.py --roundtrip` 解包 → 仅改 `authoring-svg-flat/slide_XX.svg` → `svg_quality_checker.py --roundtrip` → `svg_to_pptx.py --roundtrip` 不传破坏 passthrough 的 flag）均校验非点名页 SHA-256 不变；`rework_round > 2` 强制返回 `REWORK_CAP_EXCEEDED` 并置状态 `needs_human`。
5. **跨端 Python `.venv` 探测**：按 `config.pythonBin / PPT_EXPERT_PYTHON` → `<engineRoot>/.venv/Scripts/python.exe` (win32) / `.venv/bin/python3` (posix) → DSH 内置 Python (`Resources/runtime/primary-runtime/dependencies/python/bin/python3` 或 `python.exe`) → 系统 `python3`/`python` 探测，且**必须通过 `import defusedxml, yaml, pptx` 预检**，否则 Fail-Closed 报 `HOST_EXEC_FAILED`。

## 4. 本机 DSH 打包、Gate 与写后恢复
- `plugins/ppt-expert/package.json`（`name: "@local/ppt-expert"`, `type: "module"`, 0 npm runtime deps）声明 `dsh.bundle.patch: ./cordis.patch.yml`，安装时写入 `~/.dsh/profiles/desktop/package.json` 并建立 `node_modules/@local/ppt-expert` 软链（不破坏既有依赖），同步 `.dsh/skills/ppt-expert` → `~/.dsh/skills/ppt-expert`。
- `scripts/run_gate.py` 产出 `openspec-gate-report-v1`（`.gate/<runId>/report.json`，含 `AC-01..AC-15` 必测场景与 `treeDigest`）；`scripts/archive_check.py` 核验完整性并附带拒绝自测。
- 返工前备份至 `.review/backup/`，若 `qa_lint` 失败则自动恢复原页并保留现场。
