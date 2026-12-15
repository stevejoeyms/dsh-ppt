# Tasks: `ppt-expert-dsh-plugin-and-qa`

**Impact Categories**: `content-budget`, `cross-repo` (`third_party/ppt-master`, `~/.dsh/profiles/desktop`)

## 1. 对抗与边界测试矩阵（Adversarial & Boundary Test Matrix）
1. **未确认大纲与契约篡改阻断**：`confirmed_at` 为空、`out_of_scope` 为空或冻结后篡改 `design_contract.json` → 必须返回 `PLAN_NOT_CONFIRMED`/`INVALID_PLAN`/`CONTRACT_DRIFT`，零生成 `.pptx`。
2. **幂等 `caller_op_id` 重试与载荷冲突**：同 `caller_op_id` + 同载荷重试 → 幂等返回且不递增 `rework_round`；同 `caller_op_id` + 不同载荷 → Fail-Closed 报 `IDEMPOTENCY_CONFLICT`；失败操作不毒化后续重试。
3. **前置门全量拦截**：含截断零基线（SVG 图柱或 `<metadata>` `y_min > 0`）、WCAG `< 4.5:1`、BT.709 灰度差 `< 12`、6 区偏移 `> 0.5px`、混合中英文本超 `12%` 余量、`<filter>`/`<mask>` 及 `TBD`/`Lorem`/`{{...}}` 的 SVG → `qa_lint --stage pre` 必须阻断并输出精准 `rule_id`。
4. **后置门 OOXML 跨端拦截**：移除 `<a:latin>`/`<a:ea>`（含 `<a:tbl>`/`ppt/charts/*.xml`）、注入非 `<a14:m>` `normAutofit`、越界 `xfrm` 或 `external_media` → `qa_lint --stage post` Fail-Closed 报错；`<a14:m>` 公式内 `normAutofit` 与 `<p:grpSp>` 组内坐标不误报；合规 `.pptx` 通过 `pptx_delivery_check.py`。
5. **双轨局部返工（SVG + `--roundtrip`）与 `rework_round <= 2` 熔断**：Mode A（SVG）与 Mode B（`pptx_to_svg.py --roundtrip` → 改单页 → `svg_to_pptx.py --roundtrip`）第 1/2 轮仅修改点名页、非点名页 SHA-256 不变；返工失败时恢复 `.review/backup/`；第 3 轮返回 `REWORK_CAP_EXCEEDED` 且零修改。
6. **Cordis 插件白名单、独立 CWD 与 `PYTHONSAFEPATH=1`**：从含恶意 `ppt_expert_engine.py` 的无关 CWD 加载 `plugins/ppt-expert/index.js`（`<= 250` LOC、0 npm deps），验证 `list-assets` 成功、非法命令拒绝、损坏 `pythonBin` 报 `HOST_EXEC_FAILED`。
7. **`archive-check` 拒绝测试与双轨真实 E2E PPTX**：`archive_check.py` 拒绝 `complete: false` / 缺场景 / `treeDigest` 漂移 / 非 `PASS` 报告；同时验证纯形状 SVG Deck 与原生图表/表格 Deck 均通过 `build-pptx` + `qa-gate` + `python-pptx` 回读，并验证 `~/.dsh/profiles/desktop` 装配与 `SKILL.md` 同步一致。

## 2. 实施拆解
- [ ] **2.1 实现 `ppt_expert_engine/workflow.py` 与 `compiler.py`**：落地规范化运行目录、单次确认门、`caller_op_id` 幂等锁、契约 SHA-256 校验，以及 `svg_to_pptx.py` Staging 桥接（含条件启用 `--native-charts-and-tables`）。
- [ ] **2.2 实现 `ppt_expert_engine/qa_lint.py`**：封装 `svg_quality_checker.py` 与 `pptx_delivery_check.py`，实现前后双阶段确定性硬门禁。
- [ ] **2.3 实现 `ppt_expert_engine/patcher.py` 并接入 `cli.py`**：实现 Mode A（SVG）与 Mode B（`pptx_to_svg.py --roundtrip`）定向局部返工及 `rework_round <= 2` 硬熔断。
- [ ] **2.4 落地 DSH Cordis 插件与 `SKILL.md`**：编写 `plugins/ppt-expert/{package.json,cordis.patch.yml,index.js}` 与 `.dsh/skills/ppt-expert/SKILL.md`（并同步到 `plugins/ppt-expert/skills/ppt-expert/`）。
- [ ] **2.5 落地 `scripts/run_gate.py` 与 `scripts/archive_check.py`**：生成 `openspec-gate-report-v1` 格式 `.gate/<runId>/report.json` 并配 `archive-check` 拒绝测试。
- [ ] **2.6 编写 JS/Python 测试并安装到本机 DSH**：由 `flash` 执行全量测试与双轨 `.pptx` E2E，打包链接至 `~/.dsh/profiles/desktop` 与 `~/.dsh/skills/ppt-expert`。
