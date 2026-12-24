# Verification — v7-semantic-truth-mvp（T13 封板验证）

日期：2026-12-24 · 环境：macOS (darwin 27.3.0) · Python：`.venv`（pytest 9.2.0）· Node：契约测试直跑

## Gate 结果汇总

| 门 | 命令 | 结果 |
|---|---|---|
| v7 定向套件 | `.venv/bin/python -m pytest tests/test_v7_{distill,facts,semantic}_mvp.py -q` | **61 passed** |
| v6 m3 assist 回归（A3 夹具同步） | `.venv/bin/python -m pytest tests/test_v6_m3_assist.py -q` | **6 passed** |
| 全量回归 | `.venv/bin/python -m pytest tests/ -q` | **157 passed + 57 subtests passed，0 failed**（167.69s；= Gate `python_unittest` 96 + `python_pytest_v7` 61） |
| 插件契约 | `node tests/test_plugin_contract.mjs` | **12 pass / 0 fail** |
| OpenSpec 严格校验 | `openspec validate v7-semantic-truth-mvp --strict` | **valid（exit 0）**；Gate 内 `--all --strict` 5 passed / 0 failed |
| SKILL 三副本一致 | `md5 -q plugins/... .dsh/... ~/.dsh/...` | **三份均 `ee0ab703e0c62dcb0cdc7867768562b1`** |
| vendor 零改动 | `git status --porcelain third_party/ppt-master` | **空（干净）** |
| 插件白名单 LOC | `wc -l plugins/ppt-expert/index.js` | **161 ≤ 250** |
| 完整 Gate 脚本 | `scripts/run_gate.py` | **PASS**（6 步全 PASS：vendor_attribution_guard / offline_deps_audit / python_unittest 96 passed 165.0s / python_pytest_v7 61 passed / node_plugin_contract 12 pass / openspec_validate 5 passed；场景 **62/62 PASS** 含 AC-52..62）。报告 `.gate/latest/report.json`，`tree_digest=23e0956e36033de1292859e389d18e2156d6fd274b1d634e123644eece32e7dd`；提交态复跑 `head=7f33a65b41d6e62d77bdabe81eff3a32e99be5e4`（封板提交），`scripts/archive_check.py --require-committed` → `{"ok": true, "errors": []}` |

> 封板补强（本轮 Gate 前）：发现 Gate 原 `python_unittest`（`unittest discover`）不会执行 pytest 风格的 v7 新测试（61 个），且场景表只覆盖 AC-01..51 —— 已新增 `python_pytest_v7` 必需步骤并在 `SCENARIO_EVIDENCE_MAP` / `REQUIRED_SCENARIOS` 纳入 AC-52..62 证据；离线包 `dist/*.tgz` 已按当前 `scripts/`、引擎与插件负载重建使 `offline_deps_audit` 通过。

## AC 覆盖对照（实现 → 测试）

- **AC-52**（entity/timing + 低置信阻断 + 禁语）：`facts.py`/`workflow.py` → `test_v7_facts_mvp.py`（含全半角变体 A7、零写入断言 A2）。
- **AC-53**（声明式绑定 + 跨页勾稽 F01）：`qa_lint.py` → `test_v7_semantic_mvp.py::TestSemanticBindings`（A1 复现、UNKNOWN_FACT_REF、UNKNOWN_FACT_FIELD、缺值/可见文本矛盾红灯、未绑定结构化页黄灯）。
- **AC-54**（版式完整性族 B）：`qa_lint._lint_page_layout` + `contracts.py` 投影 `layout_checks` → `TestLayoutFamily`（默认阈值 150px + `threshold_source`、契约覆盖、重复标题黄灯）。
- **AC-55**（标题黄灯 ack 门）：`workflow._title_style_warnings`/`confirm_plan` + `preset_loader.py` L2 字典覆盖治理 → `TestTitleStyleGate`（A8 非法 ack id 经 `TITLE_STYLE_UNACKED` 拒绝；ack 与 plan 哈希绑定）。
- **AC-56**（recheck-deck 只读重验）：`recheck.py`/`cli.py` → `TestRecheck`（.pptm/越界零落盘 A5 语义、缓存读回契约内 verdict、CLI 非 ok 退出码 1、`pass_scope` 与 `NOT_VERIFIED` 诚实标注）。
- **AC-57**（COM 实验后端）：`render_preview.py` → `TestComBackend`（注册顺序 LibreOffice→COM、非 win32 probe None、禁宏 `AutomationSecurity=3`、逐页 `PAGE n OK/FAIL` checks[] 解析、PID 登记快照清理、失败 UNVERIFIED 报告落盘；无真实 Windows E2E，维持实验标记不作交付依赖）。
- **AC-58**（容差聚类 + severity + 近重探测）：`distill_index.py`/`distill_catalog.py` → `test_v7_distill_mvp.py` + `TestTextHardSplit`（A3：异文同几何 0.15 惩罚 > 0.12 不合并且落入探测带触发 `NEAR_DUPLICATE_MODE_SPLIT`；≤3 位页码掩码、4 位以上年份/金额保留字面）。
- **AC-59**（Track 判据 + 形状级验证）：`distill_tracks.py` → `TestTrackForceAndShapeProbe`（force B 尊重、force A 不可绕过 B 类判据、SmartArt/OLE/3D 探测降级、无法验证如实记 `shape_level_unverified`）。
- **AC-60**（预览/交付分离 + mode 复核清单）：`distill_preview.py`/`distill_pipeline.py` → `test_v7_distill_mvp.py::TestPreviewSeparation`（脱敏、`human_preview_only`）。
- **AC-61**（入口路由指引）：`distill_geometry.py` → `TestEntryRoutingGuidance`。
- **AC-62**（插件白名单 + SKILL）：`index.js` +`recheck-deck`；SKILL.md 插入对齐前置（七必问/entity/timing/alignment/禁语/低置信）、`--ack-title-style` 黄灯门、结构化页 `data-fact-*` 绑定指引、recheck-deck 只读重验指引；三副本字节一致。

## Kimi k3.1-pro 双轮评审

- 方案轮 + 终审轮报告与逐项采纳/延期记录见 `review-kimi-k3.1-pro.md`（终审 6 项阻断 B1–B6 全部修复并复跑定向测试）。

## 已知边界与延期项（权威归属：v7.1 变更候选）

1. COM 后端无真实 Windows E2E：实验能力标记，`resolve_renderer("auto")` 顺序保证 macOS/Linux 行为不变。
2. PPTX 内 `data-fact-*` 属性经 vendor 编译不保证留存：recheck 语义绑定如实 `NOT_VERIFIED`，`pass_scope=structure_and_post_gate_only`。
3. plan 层 `fact_refs` 全量校验、compiler manifest 事实哈希/绑定规则版本、compile 前语义零副作用校验、局部 lint 跨页范围标识 → v7.1。
4. `~/.dsh` 安装副本需随发布同步（本轮已同步并纳入三副本 md5 门）。
