# Verification — v7-semantic-truth-mvp（T13 封板验证）

日期：2026-12-24 · 环境：macOS (darwin 27.3.0) · Python：`.venv`（pytest 9.2.0）· Node：契约测试直跑

## Gate 结果汇总

| 门 | 命令 | 结果 |
|---|---|---|
| v7 定向套件 | `.venv/bin/python -m pytest tests/test_v7_{distill,facts,semantic}_mvp.py -q` | **76 passed**（round 2/3 补测） |
| v6 m3 assist 回归（A3 夹具同步） | `.venv/bin/python -m pytest tests/test_v6_m3_assist.py -q` | **6 passed** |
| 全量回归 | Gate `python_unittest`（`unittest discover -s tests -v`）+ `python_pytest_v7` | **96 tests OK（163.5s）+ 76 passed，合计 172 用例 0 失败**；round 3 修复后复跑 |
| 插件契约 | `node tests/test_plugin_contract.mjs` | **12 pass / 0 fail**（含测试 9 新增 recheck-deck/SKILL 断言） |
| OpenSpec 严格校验 | `openspec validate v7-semantic-truth-mvp --strict` | **valid（exit 0）**；Gate 内 `--all --strict` 5 passed / 0 failed |
| SKILL 三副本一致 | `md5 -q plugins/... .dsh/... ~/.dsh/...` | **三份均 `ae394d8eb764bcc4b1fc355c939c8920`**（round 3 补充四表/退出条件/manifest 消费指引后同步） |
| vendor 零改动 | `git status --porcelain third_party/ppt-master` | **空（干净）** |
| 插件白名单 LOC | `wc -l plugins/ppt-expert/index.js` | **161 ≤ 250** |
| 完整 Gate 脚本 | `scripts/run_gate.py` | **PASS**（6 步全 PASS：vendor_attribution_guard / offline_deps_audit / python_unittest 96 OK / python_pytest_v7 76 passed / node_plugin_contract 12 pass / openspec_validate 5 passed；场景 **62/62 PASS** 含 AC-52..62）。报告 `.gate/latest/report.json`（封板提交态复跑，`head`/`tree_digest` 以报告为准），`scripts/archive_check.py --require-committed` → `{"ok": true, "errors": []}`（round 2 修复后结果） |

> 封板补强（本轮 Gate 前）：发现 Gate 原 `python_unittest`（`unittest discover`）不会执行 pytest 风格的 v7 新测试（61 个），且场景表只覆盖 AC-01..51 —— 已新增 `python_pytest_v7` 必需步骤并在 `SCENARIO_EVIDENCE_MAP` / `REQUIRED_SCENARIOS` 纳入 AC-52..62 证据；离线包 `dist/*.tgz` 已按当前 `scripts/`、引擎与插件负载重建使 `offline_deps_audit` 通过。

> round 2 封板复核修复（K2-1..K2-5，详见 `review-kimi-k3.1-pro.md`「封板复核」）：`distill_tracks` 探测改用源页号且 `None` 不标 `editability_verified`；`distill_index` 掩码收敛为「纯数字 chunk 等于本页页码」；`qa_lint` 结论线带宽 `conclusion_band_px` 契约化 + 漂移检查覆盖 stroke 与 `data-role`；`distill_geometry` 超限同时列明全部维度（`exceeded_dimensions`）；补齐 A8 ack / recheck 合法与缓存与 CLI / COM 失败 UNVERIFIED 落盘测试，节点测试 9 增加 recheck-deck 与 SKILL 断言，`run_gate` 场景 `step_status` 修正为 `python_pytest_v7`。修复后已重打包离线包并提交态复跑 Gate。

## AC 覆盖对照（实现 → 测试）

- **AC-52**（entity/timing + 低置信阻断 + 禁语）：`facts.py`/`workflow.py` → `test_v7_facts_mvp.py`（含全半角变体 A7、零写入断言 A2）。
- **AC-53**（声明式绑定 + 跨页勾稽 F01）：`qa_lint.py` → `test_v7_semantic_mvp.py::TestSemanticBindings`（A1 复现、`data-fact-id` 未知引用与 plan `fact_refs[]` 未知引用均 `UNKNOWN_FACT_REF` 红灯、UNKNOWN_FACT_FIELD、缺值/可见文本矛盾红灯、未绑定结构化页黄灯）。
- **AC-54**（版式完整性族 B）：`qa_lint._lint_page_layout` + `contracts.py` 投影 `layout_checks` → `TestLayoutFamily`（竖向空洞默认 150px + `threshold_source` 与契约覆盖、重复标题黄灯、孤儿结论线带宽默认 4px 与 `conclusion_band_px` 契约覆盖、同级样式漂移按 `data-role`+尺寸分桶并同时比较 fill/stroke 两族）。
- **AC-55**（标题黄灯 ack 门）：`workflow._title_style_warnings`/`_resolve_title_style_acks`/`confirm_plan` + `preset_loader.py` L2 字典覆盖治理 → `TestTitleStyleGate`（抽象后缀/no-action 检出、合规册零告警、短册跳过；A8：未知 ack id 与未覆盖全部 warning 均以 `TITLE_STYLE_UNACKED` 拒绝，全量 ack 放行；ack 与 plan 哈希绑定由 `canonical_plan_sha256` 确认链覆盖）。
- **AC-56**（recheck-deck 只读重验）：`recheck.py`/`cli.py` → `TestRecheck`（.pptm/越界零落盘；合法 `.pptx` 生成报告含 `recheck_verdict`/`semantic_bindings=NOT_VERIFIED`/`pass_scope` 且无 `delivery_eligible`、`run_state.json` 字节零变化、二次调用缓存读回契约内 verdict；版式结构检查覆盖重复标题/竖向空洞/同级样式漂移；CLI 对 ISSUES_FOUND 与 INVALID_INPUT 均退出码 1）。
- **AC-57**（COM 实验后端）：`render_preview.py` → `TestComBackend`（注册顺序 LibreOffice→COM、非 win32 probe None、禁宏 `AutomationSecurity=3`、逐页 `PAGE n OK/FAIL` checks[] 解析、PID 登记快照清理逻辑、COM 零导出改抛 `RENDERER_UNAVAILABLE`、渲染失败 `--required` 落盘 UNVERIFIED 报告含 `failure_code` 与 `checks[]`；无真实 Windows E2E，维持实验标记不作交付依赖）。
- **AC-58**（容差聚类 + severity + 近重探测）：`distill_index.py`/`distill_catalog.py` → `test_v7_distill_mvp.py` + `TestTextHardSplit`（A3：异文同几何 0.15 惩罚 > 0.12 不合并且落入探测带触发 `NEAR_DUPLICATE_MODE_SPLIT`；`TestTextSignatureMasking`：仅底部页边带/页脚角色的短纯数字掩码为 `#`，年份 2024/2025 与正文数字（含恰好等于页码者）保留字面不误并）。
- **AC-59**（Track 判据 + 形状级验证）：`distill_tracks.py` → `TestTrackForceAndShapeProbe`（force B 尊重、force A 不可绕过 B 类判据、SmartArt/OLE/3D 探测降级；`materialize_variants` 按源页号 `page_number` 探测，`None` 记 `+shape_level_unverified` 且 `editability_verified=False`、编译以 `REFERENCE_ONLY_VARIANT` 拒绝，只有 probe=True 才标 `editability_verified=True`）。
- **AC-60**（预览/交付分离 + mode 复核清单）：`distill_preview.py`/`distill_pipeline.py` → `test_v7_distill_mvp.py::TestPreviewSeparation`（脱敏、`human_preview_only`）；SKILL.md 步骤 1 明确 case-deck 蒸馏后须先消费 `mode_review_manifest.json` 再 `confirm-template`（机器侧回执内嵌摘要延期 v7.1）。
- **AC-61**（入口路由指引）：`distill_geometry.py` + `distill.py` 真实预检 → `TestEntryRoutingGuidance`（21 页 standard 报 `suggested_entry=case-deck`；`check_entry_budget` 与 `check_source_budget`/`distill_template` 体积超限均同时列明 `file_size_bytes` 与 `slide_count`（`exceeded_dimensions`）且无 suggestion；case-deck 20 页保持 `SOURCE_ENTRY_MISMATCH`）。
- **AC-62**（插件白名单 + SKILL）：`index.js` +`recheck-deck`（161 LOC）；SKILL.md 插入对齐前置（七必问/四表/退出条件/entity/timing/alignment/禁语/低置信）、`--ack-title-style` 黄灯门、结构化页 `data-fact-*` 绑定指引、recheck-deck 只读重验指引、mode 复核清单消费指引；三副本字节一致；节点契约测试 9 断言 `recheck-deck ∈ ALLOWED_COMMANDS`、SKILL.md 含 `recheck-deck`/`ack-title-style`/`alignment`，并实际执行插件层 recheck 无效输入与越界路径（均拒绝且零落盘）。

## Kimi k3.1-pro 双轮评审

- 方案轮 + 终审轮报告与逐项采纳/延期记录见 `review-kimi-k3.1-pro.md`（终审 6 项阻断 B1–B6 全部修复并复跑定向测试；封板复核 round 2 的 5 项阻断 K2-1..K2-5 亦已修复：探测源页号与 None 不标 verified、页码掩码收敛为本页页码、结论线带宽契约化+描边/角色感知漂移、预算双维度明示、封板证据补齐与 Gate 场景/步骤归属修正）。

## 已知边界与延期项（权威归属：v7.1 变更候选）

1. COM 后端无真实 Windows E2E：实验能力标记，`resolve_renderer("auto")` 顺序保证 macOS/Linux 行为不变。
2. PPTX 内 `data-fact-*` 属性经 vendor 编译不保证留存：recheck 语义绑定如实 `NOT_VERIFIED`，`pass_scope=structure_and_post_gate_only`。
3. plan 层 `fact_refs` 全量校验、compiler manifest 事实哈希/绑定规则版本、compile 前语义零副作用校验、局部 lint 跨页范围标识 → v7.1。
4. `~/.dsh` 安装副本需随发布同步（本轮已同步并纳入三副本 md5 门）。

> round 3 封板复核修复（K3-1..K3-8，详见 `review-kimi-k3.1-pro.md`「封板复核 round 3」）：真实 preflight 双维度、底部页脚来源判定掩码、plan `fact_refs[]` 校验、SKILL 四表/退出条件与 mode manifest 消费指引、节点层 recheck 非法/越界测试、recheck 同级样式漂移、COM 零导出 `RENDERER_UNAVAILABLE`。
