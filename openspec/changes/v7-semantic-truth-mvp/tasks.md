# Tasks

> 测试先行、小步提交、边界 Fail-Closed；迭代期只跑快速门 + 定向测试，封板后跑唯一一次完整 Gate 并把 `.gate/<runId>/report.json` 摘要记入 verification.md。同源二修熔断：同一不变量复发漏修时禁止继续局部补丁，退回重审权威归属。

## Wave 1 — 蒸馏侧缺陷修复（T1–T5）

- [x] T1 (AC-61) `distill_geometry.py`：standard 超限且 case-deck 可行时 `details.suggested_entry="case-deck"` + 命令提示；双不可行逐维度明示。单测：21 页/130MiB/20 页 case-deck 三向边界。
- [x] T2 (AC-58) `distill_index.py`：归一化文本 `dup_key`（剔除纯数字 token、压缩空白）+ 硬切分键写入页索引；`distill_catalog.py`：同 `dup_key` 强制同锚族；`_expression_distance` geom_dist 改 ±1 量化格容差匹配。单测：4 张位移重复页归并、角色互换页独立、不同文本同几何不合并。
- [x] T3 (AC-58) `distill_catalog.py` + S6 聚合：warning 条目加 `severity`；`VARIANT_SCARCITY` → info 且不进 `required_ack_codes`；新增 `NEAR_DUPLICATE_MODE_SPLIT` 黄灯（硬切分键同 + 锚点软距离 < 阈值的模式对）。同步更新受影响 fixtures（test_v6_m1_distill/part1/part2、test_v6_m2_part2）。
- [x] T4 (AC-59) `distill_tracks.py`：`_UNEDITABLE_CARRIERS` 收窄为真不可编辑载体；connector/group 页走形状级可编辑性验证通过即 A；`track_manifest` 记 `classification_reason`。单测：原生流程图升 A、smartart/贴图/3D 留 B、B 编译阻断不回归。
- [x] T5 (AC-60) `distill_preview.py` + 新 manifest 输出：`preview_by_mode.pptx` 标注 `human_preview_only`；产出脱敏 `mode_review_manifest.json`（模式→变体页/PNG 相对路径/Track/track_reason/geometry_family_id）。单测：manifest 无业务原文与绝对路径。

## Wave 2 — 语义真源与检查补全（T6–T9）

- [ ] T6 (AC-52) `facts.py`：`entity`/`timing` 类型 schema 校验 + `alignment` 可选块；`confirm-fact-base` 低置信阻断（`FACT_LOW_CONFIDENCE`）；`workflow.py` save/confirm-plan 禁语校验（`BANNED_WORDING`，含全半角/大小写归一化）。单测：新类型确认、低置信拒绝、禁语命中、v5 旧夹具零回归。
- [ ] T7 (AC-53) plan `fact_refs[]` + SVG `data-fact-id/value` 透传（compile-slide 链路）；`qa_lint.py` pre 绑定勾稽 pass：`UNKNOWN_FACT_REF`/`FACT_BINDING_CONFLICT` 红灯、`UNBOUND_STRUCTURED_PAGE` 黄灯。契约测试：F01 复现（泳道 vs 表格冲突阻断）、属性经编译不丢失。
- [ ] T8 (AC-54) `qa_lint.py` pre 版式完整性族：孤儿结论线/竖向空洞>阈值/跨页重复标题/同级样式漂移；阈值读 `design_contract.json`（缺省 150px + `threshold_source`）。单测：四规则正负例、契约阈值覆盖默认值。
- [ ] T9 (AC-55) `workflow.py` confirm-plan 标题 5 规则统计 → `title_style_warnings[]` + `--ack-title-style` 逐项放行（`TITLE_STYLE_UNACKED` 阻断）；阈值接入 presets profile L2 覆盖治理。单测：全名词标题册拒绝→ack 放行、合规册免 ack、非法 warning_id 拒绝。

## Wave 3 — 闭环与补课（T10–T12）

- [ ] T10 (AC-56) `cli.py` + 引擎薄模块 `recheck-deck`：复用 `lint_post_pptx` + T8/T7 检查，落 `.review/rechecks/<id>/recheck_report.json`；run_state 调用前后快照一致；`.pptm`/越界拒绝。契约测试：改稿重验、运行态零写入、不出 delivery_eligible。
- [ ] T11 (AC-57) `render_preview.py`：PowerPoint COM 后端（PowerShell `-EncodedCommand`、taskkill 卡死进程、finally Quit、win32 guard）；后端顺序 LibreOffice→COM→无；失败落 `checks[]`。单测（macOS mock 子进程）：探测/兜底/非 win32 行为不变。
- [ ] T12 (AC-62) `index.js` 白名单 +`recheck-deck`（复核 ≤250 LOC）；SKILL.md 插入「主题与背景对齐」阶段（七必问/四表/退出条件）与 recheck 指引，三端字节一致复制；插件契约测试同步。

## T13 封板验证

- [ ] 全量 pytest + `node tests/test_plugin_contract.mjs` + `openspec validate v7-semantic-truth-mvp --strict` + 三端 SKILL.md 哈希一致 + `third_party/ppt-master` git diff 为空 + 完整 `scripts/run_gate.py` 一次，摘要记入 verification.md。
- [ ] T14 Kimi（kimi3.1pro）独立架构/技术方案对照 + 完成品 review，采纳项修复后复跑定向测试。

## 对抗与边界测试矩阵（固化）

| # | 对抗场景 | 期望 | 层级 |
|---|---|---|---|
| A1 | F01 重演：同一 timing fact 两页绑定值相反 | `FACT_BINDING_CONFLICT` 红灯阻断 build，零副作用 | 契约 |
| A2 | 确认前篡改：fact_base 注入 `confidence: low` 再 confirm | `FACT_LOW_CONFIDENCE` 拒绝 | 单测 |
| A3 | 过并防御：文本不同但几何同的两页 | 不合并为同模式 | 单测 |
| A4 | AC-34 回归：title/body 角色互换页 | 保持独立模式 | 单测 |
| A5 | recheck 写污染探测：调用前后 run_state/qa_report 字节比对 | 完全一致 | 契约 |
| A6 | COM 失败伪造：mock PowerShell 非零退出 + `--required` | `RENDERER_UNAVAILABLE`/`UNVERIFIED`，不伪报 PASS | 单测 |
| A7 | 禁语变体：never 词条经全角空格/大小写变形入标题 | 仍命中 `BANNED_WORDING` | 单测 |
| A8 | ack 重放：`--ack-title-style` 传不存在的 warning_id | 拒绝且不确认 | 单测 |

## 测试层级说明

- 单测：`tests/test_v7_*.py`（新增）+ 既有 v5/v6 套件回归
- 契约校验：插件白名单/SKILL 三端一致/CLI 结构化 JSON 错误（无堆栈泄露）
- 真实 PPTX E2E：扩展既有 E2E——distill(含重复页源) → confirm → fact-base(entity/timing) → plan(fact_refs) → compile(data-fact-*) → build → qa(绑定勾稽+版式) → recheck-deck 全链
