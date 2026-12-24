# Kimi k3.1-pro 架构/技术方案评审采纳记录（T14 前置咨询）

完整报告：/tmp/kimi_v7_arch_tech_proposal.md（2026-12-23，OAuth 登录后 `-p` 模式产出）

## 总体判断（Kimi）
「事实基座 → 声明式绑定 → QA 勾稽」方向成立，与三层架构 / Fail-Closed / 视觉 SSOT 一致；不建议本期引入通用 Semantic IR；「对齐并入事实基座」适合 MVP，但须按逻辑子文档隔离（facts[] 与 alignment 不混用）。

## 已采纳（本期内落地）
| # | 意见 | 落点 |
|---|------|------|
| A1 | entity/timing 不应被迫伪造 `period` | facts.py：period 仅旧三类必填，新类型可选（source_ref 仍必填） |
| A2 | alignment 必须进哈希/确认/作废链路 | canonical_fact_base_sha256 条件纳入 alignment（空时保持 v5 sha 字节不变） |
| A3 | text_signature 剔除所有纯数字 token 会把「3 个阶段/4 个阶段」「2024 年/2025 年」误判同文 | distill_index.py：改为仅掩码**纯数字 chunk**（页码），混合 chunk 数字全保留 |
| A4 | 确认端二次推导 ack 会把 info 重新变成必 ack（template_registry.py:560） | 该循环增加 severity=info 过滤，只消费非 info 告警 |
| A5 | 黄灯统一 severity 模型：qa-lint 以 findings 总数判阻断会把新黄灯误当红灯 | qa_lint.py：findings 携带 `severity`（缺省 error），ok/status 只按 blocking 计算 |
| A6 | 绑定须定位到字段（fact_id+field），按 kind 比较，不能全字符串归一 | data-fact-field 支持 + `_fact_canonical_values` 按 kind 生成规范值集 |
| A7 | COM 不得全局 taskkill POWERPNT（会杀用户未保存文档）；路径经参数传递 | AC-57 spec 收窄：仅清理本后端登记 PID；spec/design/tasks 已同步 |
| A8 | recheck 不得假定 data-fact-* 可从 PPTX 读回；INVALID_INPUT 只经 CLI JSON 返回不落盘 | AC-56 spec 补充：无法读回的绑定标 NOT_VERIFIED；非法输入零落盘 |
| A9 | brief 两段式：对齐必须前置于 plan（机器门禁=confirm-fact-base），不写成「前置于契约冻结」的不可执行硬约束 | T12 SKILL.md 按两段式表述（init-run 前人机采集草稿；save-plan 前权威固化） |
| A10 | 跨页勾稽/重复标题是 deck_scope 规则，子集 lint 不得冒充全册 PASS | 全册判定仅在 run_qa_gate（全量 svg）生效；patch 局部 lint 只查单页规则 |

## 延后/不采纳（记录理由）
- **COM 后端拆到后续变更**（Kimi 建议砍）：不采纳砍掉，但按 AC-57 修订标记为**实验能力**，无真实 Windows E2E 前不得作为交付依赖。
- **PPTX 语义元数据读回**：延后；recheck 语义绑定按 A8 诚实标记 NOT_VERIFIED。
- **LAYOUT_SIBLING_STYLE_DRIFT / 孤儿结论线**：按启发式 MVP 实现（黄灯不阻断），Kimi 认可的「高确定性优先」体现在阈值来源标注与黄灯定位。
- **标题五规则延后**：不采纳（用户已明确本期做 WS2）；ack 绑定 plan 哈希由既有 canonical_plan_sha256 确认链天然覆盖。
- **confidence 显式必填**：保持可选缺省 medium（与已立项 AC-52 一致）；confirm 门人工 token 已承担「人工判断」职责，low 阻断不受缺省影响。
- **Track A editability_verified 仅由 backing 存在推出**：v6 既有行为，超出本期 spec 范围，记录为后续变更候选。
- **data-fact-value 必须出现在可见文本中**（自证一致风险）：本期未实现文本 span 映射校验，记录为 v7.1 候选；当前绑定值仍与事实基座规范值比对，元数据造假可查出、可见文本错配查不全。

## 终审采纳记录（Kimi k3.1-pro final review, 2026-12-23）

终审结论「需返工」，6 项阻断全部处置如下：

| # | 终审阻断项 | 处置 |
|---|---|---|
| B1 | 绑定只验属性不验可见文本；缺 value/未知 field 可通过 | **已修**：`qa_lint._collect_fact_bindings` 新增 `UNKNOWN_FACT_FIELD`（红）、`FACT_BINDING_MISSING_VALUE`（红）、`FACT_BINDING_TEXT_MISMATCH`（红，值与可见文本互不包含时）；无 value 但有可见文本时直接以文本对照事实规范值（`FACT_BINDING_CONFLICT` 红）；可见文本命中规范值时作为有效绑定值参与跨页勾稽 |
| B2 | 普通聚类不比较文本（异文同几何距离 0，违反 A3）；纯数字 chunk 全掩码致 2024/2025 误并 | **已修**：`_expression_distance` 对双方 `text_signature` 均存在且不同者计 0.15 惩罚项（权重重分配为 geom 0.35/topo 0.20/carrier 0.20/dens 0.10/text 0.15）：单独即超过 `DISTANCE_THRESHOLD` 0.12 → 异文页永不合并（A3 落实），且恰落入 `NEAR_DUPLICATE_MODE_SPLIT` 探测带 (0.12, 0.30] → 被拆分的近同模式对如实触发黄灯供人工复核漏并（探针无需 `ignore_text` 特例）；受影响 v6 m3 assist 夹具按 T3 先例同步更新（同版式页改为同文本，镜像重复 AGENDA 页场景）；`distill_index` 仅掩码 ≤3 位纯数字 chunk（页码），4 位以上数字（年份/金额）保留字面 |
| B3 | 无形状级可编辑性验证即写 `editability_verified=True`；`force_track=A` 可绕过 B 类判据 | **已修**：新增 `_shape_level_editable`（对 backing PPTX 目标页探测 SmartArt diagram URI/oleObject/3D chart XML，决定性 False 即降级 B 并记 `shape_level_uneditable:<原因>`；True 记 `+shape_level_verified`；无法验证如实记 `+shape_level_unverified`）；`force_track=B`（安全方向）仍尊重，`force_track=A` 遇 B 类条件一律 `force_track_A_blocked:<原因>` 不可绕过 |
| B4 | recheck `NOT_VERIFIED` 仍总评 PASS；版式仅查重复标题；缓存返回契约外 `PASS_OR_CACHED`；CLI 对 INVALID_INPUT/ISSUES_FOUND 退出 0 | **已修**：报告新增 `pass_scope: "structure_and_post_gate_only"`（PASS 仅代表结构+后置门范围，语义绑定如实 NOT_VERIFIED）；版式检查扩展 `_vertical_void_findings`（结构级竖向空洞，与 pre-lint 同 150px@720p 默认阈值按 slide 高度换算）；缓存命中改为读回原报告 `recheck_verdict`（契约内三值），`ok` 与 verdict 一致；CLI `recheck-deck` 非 ok 时退出码 1 |
| B5 | 契约未投影 `layout_checks`/`title_style_rules`，模板阈值与 preset L2 覆盖不可达（AC-54/55 未闭环） | **已修**：`contracts.py` freeze 时投影——模板 `design_spec.json` 的 `layout_checks`（如存在）← preset profile 的 `layout_checks`/`title_style_rules`（L2 覆盖后）合并进 `design_contract.json`；`preset_loader.py` 新增受治理的字典覆盖键（`layout_checks.vertical_void_px`；`title_style_rules.{min_slides,short_title_max_chars,ratio_threshold,max_question_titles}`），未知内层键/非法值 `INVALID_PRESET_OVERRIDE` 拒绝 |
| B6 | COM 后端未禁宏、未隔离 profile、POWERPNT 残留未登记清理、失败无 checks[] | **已修**：PS 脚本加 `$app.AutomationSecurity = 3`（强制禁宏）+ 逐页 `PAGE n OK/FAIL` 状态行；子进程 `USERPROFILE` 指向临时隔离 profile 目录；启动前快照 POWERPNT PID 登记表，超时/失败后仅 taskkill 新增 PID（仍禁止按进程名全局查杀）；失败 detail 携带 `checks[]`，`--required` 下渲染失败经 `_persist_unverified_render` 落盘含 `checks[]`/`failure_code` 的 UNVERIFIED 报告（不伪报 PASS） |

终审「重要但可延后」项处置：`~/.dsh` 安装副本过期 → **已同步**（三副本 md5 一致）；`--ack` 空列表 argparse 边界（v6 治理测试暴露）→ **已修**（`nargs="*"`）；plan 层 `fact_refs` 全量校验、compiler manifest 记录事实哈希/绑定规则版本、compile 前语义零副作用校验、局部 lint 跨页 NOT_VERIFIED 范围标识 → **延期 v7.1**（不阻断本期：绑定勾稽在 qa-lint pre 已红灯闭环）；COM 后端无真实 Windows E2E → 维持**实验能力标记**，spec 已明示不得作为交付依赖。

终审核对表中「未采纳/未闭环」四项（可见文本校验、Track 实证、构建事实哈希、compile 零副作用）：前两项本轮已闭环（B1/B3），后两项延期 v7.1 并在此记录权威归属。
