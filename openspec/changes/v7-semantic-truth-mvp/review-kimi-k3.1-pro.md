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

## 封板复核（Kimi k3.1-pro round 2，封板提交 7f33a65 后）

第二轮只读 review 结论仍为「需返工」，提出 5 项阻断（B3/B2 残留、AC-54 不完整、AC-61 不符场景、封板证据不可信）。逐项处置：

| # | 阻断项 | 处置 |
|---|---|---|
| K2-1 | B3/AC-59 未修：`materialize_variants` 用变体序号 `pos+1` 而非源页号 `page_number` 做形状级探测；探测 `None`（无法验证）仍写 `editability_verified=True` | **已修**：改用 `variant["page_number"]`（缺省回退 `pos+1`）；`editability_verified = (probe is True)`——`None` 记 `+shape_level_unverified` 且 `editability_verified=False`，`assert_editable_variant` 以 `REFERENCE_ONLY_VARIANT` 拒绝编译并明示「Track A 但形状级未验证」；`force_track` 逻辑不变。测试：`test_materialize_probe_uses_source_page_and_none_is_not_verified`（断言探测调用页号 `[7,9,3]`、None 不标 verified、未验证编译阻断） |
| K2-2 | B2/AC-58 部分修：`distill_index` 掩码所有 ≤3 位纯数字 chunk，正文/阶段数如「3」「4」仍会被误当页码导致误并；年份/阶段数反例测试缺失 | **已修**：改为仅当纯数字 chunk 等于**本页自身页码**（`int(chunk) == page_number`，≤4 位）才掩码为 `#`；年份（2024/2025）、正文阶段数（3/4）、金额等一律保留字面。新增 `TestTextSignatureMasking` 三例（页码标签掩码→同签名；年份不同→异签名；非页码数字→异签名） |
| K2-3 | AC-54 不完整：结论线带宽 ±4px 硬编码未读契约；`LAYOUT_SIBLING_STYLE_DRIFT` 只查填充不查描边、不分角色 | **已修**：`_lint_page_layout` 读取 `layout_checks.conclusion_band_px`（默认 4.0，findings 带 `threshold`/`threshold_source: contract|default`）；`preset_loader._DICT_OVERRIDE_KEYS["layout_checks"]` 增加 `conclusion_band_px` 受治理覆盖（契约投影经既有 profile 合并路径）；同级样式漂移改为按 `data-role`+尺寸分桶，比较 fill 与 stroke 两族。测试：`test_conclusion_band_default_and_contract_override`、`test_sibling_drift_detects_stroke_and_respects_role` |
| K2-4 | AC-61 不符场景：尺寸超限提前返回，130MiB/21 页只报尺寸不报页数/双不可行维度 | **已修**：`check_entry_budget` 先判 case-deck 少页 `SOURCE_ENTRY_MISMATCH`，随后统一收集 `violations` + `exceeded_dimensions`（file_size_bytes/slide_count/master_count/raw_layout_count）；两入口均不可行时 `details` 不含 `suggested_entry` 且在 message 明示无入口可接受。测试：`test_over_budget_reports_both_dimensions_without_suggestion`、`test_case_deck_under_min_slides_mismatch` |
| K2-5 | 封板证据：verification 宣称的 A8 ack、合法 recheck/缓存/CLI、COM 失败/PID/UNVERIFIED 持久化测试不存在；AC-62 映射到不含 `recheck-deck` 的旧节点测试；v7 场景证据 step_status 误记 `python_unittest`；`offline_deps_audit` 缺包静默跳过 | **已修**：补齐真实测试——`workflow._resolve_title_style_acks` 抽为可测纯函数 + A8 测试（未知 id/未 ack 全拒、全 ack 放行）；`TestRecheck` 增加合法 recheck（报告字段/`NOT_VERIFIED`/`pass_scope`/无 `delivery_eligible`/状态零写入/缓存读回）与 CLI 退出码测试（ISSUES_FOUND 与 INVALID_INPUT 均 rc=1）；`TestComBackend` 增加渲染失败落盘 UNVERIFIED（`failure_code` + `checks[]`）；节点契约测试 9 增加断言 `recheck-deck ∈ ALLOWED_COMMANDS`、SKILL.md 含 `recheck-deck`/`ack-title-style`/`alignment`（AC-62 证据覆盖）；`run_gate.py` 场景 `step_status` 对 `tests/test_v7_*` 指向 `python_pytest_v7`；verification 覆盖文字按真实测试校正；封板提交后复跑 Gate（提交态 head） |

**未采纳/保留**：
- 「每 AC 单代表用例」：`SCENARIO_EVIDENCE_MAP` 既有约定（AC-01..62 一致），代表用例仅作证据索引，全量执行由 Gate 的 `python_unittest`（96）+ `python_pytest_v7`（73）步骤承担；多 ref 证据表（AC→[refs]）记 v7.1 候选。
- `offline_deps_audit` 对缺失 tgz 跳过：`dist/` 已 gitignore（干净克隆无离线包），保留现状；审计对已存在包逐文件 SHA-256 严格比对。

## 封板复核 round 3（Kimi k3.1-pro，round-2 修复提交 bcf4a4e 后）

第三轮复核仍判「需返工」，逐项处置：

| # | 复核意见 | 处置 |
|---|---|---|
| K3-1 | 真实 preflight（`distill.py` 体积预检 / `check_source_budget`）仍尺寸超限提前返回，130MiB/21 页缺页数维度 | **已修**：`distill_template` 体积超限分支改用 zip 目录计数 slide（不调用 `Presentation`，兼容既有「大文件不打开」测试）并将 `slide_count` 维度与 `exceeded_dimensions` 一并填入；`check_source_budget` 改为委托 `check_entry_budget("standard", ...)`，超限时同时列明全部维度与 `exceeded_dimensions`，两入口不可行时无 suggestion。测试：`test_check_source_budget_reports_size_and_slide_dimensions` |
| K3-2 | 掩码按「等于本页页码」仍有正文同值反例（第 3/4 页正文「3」/「4」被掩码） | **已修**：掩码改为按形状来源判定——仅 `role ∈ {sldNum, ftr, dt}` 或位于页面底部边带（bbox y_top ≥ 85% 页高且高度 ≤ 12%）的短纯数字 chunk 掩码为 `#`；正文任意数字（含恰好等于页码者）保留字面。测试：`test_page_number_label_at_page_bottom_is_masked`、`test_body_digits_stay_literal_even_when_equal_to_page_number`、年份反例 |
| K3-3 | plan `fact_refs[]` 未校验（AC-53 声明侧） | **已修**：`qa_lint` pre 读取 `storyline_plan.json` 每页 `fact_refs[]`（字符串或 `{fact_id}` 对象），任一 id 不在已确认 `fact_base.json` 中即以红 `UNKNOWN_FACT_REF` 阻断。测试：`test_plan_fact_refs_unknown_id_blocks` |
| K3-4 | `confirm-template` 前审阅流程未消费 `mode_review_manifest.json`（AC-60） | **已修（流程侧）**：SKILL.md 步骤 1 明确 case-deck/analysis（M1）蒸馏产出的 `mode_review_manifest.json` 为确认前必须消费的逐模式复核清单（聚类仅用于缩小复核范围）；机器侧将清单摘要写入确认回执留待 v7.1（记录为延期项） |
| K3-5 | SKILL.md 对齐段缺「四表」与「退出条件」（AC-62） | **已修**：步骤 2 补齐四表（实体表 entity、时点表 timing、对齐结论表 alignment[]、禁语表 never[]）与退出条件（七必问全部有结论、无 `confidence: low`、四表固化进 `fact_base.json` 且 `confirm-fact-base` 通过，未满足不得 save-plan）；三副本同步 md5 一致 |
| K3-6 | 节点契约测试未测合法/越界 recheck（AC-62） | **已修**：节点测试 9 增加插件层 `recheck-deck` 无效输入（`.pptm` → `INVALID_INPUT` 且不创建 recheck 目录）与越界路径（`INVALID_INPUT`/`INVALID_PATH`）断言；合法 recheck 报告/缓存/零写入由 pytest `TestRecheck` 覆盖 |
| K3-7 | recheck 仅查两类版式（AC-56） | **已修**：新增 `_sibling_style_drift_findings`（同尺寸同类型 ≥3 形状按 fill/stroke 族比较），报告 layout_findings 现覆盖重复标题、结构竖向空洞、同级样式漂移三类；结论线角色语义不可从 PPTX 读回，记入已知边界。测试：`test_recheck_detects_sibling_style_drift` |
| K3-8 | COM 不可用错误码不符 `RENDERER_UNAVAILABLE`（AC-57） | **已修**：COM 后端零导出（无 PNG 且 rc≠0/逐页失败）改抛 `RENDERER_UNAVAILABLE`（detail 含 checks[]）；部分页失败仍 `RENDER_PREVIEW_FAILED`；超时保持 `RENDER_PREVIEW_FAILED` 并清理登记 PID |

**保留/延期**：`confirm-template` 回执内嵌 mode manifest 摘要 → v7.1；每 AC 多证据 ref 表 → v7.1；Windows 真机 COM E2E 维持实验能力延期。
