# Spec Delta

## ADDED Requirements

### Requirement: Entity & Timing Fact Types With Confidence Fail-Closed
系统 SHALL 扩展 `fact_base.json` 支持 `entity` 事实（必填 `term`/`refers_to`/`entity_kind`，可选 `say[]`/`never[]`/`confidence ∈ {high, medium, low}` 缺省 `medium`）与 `timing` 事实（必填 `system`/`trigger`，可选 `artifact`/`where`/`channel`/`confidence`）；既有三类事实校验与既有 v5 事实基座行为 MUST 保持不变；`confirm-fact-base` 对含 `confidence: low` 条目者 MUST 以 `FACT_LOW_CONFIDENCE` Fail-Closed 拒绝且零写入；计划文本命中已确认 `entity` 事实 `never[]` 禁语时 `save-plan`/`confirm-plan` MUST 以 `BANNED_WORDING` 拒绝并指出违规页与词条。

#### Scenario: AC-52 实体/时点事实确认门、低置信阻断与禁语拦截
- **WHEN** 分别提交（a）含合法 `entity`（`term: CBW`、`entity_kind: system`、`never: ["CBW 坐席"]`）与 `timing`（`system: AI打码`、`trigger: 挂机之后`）事实的 `fact_base.json` 执行 `save-fact-base` → `confirm-fact-base`，（b）含 `confidence: low` 条目的事实基座执行 `confirm-fact-base`，（c）确认后将「CBW 坐席」写入某页标题执行 `save-plan`，（d）仅含既有三类事实的 v5 夹具执行完整确认流程
- **THEN** （a）确认成功且 `confirmed_fact_base_sha256` 覆盖新类型字段，`entity_kind` 仅接受 `{person, system, system_of_systems, process, object}`（非法值拒绝）；（b）以 `FACT_LOW_CONFIDENCE` 零副作用拒绝，修正置信度后可确认；（c）以 `BANNED_WORDING` 拒绝并指出违规页与词条；（d）行为与既有用例完全一致（向后兼容不破坏）。

### Requirement: Declarative Semantic Binding & Cross-Page Consistency
系统 SHALL 支持声明式语义绑定：计划页可携带 `fact_refs[]`（引用事实基座 `fact_id`），SVG 元素可携带 `data-fact-id` 与 `data-fact-value` 属性；`qa-lint --stage pre` MUST 校验（1）声明的 `fact_id` 存在于已确认事实基座，否则 `UNKNOWN_FACT_REF` 阻断；（2）同一 `fact_id` 的 `data-fact-value` 跨页归一化后必须一致且与事实基座规范值/`allowed_wording` 相符，冲突以 `FACT_BINDING_CONFLICT` 红灯阻断并列出全部冲突页（同一事实在泳道图与表格两处相反即 F01 复现场景）；（3）`visual_carrier ∈ {timeline, swimlane, matrix, table}` 且零绑定的页面记入非阻断黄灯 `UNBOUND_STRUCTURED_PAGE` 清单。绑定校验 MUST 在渲染前执行、零副作用拒绝。

#### Scenario: AC-53 跨页绑定冲突红灯阻断与 F01 复现
- **WHEN** 提交两页 SVG：页 A 泳道条声明 `data-fact-id="f_timing_dama" data-fact-value="挂机之后"`，页 B 表格单元格声明同 `data-fact-id` 但 `data-fact-value="通话进行中"`；以及提交引用不存在 `fact_id` 的页面、和 `visual_carrier="swimlane"` 但无任何绑定的页面
- **THEN** 冲突组合以 `FACT_BINDING_CONFLICT` 阻断 `build-pptx` 并列出页 A/页 B 与双方取值；未知引用以 `UNKNOWN_FACT_REF` 拒绝；未绑定的结构化页仅记黄灯 `UNBOUND_STRUCTURED_PAGE` 不阻断；全部拒绝零副作用。

### Requirement: Layout Integrity Checks (Rule Family B)
系统 SHALL 在 `qa-lint --stage pre` 增加版式完整性检查族（非阻断黄灯 `rule_id` 前缀 `LAYOUT_*`）：孤儿结论线（契约骨架声明的结论线存在但其结论句带内无文本）、正文区竖向空洞（最长连续空白 > 阈值，默认 `150px`）、跨页重复标题、同级同类元素样式不一致（同角色同尺寸带内填充/描边家族不同）；结论线位置与空洞阈值 MUST 从 `design_contract.json` 骨架/契约字段读取（模板相关，禁止硬编码到引擎），契约未声明时按默认值执行并在报告中标注 `threshold_source: default`。

#### Scenario: AC-54 孤儿结论线、竖向空洞、重复标题与样式不一致检出
- **WHEN** 分别提交（a）含结论线矩形但结论句带内无文本的 SVG，（b）正文区存在 391px 连续空白的 SVG，（c）两页标题完全相同的计划，（d）同排 5 个编号方块中 2 个填充/描边家族不同的 SVG
- **THEN** 四类分别产出 `LAYOUT_ORPHAN_CONCLUSION_LINE`、`LAYOUT_VERTICAL_VOID`、`LAYOUT_DUPLICATE_TITLE`、`LAYOUT_SIBLING_STYLE_DRIFT` 黄灯 findings（含 `page_id`、度量值与阈值来源），不阻断构建但进入 `qa_report.json` 与评审证据链。

### Requirement: Title Style Yellow Gate at confirm-plan
系统 SHALL 在 `confirm-plan` 对全册标题执行 5 条机检规则并产出 `title_style_warnings[]`（黄灯）：短标题（≤9 CJK 字符）占比 ≥1/3、「A，B」两分句式占比 ≤1/3、疑问句标题 ≥2、标题不以抽象后缀（机制/范围/类型/变化/思路/边界/分工/问题/流程）结尾、标题含至少一个动作词；存在未 ack 警告时 `confirm-plan` MUST 以 `TITLE_STYLE_UNACKED` 拒绝，要求 `--ack-title-style <warning_id,...>` 逐项显式放行后方可确认；警告与 ack 记录 MUST 写入计划确认回执供评审链追溯。规则阈值 MUST 可通过 `presets/` 规则档案覆盖（L2 级，受既有 `INVALID_PRESET_OVERRIDE` 治理约束）。

#### Scenario: AC-55 标题风格黄灯逐项 ack 与放行
- **WHEN** 提交 12 页全部为抽象后缀名词标题（0 短标题、0 问句）的计划执行 `confirm-plan`，随后携带覆盖全部 `warning_id` 的 `--ack-title-style` 重试；以及提交满足全部 5 条规则的计划直接确认
- **THEN** 首次以 `TITLE_STYLE_UNACKED` 拒绝且零修改 `storyline_plan.json` 确认态；ack 后确认成功且回执含逐条警告与 ack 记录；合规计划无警告直接确认（不强制 ack 参数）。

### Requirement: Read-Only Deck Recheck for Human-Edited PPTX
系统 SHALL 提供 `recheck-deck --workspace <dir> --run-id <id> --pptx <path>`：对人工编辑后的 `.pptx` 执行后置 OOXML QA、版式完整性（经逐页结构解析）与语义绑定勾稽（对可提取的声明属性），产出不可变 `.review/rechecks/<recheck_id>/recheck_report.json`（含输入文件 SHA-256、逐项检查结论与 `recheck_verdict ∈ {PASS, ISSUES_FOUND, INVALID_INPUT}`）；该命令 MUST 只读 `run_state.json`/`build_manifest.json`/`qa_report.json`（调用前后快照一致）、MUST NOT 签发或续期交付证书（`delivery_eligible` 不出现在报告中）、MUST NOT 修改任何既有评审/渲染产物；输入为 `.pptm`、越界路径或损坏归档时以既有 Fail-Closed 错误码拒绝。

#### Scenario: AC-56 人工改稿重验独立报告与运行态零写入
- **WHEN** 对交付后被人工修改 3 页的 `.pptx` 调用 `recheck-deck`，随后检查 `run_state.json`/`delivery-gate` 行为；以及对 `.pptm` 与越权路径调用
- **THEN** 生成独立 `recheck_report.json`（记录改动文件哈希与逐项结果，`recheck_verdict` 如实反映问题），`run_state.stage` 与既有报告字节不变，`delivery-gate` 仍按原导出哈希裁决（不因 recheck 通过而放行）；非法输入 Fail-Closed 拒绝且零落盘（`INVALID_INPUT` verdict 仅经 CLI JSON 返回，不创建 recheck 目录）；PPTX 中无法读回的语义绑定属性 MUST 如实标记 `NOT_VERIFIED`，不得据此宣称语义复检 PASS。

### Requirement: Windows PowerPoint COM Renderer Backend
系统 SHALL 在 `render_preview.py` 的 `RendererBackend` 协议下新增 Windows PowerPoint COM 后端（经 PowerShell 子进程驱动，零新增 Python 依赖），本期 MUST 标记为实验能力（无真实 Windows E2E 验收前不得作为交付依赖）：打开 deck MUST 只读/无窗口/禁宏/禁保存并使用隔离 profile，结束时 finally 先 Close 再 Quit；MUST 仅清理本后端 PID 登记快照之外新增的 `POWERPNT` 进程（MUST NOT 按进程名全局查杀）；路径经参数/环境变量传递；后端顺序 MUST 为 LibreOffice → COM（仅 win32）→ 无渲染器；`--required` 语义不变且 MUST NOT 伪报 PASS；逐页导出失败 MUST 记入 `render_report.json` 的 `checks[]`。

#### Scenario: AC-57 COM 后端可用性探测、卡死进程兜底与非 win32 行为不变
- **WHEN** 在 `win32` 环境 LibreOffice 缺失时调用 `render-preview --required`（含模拟卡死 `POWERPNT` 进程场景），以及在非 `win32` 环境无渲染器时调用
- **THEN** `win32` 下 COM 后端被选中，禁宏经 `AutomationSecurity` 强制、启动前登记 `POWERPNT` PID 快照、导出前清理卡死进程、结束后仅按登记 PID 清理新增残留（不按进程名全局查杀）；COM 不可用时按既有语义落盘 `UNVERIFIED`（含 `checks[]` 与 `failure_code`）并返回 `RENDERER_UNAVAILABLE`；非 `win32` 行为与既有用例完全一致（`SKIPPED_NO_RENDERER` / `RENDERER_UNAVAILABLE`）。
