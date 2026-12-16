# 全局交付宪法与质检红线（`presets/constitution_and_qa.md`）

> 本文件为 LLM Planner / Executor / Blind Critic 的可读规范；所有可机检阈值、L1 锁定项与评审门控枚举的唯一机器真源（SSOT）位于 `l1_locks.yaml`、`review_rules.yaml`、`profiles/*.yaml` 与 `slide_patterns.yaml`。

## 1. 五层不可逆裁决栈
1. **L1 真实与边界**（一票否决，严禁覆盖）：事实准确、数字勾稽（Tie-out）、视觉零失真（0 基线、同比例尺、禁用 3D/无因果双轴/超 4 块饼图）、不确定性显性标注。
2. **L2 受众任务与媒介**：开画前锁定消费模式（异步自阅读 15–25% 留白 vs 现场口头宣讲 35–50% 留白）。
3. **L3 叙事与信息关系**：Storyline 连贯，单页按底层逻辑关系选择 16 个核心 Patterns 之一。
4. **L4 视觉语义与功能性美学**：75-20-5 色比、IBCS 语义填充（实心=实际 / 空心=计划 / 斜线=预测 / 浅灰=上期）、WCAG 2.2 对比度（正文 >=4.5:1，大字 >=3:1）与黑白灰度零丢失双重编码。
5. **L5 表达风格与装饰**：品牌氛围按需叠加，纯装饰噪声一律删除。

## 2. 6 项一票否决硬门控（G1–G6）
- **G1 事实与勾稽错误**：跨页数字矛盾、分项之和不等于总数且无四舍五入说明、增长率算错。
- **G2 视觉失真误导**：柱/条/面积图截断零基线、同页同类指标比例尺不一、双轴拼凑虚假相关。
- **G3 无源主张与过度外推**：核心决策数据缺失来源/时间/单位，或标题显著超出证据支撑。
- **G4 自相矛盾或目标缺失**：正文数据推翻标题主张；决策类缺少明确选项/建议/待决事项。
- **G5 隐瞒关键边界与风险**：省略重大前置依赖、限制或核心风险。
- **G6 媒介错配与卫生越界**：现场宣讲放密字墙 / 异步发空洞词页；未清理占位符（`TBD`/`Lorem`/`{{...}}`）或未脱敏内容。

## 3. 双级 1–4 分评估与 5 遍快扫
- **Deck 级**：① 目标与受众清晰度 ② Storyline 连贯性 ③ 证据链与边界透明度 ④ 场景任务完成度。
- **Slide 级**：① 页面职责 ② 观点-证据匹配 ③ 图表选型 ④ 视觉层级与语义一致 ⑤ 排版精度与场景适配。
- **5 遍快扫**：纯标题通读 → 遮标题穿透 → 数据勾稽审计 → 3 秒扫视/眯眼/黑白灰度三联测 → PDF 快翻 6 区零跳动检查。
- **独立盲审与采纳表**：按 `presets/blind_review.md` 与 `presets/review_rules.yaml` 执行隔离上下文盲审并调用 `save-review-report` 落盘不可变 `.review/reviews/round_NNN.json` 与 `review_report.json`；严格证据绑定至当前 `render_report.json` 逐页 PNG 哈希（禁 `contact-sheet.png` 佐证 `G1..G3` 或 `resolved`），`UNKNOWN` 不等同于 `PASS`，仅 `accept` 项进入 `apply-review-patch`（单轮软缺陷上限 `max_soft_findings_per_round: 2`）；矩阵/表格页同时核查「轴先于格」四要素（`row_axis` / `column_axis` / `claim_served` / `row_granularity`）。
- **品牌可信度边界**：遵守 `design_contract.theme.brand_compliance`（`generic | approx | verified` 与 `logo_policy`）；`approx` 严禁宣称官方规范，`logo_policy: none` 严禁自行绘制客户 Logo。
- **Win/Mac/WPS 跨端红线**：文本与图表显性声明 `<a:latin>` 与 `<a:ea>`；文本框预留 10%–15% 宽度余量；禁用 `normAutofit`、SmartArt 与高危 SVG `<filter>`/`<mask>`；表格显性声明列宽与单元格边距。
