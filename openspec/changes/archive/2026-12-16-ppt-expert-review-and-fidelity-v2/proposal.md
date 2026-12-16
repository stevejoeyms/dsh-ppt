Threat Model: `T1 单人本机受信任环境 / T2 团队内网可信工作区`（CLI、工作区与模板由受信用户/团队维护）。

# Proposal: Review & Fidelity Hardening (`2026-12-16-ppt-expert-review-and-fidelity-v2`)

## Why
基于对 3 套公司 PPT 方案的独立交叉评审（Codex `gpt-6.3-astra m` 与 Kimi `k3.1-pro h`），现有 `dsh-ppt-expert` 的核心图形与冻结骨架已完整，但存在 5 个可观测质量与保真缺口：
1. 盲审缺少上下文隔离与结构化「采纳表」（`review_report.json`），易退化为作者自检；
2. 锚点示例标题与矩阵/表格轴缺乏契约约束，且 G1/G3 事实证据链尚未进入确定性计划与校验；
3. `themes` 缺少 `brand_compliance` 可信度声明，易混淆近似色板与官方认证规范；
4. `roundtrip_patch` 提交前未原子运行 `run_qa_gate()`，且未消费上游 `ppt-master` 四桶回执（`passthrough/cloned_passthrough/patched/rebuilt`），另有百页字典序排序与 `qa_lint` 几何边界细节缺口；
5. 发布门禁（`run_gate.py` / `archive_check.py`）未将 `templates/`、`third_party/ppt-master/`、`SKILL.md` 双副本一致性与打包载荷全 ASCII 路径纳入认证。

## Observable Outcomes
- 新增 `presets/blind_review.md` 与 `save-review-report` 落盘 `review_report.json`（含 `accept/reject/needs_user` 采纳表与 `is_isolated` 标记）。
- `themes` 与 `design_contract` 支持并校验 `brand_compliance`（不污染几何 `tokens_hash`）；`storyline_plan.json` 校验定量页 `evidence_refs`/`period`/`unit`/`data_class`、跨页 `fact_id` 一致性与表格页轴契约。
- `roundtrip_patch` 原子运行 `run_qa_gate()` 后提交，解析并验证上游四桶回执（纯交付/未点名页零重建），修复百页数值排序、`qa-lint --stage pre` 活跃源切换及 `qa_lint.py` `NaN`/`pt->px`/`<tspan>`/6区完备性；新增 `render-preview` 接口（无 LibreOffice/Office 时输出 `SKIPPED_NO_RENDERER`，不假 PASS）。
- `run_gate.py` / `archive_check.py` 扩展树摘要、必需步骤集、双副本 `SKILL.md` 同步校验、打包载荷 ASCII 校验与 `--require-committed` HEAD 核验（新增 `AC-16..AC-20`）。

## Out of Scope
- 不照搬方案 1 的 95 套上下文加载集、两阶段人工确认或全量文档入主运行时；
- 不引入方案 2 的日文词表规则或“至少 3 缺陷 / 70 分制”硬门；
- 不实现通用 `HTML -> 可编辑 PPTX` 转换、DSH `/preview` 反代或 `text_measure.py calibrate` 强制硬门。
