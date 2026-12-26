# Delta Spec: qa-and-patch-engine

## ADDED Requirements

### Requirement: 声明式绑定可见文本边界、否定守卫与混合字段安全排序
系统 SHALL 在 `semantic_bindings.py` 中统一裁决声明式事实绑定：可见文本匹配 MUST 满足数值/词边界约束与中英双语否定窗口守卫（禁止反向子串包含），带 `data-fact-value` 但可见文本为空 MUST 报 `FACT_BINDING_TEXT_MISMATCH`，跨页勾稽对混合有/无 `data-fact-field` 的键排序 MUST 不抛出 `TypeError`。

#### Scenario: AC-63 可见文本边界、否定守卫与混合字段勾稽
- **WHEN** SVG 元素声明 `data-fact-id` 与 `data-fact-value`（如 `10%` 或时点 `挂机之后`），或跨页混用带 `data-fact-field` 与不带 `data-fact-field` 的绑定
- **THEN** 精确边界正例（如 `同比提升 10%`）通过；`110%`、`10.5%`、`1`、`并非挂机之后`、`not after hangup` 以及空可见文本均 MUST 以 `FACT_BINDING_TEXT_MISMATCH` 红灯阻断且零写入；混合字段跨页排序不崩溃。

### Requirement: 禁语 `never[]` 全链路统一裁决（Plan + SVG + PPTX）
系统 SHALL 合并 `facts[kind=="entity"].never[]` 与 `brief.constraints.banned_phrases[]` 作为唯一禁语池，在 Plan（仅面向听众文案白名单，排除 `out_of_scope`/`internal_notes` 等内部字段）、SVG 可见文本及 PPTX 可见文本（含表格与图表，覆盖 `qa-gate` 与 `recheck-deck`）统一以 `BANNED_WORDING` 红灯拦截。

#### Scenario: AC-64 全链路禁语拦截与内部备注豁免
- **WHEN** 禁语仅出现在 Plan 的 `out_of_scope` 中时通过；当禁语（含全角/大小写变体）出现在 Plan 听众字段、SVG `<tspan>` 或人工改稿 PPTX 表格/图表中
- **THEN** 对应门禁（`save-plan`/`qa-lint --stage pre`/`lint_post_pptx`/`recheck-deck`）MUST 以 `BANNED_WORDING` 红灯拒绝（`recheck-deck` 返回 `ISSUES_FOUND`），且失败时不覆盖既有计划或修改 `run_state.json`。

### Requirement: 版式完整性背景/层过滤与 `recheck` 空区间保护
系统 SHALL 在 SVG 版式检查中排除 `<defs>`/`master`/`layout` 与覆盖 ≥85% 画布面积的背景 `<rect>`，支持 `<rect>`/`<line y1/y2>`/`<path>` 结论线 Y 区间计算，并在 `recheck.py` 区间合并结果少于 2 个时安全跳过不抛异常。

#### Scenario: AC-65 背景矩形过滤、line/path 结论线与 recheck 空区间安全
- **WHEN** 含全画布背景 `<rect>` 的 SVG 存在 350px 正文竖向空洞、`<line data-role="conclusion_line" y1="500" y2="500"/>` 孤立无结论文本、或 PPTX 重叠形状合并后仅剩 1 个区间
- **THEN** 系统 MUST 检出 `LAYOUT_VERTICAL_VOID` 与 `LAYOUT_ORPHAN_CONCLUSION_LINE`，且 `recheck-deck` 不因空 `max()` 抛异常并继续完成其余版式检查，对 `run_state.json` 零写入。

### Requirement: 通用 Deck Brief 契约、对齐卡防篡改与向后兼容哈希
系统 SHALL 支持在 `fact_base.json.brief` 存储领域无关的通用简报（含 `deck_purpose`、`language`、`core_thesis`、`audience`、`scope`、`tone` 可选 `samples`、`required_claims[]`、`constraints` 及 `glossary_packs[]`/`extensions{}` 拓展槽），在 `save-fact-base` 落盘《一页纸业务对齐卡》（`fact_base_alignment_card.md`）并记录 `alignment_card_sha256`；`confirm-fact-base` MUST 校验卡片零漂移并支持 `--expected-sha256` 校验；无 `brief` 的历史 `fact_base.json` 哈希 MUST 保持字节不变。

#### Scenario: AC-68 通用 Brief 校验、兼容哈希与对齐卡防篡改
- **WHEN** 新 `run_schema="7.1"` 提交含 0 条语气样本的通用 Brief 并执行 `save-fact-base` → `confirm-fact-base --expected-sha256 <prefix>`
- **THEN** 正常路径生成对齐卡并确认成功且不泄露明文 `review_token`；缺失 `brief` 报 `BRIEF_REQUIRED`；篡改对齐卡一字节报 `ALIGNMENT_CARD_DRIFT`；`--expected-sha256` 不匹配报 `FACT_BASE_SHA_MISMATCH`；所有失败分支零写入且旧无 `brief` 哈希不变。

### Requirement: 语义化 Storyline Plan 前置校验与必绑落地
系统 SHALL 支持 `storyline_plan.json` 声明 `brief_ref`、`storyline_arc[]`、每页 `arc_id`/`story_role`/`fact_refs[]`/`claim_refs[]`/`required_bindings[]`；`save-plan`/`confirm-plan` MUST 立即拦截未知语义引用（`UNKNOWN_SEMANTIC_REF`）与未覆盖的 `must` 主张（`REQUIRED_CLAIM_UNCOVERED`）；`qa-lint --stage pre` MUST 拦截未在 SVG 落地的 `required_bindings`（`REQUIRED_BINDING_MISSING`）。

#### Scenario: AC-69 语义引用左移拦截、必落主张覆盖与必绑 SVG 校验
- **WHEN** 计划引用未知 `arc_id`/`fact_id`/`claim_id`/非法 `field`，或遗漏 `brief.required_claims[priority=="must"]`，或 SVG 遗漏计划声明的 `required_bindings`
- **THEN** `save-plan`/`confirm-plan` MUST 立即以 `UNKNOWN_SEMANTIC_REF` / `REQUIRED_CLAIM_UNCOVERED` 拒绝且不覆盖既有计划文件；`qa-lint --stage pre` MUST 以 `REQUIRED_BINDING_MISSING` 红灯阻断。

### Requirement: 分层 `deck_context` 预算注入与 `STALE_SLIDE_CONTEXT` 过时页阻断
系统 SHALL 在 `get-slide-brief` 中确定性派生带 token 预算的 `deck_context`（P0 论点/全量禁语/本页事实/必绑提示永不截断；P2 超预算优雅裁减并记 `truncated_sections`）与 `context_sha256`；`compile-slide` MUST 将语义依赖摘要写入 `pages/<id>/meta.json`；`build-pptx` 与 `qa-gate` 发现已编译页摘要过期 MUST 以 `STALE_SLIDE_CONTEXT` 阻断并精确列出 `stale_slide_ids`。

#### Scenario: AC-70 分层上下文保底与过时页精准阻断
- **WHEN** 在极小预算下调用 `get-slide-brief`，或在编译页面后修改事实/相邻页并重确认计划但未重编译受影响页直接执行 `build-pptx`
- **THEN** P0 字段 100% 保留且 `truncated_sections` 诚实记录裁减项；`build-pptx` MUST 以 `STALE_SLIDE_CONTEXT` 阻断（不覆盖旧 `.pptx`），仅标脏受影响页；重编译后构建通过；历史无 `context_sha256` 的 `meta.json` 平滑兼容。
