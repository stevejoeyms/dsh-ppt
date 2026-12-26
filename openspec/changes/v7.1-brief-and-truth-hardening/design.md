# Design

> 威胁模型：T1 单人本机受信任环境。严守 `third_party/ppt-master` 字节零修改、`plugins/ppt-expert/index.js` <= 250 LOC、零新增第三方依赖、三端 `SKILL.md` 字节一致、向后兼容所有历史 v4/v5/v6/v7 资产。

## 1. 模块边界与 SSOT 权威表

| 模块 | SSOT 职责 | 核心不变量 | 消费点 |
|---|---|---|---|
| `brief.py` *(新)* | 通用 `fact_base.json.brief` 校验/归一化、《一页纸业务对齐卡》渲染与 SHA-256、UI Schema 导出 | 领域无关；空/缺 `brief` 不改变旧 `fact_base_sha256`；`tone.samples` 可选（0..N） | `facts.py`, `workflow.py`, `deck_context.py`, V2 DSH UI |
| `semantic_bindings.py` *(新)* | 全链路禁语裁决（Plan 白名单 + SVG + PPTX）+ 绑定可见文本边界/否定守卫 + 可插拔 `kind` 注册表 | 禁语归一化（NFKC+casefold）与匹配仅此一处；数值边界防 `10%` 匹配 `110%`；中英否定窗口防误放行 | `facts.py`, `workflow.py`, `qa_lint.py`, `recheck.py` |
| `deck_context.py` *(新)* | 分层 `deck_context` 构建（token 预算 + P0 永不截断）、`binding_hints`、`context_sha256` 与过时页检测 | P0（论点/禁语/本页事实/必绑提示）永不截断；历史无 `context_sha256` 的 `meta.json` 平滑跳过 | `workflow.py`, `compiler.py`, `qa_lint.py` |
| `runtime_paths.py` *(扩)* | 唯一渲染器二进制发现 `find_soffice()` / `find_pdftoppm()` | 顺序：`PPT_EXPERT_*` → 包内 `renderers/` → `PATH` → OS 标准目录 | `preflight.py`, `render_preview.py` |

## 2. 兼容性与拓展性设计

- **向后兼容**：
  - Python `init_run(..., brief_gate="optional")` 默认保持 `run_schema="5.0"`，全部 v4/v5/v6/v7 单测零破坏；CLI `init-run` 默认 `--brief-gate required` 写 `run_schema="7.1"`（提供 `--brief-gate optional` 平滑逃生口）。
  - `canonical_fact_base_sha256` 仅当 `brief` 非空时纳入 `"brief"` 键；v5/v7.0 golden 哈希零漂移。
  - `qa_lint.py` 重导出 `_fact_canonical_values`/`_norm_binding_value`；`facts.py` 保留 `check_banned_wording(rdir, plan_doc)` 签名；`lint_post_pptx` 新增关键字参数 `fact_doc=None`；`materialize_variants` 仅在 `slide_part` 非空时传关键字参数以兼容 2 参测试 mock。
- **前向拓展性**：
  - `brief.brief_schema_version` + `brief.extensions: {}`（透传并入哈希）+ `brief.glossary_packs: []`（安全 ID 校验，v8 接入跨项目术语包）+ `get_brief_schema_descriptor()`（供 V2 DSH UI 动态表单渲染）。
  - `semantic_bindings.register_fact_kind_handler(kind, fn)` 支持未来扩展新事实类型与语种否定词表。

## 3. 关键技术决策

1. **Brief 并入 `fact_base.json`（两道确认门）**：不建独立 `deck_brief.json` 以免形成第二真源或增加第三道审批；改 Brief 自动沿既有 `save-fact-base` 链路作废计划与构建。`no_external_facts: true` 仅豁免外部统计表与 `sources[]`，允许并校验 `brief` 与 `entity`/`timing`/`alignment`。
2. **确认防篡改**：`save-fact-base` 原子写 `fact_base_alignment_card.md` 并记录 `alignment_card_sha256`；`confirm-fact-base` 核验磁盘卡片与当前 `fact_doc` 重算摘要一致（否则 `ALIGNMENT_CARD_DRIFT`），并支持 `--expected-sha256` 前缀/全量核验（否则 `FACT_BASE_SHA_MISMATCH`），失败零写入。
3. **语义化 Plan 左移校验**：`save-plan`/`confirm-plan` 立即拦截 `UNKNOWN_SEMANTIC_REF`（未知 `arc_id`/`fact_id`/`claim_id`/非法 `field`）、`BRIEF_REF_MISMATCH` 与 `REQUIRED_CLAIM_UNCOVERED`（`priority=="must"` 主张未落页）；`qa-lint --stage pre` 核验 `required_bindings[]` 落地（缺则 `REQUIRED_BINDING_MISSING`）。
4. **绑定与禁语权威裁决**：
   - 可见文本匹配：取消 `nt in nv` 反向包含；数值/字母采用正则边界；匹配起点前 8 字符（或前 2 词）命中中英否定词且值本身非否定开头即 `FACT_BINDING_TEXT_MISMATCH`；带 `data-fact-value` 但可见文本为空一律拒；跨页排序键用 `(fid, field is not None, field or "")` 消除 `TypeError`。
   - 禁语全链路：Plan 仅扫面向听众文案白名单（排除 `out_of_scope`/`internal_notes`/`fact_refs` 等）；SVG 扫可见 `<text>/<tspan>`；PPTX（`qa-gate` + `recheck-deck`）扫可见页 `<a:t>` 及 `ppt/charts/*.xml`。中文按 NFKC 短语匹配，纯 ASCII 按词边界匹配。
5. **版式与 `recheck` 修复**：SVG 布局分析跳过 `<defs>`/`<clipPath>`/`<mask>`/`master`/`layout` 及覆盖 ≥85% 画布面积的背景 `<rect>`；结论线统一解析 `<rect>`、`<line y1/y2>`、`<path>` 的 Y 区间；`recheck._vertical_void_findings` 在合并区间 `< 2` 时安全跳过。
6. **蒸馏完整性**：
   - `distill_catalog.py` 维持 `seen_eids`：无碰撞沿用旧 `exp_<8hex>`，碰撞时按 `(exp_key, anchor text_signature/page_id)` 生成稳定确定性唯一 ID；`verify_coverage` 强校验 `expression_id`/`variant_id` 唯一与归属一致。
   - `distill_tracks.py` 改用 `ZipFile` + `parse_xml_safe`，优先按 `slide_part` 定位 XML 并扫描 `_rels` 指向的 `ppt/charts/*.xml` 检测 3D 图表（无隐藏页偏移问题）。
   - `evaluate_m1_gate` 按 `severity != "info"` 过滤告警；`preflight_source` 统一委托 `check_entry_budget` 汇总全维度；`case-deck` 建议命令修正为含 `--entry case-deck --v6`。
7. **COM 实验后端隔离**：`resolve_renderer("auto")` 跳过 `experimental=True`；显式 COM 报告强制 `delivery_eligible=False, experimental=True` 且 `delivery-gate` 拒绝；PID 快照失败返回 `None` 并禁止 `taskkill`，清理仅限可靠归属进程，回收临时 profile 目录。
8. **离线免安装闭环**：`preflight.py` 与 `render_preview.py` 共用 `runtime_paths.find_soffice/find_pdftoppm`；`cli.py` 对 `preflight` 失败返回退出码 1；`runtime.js` 自动将 `<engineRoot>/.deps` 拼入子进程 `PYTHONPATH`；`use_offline.ps1` 移除全局 User `PYTHONPATH` 写入并同步重建 `use_ppt_expert.cmd`；`run_gate.py` 审计纳入 `locale/*.json`。
9. **分层 `deck_context` 与页面血缘**：`get-slide-brief` 输出 `deck_context`（默认 1600 估算 token 预算；P0 永不截断，P1 论证链与邻页，P2 参考按预算裁减并记录 `truncated_sections`）、`binding_hints`、`context_sha256`；`compile-slide` 写 `pages/<id>/meta.json` 血缘摘要；`build-pptx`/`qa-gate` 检测不一致即 `STALE_SLIDE_CONTEXT` 阻断并精确列出 `stale_slide_ids`。

## 4. Risks & Fallbacks

- **既有测试 mock 签名兼容**：`distill_tracks._shape_level_editable` 保持 2 参位置兼容，仅在 `slide_part` 存在时传关键字参数。
- **中文否定词误报**：仅检查值起点前短窗口，且当事实值本身以否定词开头时豁免。
- **旧 run 平滑升级**：无 `brief` 的旧 `fact_base`、无 `context_sha256` 的旧 `meta.json`、无 `severity` 的旧蒸馏告警夹具均保持原有行为不报错。
