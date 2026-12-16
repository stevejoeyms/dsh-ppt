# Design: Review & Fidelity Hardening

## 1. Threat Model & Capability Boundary
- **Threat Tier**: `T1 单人本机受信任环境 / T2 团队内网可信工作区`。
- **ASCII Scope Boundary**: 打包载荷（`templates/`、`themes/`、`presets/`、`plugins/`、`.dsh/`）强制全 ASCII 路径；**严禁拒绝**用户工作区或输入 PPTX 的中文路径（`third_party` 历史 30 件中文资源在 `archive_check` 中单独审计记录，不篡改 pinned vendor）。
- **Distillation Boundary**: 当前 `distill` + `mode: flat` 属于“品牌色/字体/资产提取 + 6 区统一网格生成”，而非原生客户 Slide Master 继承；`brand_compliance` 必须如实标注 `generic | approx | verified`。

## 2. Single Sources of Truth (SSOT) & Module Boundaries
| Domain | SSOT Module / Artifact | Consumers | Invariant |
| --- | --- | --- | --- |
| 盲审与采纳表 | `presets/blind_review.md` + `workflow.save_review_report()` | `SKILL.md` (Step 4 routing) | `is_isolated` 为严格 bool；仅 `accept` 项在 Skill/可选 `--from-review` 路由至 `apply-review-patch`（不阻断无 `review_report.json` 的直接调用） |
| 品牌合规元数据 | `theme_validator.py` (`brand_compliance`) | `contracts.py`, `cli.py (list-assets)` | 纳入 `effective_theme_hash`，绝不污染模板 `tokens_hash`；`verified` 必须有非空 `source_reference` |
| 事实证据与表格轴 | `workflow.py` (`validate_storyline_plan` / `validate_plan_schema`) | `confirm-plan`, `build-pptx` | 显式定量页缺 `source_ref`/`period`/`unit` 或同 `fact_id` 跨页冲突即 Fail-Closed；表格/矩阵页校验轴字段 |
| Roundtrip 原子 QA 与分桶 | `compiler.py` (`parse_roundtrip_receipt`) + `patcher.py` | `build_pptx` (校验和+记录), `apply_review_patch` | `roundtrip_patch` 必须先通过候选 `run_qa_gate()` 再提交；`source_slide_passthrough.slides` 校验未点名页未重建 |
| 可选渲染预览 | `render_preview.py` (`render_pptx_preview`) | `cli.py (render-preview)` | 路径 containment + `validate_pptx_archive()` + `shell=False`；无渲染器返回 `SKIPPED_NO_RENDERER`，绝不伪报 PASS |
| 发布门禁与双副本同步 | `scripts/run_gate.py` + `scripts/archive_check.py` | Release Gate & CI | 树摘要覆盖 `templates/**` + `third_party/ppt-master/**`（忽略 `__pycache__`/`.pyc`）；双副本 `SKILL.md` 必须字节一致 |

## 3. State Recovery & Fault Handling
- **`roundtrip_patch` 原子回滚**：候选目录内执行 `unpack/patch/repack` 后先校验四桶回执并运行 `run_qa_gate(candidate)`；任一步失败立即回滚（不改 `run_state.json`、`build_manifest.json`、`qa_report.json` 与活跃导出）。
- **Roundtrip 活跃源与 6 区作用域**：`cli.py qa-lint --stage pre` 检查 `run_state.json` 的 `authoritative_mode`；处于 `pptx_roundtrip` 时扫描 `active_roundtrip_dir/authoring-svg-flat` 并按 `_slide_sort_key` 排序；**6 区完备性（`ZONE_6_MISSING`）仅在 `svg_authored` 模式强制，不在扁平化的 `pptx_roundtrip` 模式误报**；`_parse_bounds` 遇到 `NaN`/`Inf` 显式发射 `INVALID_ZONE_BOUNDS` 缺陷。
- **百页排序与幂等指纹**：抽出共享 `_slide_sort_key(path)`（默认 `seq = 10**9`）按数值页号排序；`caller_op_id` 请求指纹绑定 `target_patches` 文件内容 SHA-256、显式 `source_pptx`（或提交前基线导出）SHA-256，并在重放时允许 `current_round in {rec.base_round, rec.result.rework_round}`。

## 4. Compatibility & Anti-Bloat
- `plugins/ppt-expert/index.js` 保持 `<= 250` LOC，新增 `save-review-report`、`render-preview` 白名单命令，且同步 `.dsh/skills/ppt-expert/SKILL.md`、`plugins/ppt-expert/skills/ppt-expert/SKILL.md` 与 `~/.dsh/skills/ppt-expert/SKILL.md`。
- 新加字段（`brand_compliance` 默认 `generic`、`evidence_refs`/`native_tables` 仅在显式声明定量/表格页时强制）对既有 `test_01..test_10` 向后兼容。
