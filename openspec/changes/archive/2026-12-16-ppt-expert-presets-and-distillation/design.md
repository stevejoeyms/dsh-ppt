# Design: `ppt-expert-presets-and-distillation`

## 1. 威胁模型与边界
运行前提为 `T1/T2` 本机/团队内网受信任工作区。`ppt_expert_engine` 对所有外部传入路径执行规范化根目录 containment 校验（拒绝 `..` 及越界软链）；在 `ppt_expert_engine` 内部使用 `defusedxml` 解析 XML/SVG 并拦截 `<!ENTITY>` 与外部 URL/本地越界引用；在委托 `third_party/ppt-master` 前预先拦截 `.pptm` 及内嵌 `vbaProject.bin` 宏包。`third_party/ppt-master` 保持只读零修改（每次运行前预检 `attribution_guard.py`）。

## 2. 模块划分与唯一权威归属（SSOT）
| 模块 | 职责 | 唯一权威（SSOT） | 消费方 |
|---|---|---|---|
| `presets/` | L1 锁定表、规则档案、Storyline、16 Patterns + 14 图表 | `l1_locks.yaml`, `profiles/*.yaml`, `slide_patterns.yaml`（`.md` 为人类可读说明） | `preset_loader.py`, `contracts.py`, Skill |
| `themes/` | 客户色系与 IBCS 语义色盘（与母版几何解耦） | `themes/<theme_id>.json` + `theme_validator.py` | `contracts.py`, SVG Compiler |
| `templates/` | 模板别名映射与模板级蒸馏资产 | `template_registry.yaml`, `templates/<alias>/tokens.json` | `distill.py`, `contracts.py`, `qa_lint` |
| `ppt_expert_engine/distill.py` | 6 步离线蒸馏流水线（封装 `pptx_template_import.py` + `python-pptx`） | `distill.py` | CLI / 运维入库 / 单元测试 |
| `ppt_expert_engine/contracts.py` | 合并 preset (+ non-L1 override) + template + theme → 冻结 `design_contract.json` | `contracts.py` | 下游生产/QA/V2 UI |

## 3. 核心不变量（Invariants）
1. **五层不可逆裁决栈**：`L1 真实与边界 > L2 受众任务与媒介 > L3 叙事与信息关系 > L4 视觉语义 > L5 风格装饰`。工作区 `preset_override.yaml` 仅允许白名单 `L2–L5` 字段且必须落入档案安全边界；任何嵌套 L1 键、未知键或越界值一律 Fail-Closed 拒绝。契约同时记录 `base_preset_hash` 与 `effective_preset_hash`。
2. **标准色槽、`tokens_hash` 与多色系解耦**：所有 `themes/<theme_id>.json` 必须提供完整 `color_slots`（`bg`, `surface`, `text_primary`, `text_muted`, `accent`, `ibcs_pos`, `ibcs_neg`, `ibcs_neutral`, `series[]`）与 `budget_ratio`（`bg_neutral >= 75`, `neutral <= 25`, `accent <= 10`）。`tokens_hash` 仅对规范化（去绝对路径、去时间戳、排序键）后的不可变几何结构计算 SHA-256；切换 `--theme` 仅重算 `effective_theme_hash = sha256(tokens_hash + canonical_theme_sha256)`，零修改 `clean_template.pptx` 与 `anchors/`。
3. **跨端安全字体与显式别名**：`tokens.json` 结构化保存 `latin: "Arial"`、`ea_win: "Microsoft YaHei"`、`ea_mac: "PingFang SC"`，并固定 `svg_font_family: "Arial, Microsoft YaHei, sans-serif"`（每字族仅 1 个拉丁 + 1 个东亚字体，避免 `ppt-master` `redundant_font_stack_faces` 告警）。模板仅允许 `template_registry.yaml` 精确别名调用。
4. **原子写入与 Fail-Closed**：所有配置/契约/模板写入采用同目录临时文件 + `fsync` + `os.replace`；`freeze-contract` 支持显式 `--output`（默认 `<workspace>/design_contract.<theme_id>.json`），避免同工作区多色系输出碰撞。

## 4. `PPT Master` 复用与封装策略
- **Preflight**：每次调用前运行 `attribution_guard.py`（失败则 Fail-Closed 清理 `.staging/` 并中止）。
- **直接调用**：`scripts/svg_quality_checker.py --template-mode`（或 `python -m svg_quality.cli`）。为满足 `ppt-master` 模板契约，`distill.py` 在 `anchors/` 生成精简 `design_spec.md`（`native_structure_mode: structured` + `Page Roster`）并为 Anchor A/B 注入 `data-pptx-master`/`data-pptx-layout`/`data-pptx-bounds` 属性，同时不在 `anchors/` 放置 `analysis/native_structure.json` 或 `sources/source.pptx`。
- **封装调用**：`pptx_template_import.py --inheritance-mode both` 提取母版、主题与占位符清单；`distill.py` 完成字体降级、6 区坐标锁聚类、百页大模板去重索引 `layout_catalog.yaml` 与 Anchor A/B 生成。

## 5. V2 UI（`dsh.client`）与多客户扩展前向兼容
- `list-assets` 输出统一 JSON：`presets[]`, `themes[]`（含主/辅/IBCS 色板摘要）, `templates[]`（含 `anchor_a_svg` 作为轻量预览缩略图引用、`tokens_hash`、`layout_count`）。
- 新增色系仅需在 `themes/` 放入 JSON 并通过 `validate-theme`；新增模板执行一次 `distill <src.pptx> --alias <id>`；新增行业规范仅需增加 `presets/profiles/<id>.yaml`。

## 6. 写后故障恢复与兼容边界
- `distill` 在 `.staging/<alias>.<pid>` 隔离作业，中途失败立即清理 staging，不污染 `templates/` 与 `template_registry.yaml`。
- 同名 `<alias>` 默认拒绝（`TEMPLATE_EXISTS`）；传入 `--force` 时先备份至 `.backup/<alias>.<pid>`，若后续替换或 `template_registry.yaml` 写入失败则事务性回滚至备份并保持旧版字节一致。
