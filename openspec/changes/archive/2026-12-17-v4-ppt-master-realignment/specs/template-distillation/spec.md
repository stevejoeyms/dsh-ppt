## MODIFIED Requirements

### Requirement: 6-Step Offline Template Distillation Pipeline
系统 SHALL 提供 `distill <source.pptx> --alias <alias>` 离线流水线，预检 `attribution_guard.py` 后校验源画布比例（非 16:9 显式拒绝）、提取源字体与 `(master, role, idx, quantized_bbox)` 去重版式、保留真实边界框与资产 SHA-256 哈希，调用 `third_party/ppt-master/skills/ppt-master/scripts/pptx_template_import.py` 生成原生模板工作区（`clean_template.pptx`、`layout_catalog.yaml`、`design_spec.md`、`spec_lock.md`、`Brand`/`Layout`/`Deck` 元数据）并生成可通过 `svg_quality_checker.py --template-mode` 及 `lint_pre_svgs` 双检的去方格化正交锚点（清除 `card_border_and_padding_rhythm` 卡片偏置）；同时删除 `compiler.py` `_synthesize_spec_lock()` 硬编码 `flat` 存根，改为消费真实 `design_spec.md` + `spec_lock.md` 并支持 `pptx_structure.mode: structured` 真母版编译（客户母版/Logo/页眉页脚保留可编辑）与显式原因记录的 `flat` 回退。

#### Scenario: AC-06 标准公司模板成功蒸馏与 `ppt-master` 自检
- **WHEN** 对合法 `.pptx` 模板运行 `distill`
- **THEN** 生成完整目录 `templates/<alias>/`；`tokens.json` 含坐标锁、安全字体栈与无本机绝对路径的规范 `tokens_hash`；`svg_quality_checker.py --template-mode` 与 `lint_pre_svgs` 对 `anchors/` 校验通过；`template_registry.yaml` 原子注册该别名与资产摘要。

#### Scenario: AC-07 百页大模板去重与 Pattern 映射
- **WHEN** 对包含大量重复/装饰性版式的多布局 `.pptx` 运行 `distill`
- **THEN** `layout_catalog.yaml` 按 `(master, role, idx, quantized_bbox)` 去重归类并保留几何边界框，将主力版式映射到 16 个核心 Patterns，标记 `tier: core | long_tail`。

#### Scenario: AC-08 损坏文件、XML/XXE 攻击、篡改依赖与 `--force` 事务回滚
- **WHEN** 传入损坏 `.pptx`、含 `<!ENTITY>`/外部引用的恶意 XML、被篡改的 `ppt-master`（`attribution_guard.py` 非零退出），或对已有别名使用 `--force` 配合损坏源执行 `distill`
- **THEN** 系统 MUST Fail-Closed 报错（`DISTILL_FAILED` / `VENDOR_INTEGRITY_FAILED` / `TEMPLATE_EXISTS`），清理 `.staging/`，并在 `--force` 失败时事务性回滚，保证源 `.pptx`、既有 `templates/<alias>/` 及 `template_registry.yaml` 字节完全不变。

#### Scenario: Reject non-16:9 template and preserve role-to-position dedup
- **WHEN** a 4:3 `.pptx` is passed to `distill`
- **THEN** distillation fails with `UNSUPPORTED_ASPECT_RATIO` rather than emitting fabricated 16:9 geometry
- **AND** two layouts that swap title and body positions remain distinct in `layout_catalog.yaml`.

#### Scenario: AC-30 原生模板导入、真实 spec_lock 消费与 structured 真母版编译
- **WHEN** 对合法带母版布局与 Logo 的 `.pptx` 执行 `distill` → `freeze-contract` → `init-run` → `save-plan` → `confirm-plan` → `compile-slide` → `build-pptx`（以及向 `distill` 提交含 `vbaProject.bin` 宏的恶意 `.pptx`）
- **THEN** 合法模板生成原生工作区且 `build-pptx` 在 `structured` 模式下保留母版结构与可编辑对象并产出 `build_manifest.json`（含 `pptx_structure_mode: "structured"`）；恶意 `.pptx` MUST 以 `UNSUPPORTED_MACRO_FORMAT` Fail-Closed 拒绝且原子回滚、零污染 `template_registry.yaml`。
