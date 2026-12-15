# template-distillation Specification

## Purpose
定义公司 `.pptx` 模板显式别名注册表、安全路径与宏格式拦截，以及基于 `ppt-master` 的 6 步离线模板蒸馏与双正交认证锚点规范。

## Requirements

### Requirement: Explicit Template Alias Registry & Path/Format Containment
系统 SHALL 通过 `templates/template_registry.yaml` 管理可用模板别名，MUST 禁止模糊猜测，并在所有入口执行路径 containment 与宏格式拦截。

#### Scenario: AC-05 未注册别名、路径穿越、越界软链与 `.pptm` 宏拒绝
- **WHEN** 请求未注册别名、包含 `..` 或指向工作区/资产根外软链的路径，或传入 `.pptm` / 含 `vbaProject.bin` 的宏文件
- **THEN** 系统 MUST 返回 `UNKNOWN_TEMPLATE_ALIAS`、`INVALID_PATH` 或 `UNSUPPORTED_MACRO_FORMAT`，立即中止且零副作用；`list-assets` 仅返回已注册合法模板及 `anchor_a_svg` 预览引用。

### Requirement: 6-Step Offline Template Distillation Pipeline
系统 SHALL 提供 `distill <source.pptx> --alias <alias>` 离线流水线，预检 `attribution_guard.py` 后封装 `third_party/ppt-master` 模板导入能力，产出 `clean_template.pptx`、`tokens.json`（规范化后计算 `tokens_hash`，含 6 区坐标锁与单一 Latin+EA `svg_font_family`）、`style_card.md`、`layout_catalog.yaml` 以及 2 张带 `design_spec.md` 与 `data-pptx-*` 契约属性的脱敏正交锚点（`anchors/anchor_a.svg`、`anchors/anchor_b.svg`、`anchors/policy.yaml`）。

#### Scenario: AC-06 标准公司模板成功蒸馏与 `ppt-master` 自检
- **WHEN** 对合法 `.pptx` 模板运行 `distill`
- **THEN** 生成完整目录 `templates/<alias>/`；`tokens.json` 含 6 区坐标锁、安全字体栈与无本机绝对路径的规范 `tokens_hash`；`svg_quality_checker.py --template-mode` 对 `anchors/` 校验通过；`template_registry.yaml` 原子注册该别名。

#### Scenario: AC-07 百页大模板去重与 Pattern 映射
- **WHEN** 对包含大量重复/装饰性版式的多布局 `.pptx` 运行 `distill`
- **THEN** `layout_catalog.yaml` 按 `(master, placeholder_roles, quantized_bbox)` 去重归类，并将主力版式映射到 16 个核心 Patterns，标记 `tier: core | long_tail`。

#### Scenario: AC-08 损坏文件、XML/XXE 攻击、篡改依赖与 `--force` 事务回滚
- **WHEN** 传入损坏 `.pptx`、含 `<!ENTITY>`/外部引用的恶意 XML、被篡改的 `ppt-master`（`attribution_guard.py` 非零退出），或对已有别名使用 `--force` 配合损坏源执行 `distill`
- **THEN** 系统 MUST Fail-Closed 报错（`DISTILL_FAILED` / `VENDOR_INTEGRITY_FAILED` / `TEMPLATE_EXISTS`），清理 `.staging/`，并在 `--force` 失败时事务性回滚，保证源 `.pptx`、既有 `templates/<alias>/` 及 `template_registry.yaml` 字节完全不变。
