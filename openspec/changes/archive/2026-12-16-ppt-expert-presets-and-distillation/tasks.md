# Tasks: `ppt-expert-presets-and-distillation`

**Impact Categories**: `content-budget`, `cross-repo` (`third_party/ppt-master`)

## 1. 对抗与边界测试矩阵（Adversarial & Boundary Test Matrix）
1. **L1 越权与未知/越界覆盖拦截**：`preset_override.yaml` 含嵌套 L1 键、未知键或越界 L2 留白值 → 必须返回 `L1_OVERRIDE_FORBIDDEN` / `INVALID_PRESET_OVERRIDE`，零写入 `design_contract.json`；合法 L2 局部覆盖保持 `base_preset_hash` 不变、`effective_preset_hash` 变化。
2. **缺槽、75-20-5、WCAG 2.2 与灰度零丢失**：提交缺失必填色槽、`accent > 10` 违反 75-20-5、正文对比度 `< 4.5:1` 或 `ibcs_pos`/`ibcs_neg` 灰度差 `< 12` 无双重编码的色系 → 必须返回 `THEME_VALIDATION_FAILED`。
3. **多客户色系热切换与规范哈希隔离**：同一 `corp-default` 绑定 `corp-navy` 与 `emerald-brief` 分别输出 → `tokens_hash` 一致且无本机绝对路径、`effective_theme_hash` 不同且不受 JSON 格式化空白影响、模板文件字节零变化。
4. **未注册别名、路径穿越、越界软链与 `.pptm` 宏拒绝**：传入 `unknown-tpl`、`../`、指向根外软链或 `.pptm`/`vbaProject.bin` → 必须返回 `UNKNOWN_TEMPLATE_ALIAS` / `INVALID_PATH` / `UNSUPPORTED_MACRO_FORMAT`，零副作用。
5. **损坏 PPTX、重复别名保护与 `--force` 事务回滚**：传入损坏 ZIP/非 PPTX、重复别名无 `--force`，以及 `--force` 配合损坏源文件 → 必须 Fail-Closed 清理 `.staging/` 且既有 `templates/<alias>/` 与 `template_registry.yaml` 字节不变。
6. **百页多布局模板去重与 `ppt-master --template-mode` 自检**：构造含重复占位符与非标中文字体的多布局 `.pptx` Fixture → 蒸馏产出 `clean_template.pptx`、`tokens.json`（含 `svg_font_family: "Arial, Microsoft YaHei, sans-serif"` 与 6 区坐标锁）、去重 `layout_catalog.yaml` 及通过 `svg_quality_checker.py --template-mode` 的 Anchor A/B。
7. **`ppt-master` `attribution_guard` 篡改拦截**：在隔离夹具中篡改 `LICENSE`/`SKILL.md` → 预检 Fail-Closed 报错 `VENDOR_INTEGRITY_FAILED`，清理 `.staging/`，零部分输出。
8. **`defusedxml` XXE/外部实体拦截**：向 `ppt_expert_engine` XML/SVG 解析器传入含 `<!ENTITY>` 或外部 `https://` 引用的畸形 XML → 必须 Fail-Closed 拒绝且无任何外连请求。

## 2. 实施拆解
- [ ] **1.1 搭建 `ppt_expert_engine` 基础包与安全底座**：实现路径 containment（含软链 `realpath` 校验）、`.pptm`/`vbaProject.bin` 拦截、原子写（`fsync` + `os.replace`）、`defusedxml` 解析与 `third_party/ppt-master` 统一调用封装（含 `attribution_guard.py` 预检与 `svg_quality_checker.py` 调用）。
- [ ] **1.2 落地全局 `presets/` 结构化 SSOT 与 `preset_loader.py`**：基于《通用专业 PPT 交付标准与模版体系_MVP.md》编写 `l1_locks.yaml`、3 套 `profiles/*.yaml`、`slide_patterns.yaml` 与人类可读 `.md`；实现严格白名单 `preset_override.yaml` 校验。
- [ ] **1.3 落地多客户色系 `themes/` 与 `theme_validator.py`**：编写 `corp-navy`、`tech-slate`、`emerald-brief` 3 套开箱色系，实现 `color_slots` 完整性、75-20-5、WCAG 2.2 对比度、BT.709 灰度差与双重编码硬校验及规范化 `theme_sha256`。
- [ ] **1.4 落地 6 步模板蒸馏 `distill.py` 与 `template_registry.yaml`**：封装 `pptx_template_import.py` + `python-pptx` 实现字体降级、6 区聚类坐标锁、大模板 `layout_catalog.yaml` 去重映射、固定页剥离、带 `design_spec.md` 与 `data-pptx-*` 的 Anchor A/B 生成、`svg_quality_checker.py --template-mode` 自检及 `--force` 备份回滚。
- [ ] **1.5 生成并认证默认模板 `corp-default` + `contracts.py` CLI**：合成企业标准母版 `.pptx` 并经 `distill` 入库为 `corp-default`，实现 `list-assets`、`validate-theme`、`distill`、`freeze-contract` CLI。
- [ ] **1.6 编写单元与对抗集成测试并执行**：覆盖测试矩阵全部 8 项，验证 `openspec validate ppt-expert-presets-and-distillation --strict`。
