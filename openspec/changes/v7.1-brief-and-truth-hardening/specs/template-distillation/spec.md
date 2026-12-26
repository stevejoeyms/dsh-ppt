# Delta Spec: template-distillation

## ADDED Requirements

### Requirement: 蒸馏模式身份唯一性、`slide_part`/3D 图表精确探测与预算路由对齐
系统 SHALL 保证同版异文拆簇生成的每个 `expression_id` 全局确定性唯一并在 `verify_coverage` 强校验；`_shape_level_editable` MUST 优先按 `slide_part` 直接读取 ZIP part 并追踪 `_rels` 指向的 `ppt/charts/*.xml` 检测 3D 图表；`evaluate_m1_gate` MUST 过滤 `severity=="info"` 告警；`preflight_source` MUST 汇总全部超限维度；`case-deck` 建议命令 MUST 直接可执行（含 `--entry case-deck --v6`）。

#### Scenario: AC-66 蒸馏 ID 唯一、隐藏页+3D 图表精准判 B 与路由命令可执行
- **WHEN** 蒸馏含同版异文页、含隐藏页+3D 柱图页、或同时超体积与超页数的 PPTX
- **THEN** 同版异文生成两个唯一 `expression_id` 且通过 `verify_coverage`（人工重复 ID 报 `EXPRESSION_COVERAGE_INCOMPLETE`）；含 3D 图表页按 `slide_part` 准确判 Track B 不因隐藏页错位；`preflight_source` 同时列出全部超限维度；标准超页建议命令含 `--entry case-deck --v6`；旧无 `severity` 的 `VARIANT_SCARCITY` 夹具仍向后兼容判 `yellow`。
