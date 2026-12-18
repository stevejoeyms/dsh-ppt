# qa-and-patch-engine Specification (Delta: V6 M2 4-Layer Downstream Binding)

## ADDED Requirements

### Requirement: Four-Layer Hard Binding Between Distilled Template and Generation Pipeline
系统 SHALL 在下游生成链路强制执行四层硬绑定：`init-run` 锁定整包模板资产摘要；`save-plan` 绑定合法 `expression_id`/`variant_id` 并注入设计语言卡；`compile-slide` / `build-pptx` 阻断 Track B 直编并强制继承 `clean_template.pptx` 底壳；`review --strict` 核验设计语言卡遵循与逐页 PNG 证据。

#### Scenario: AC-49 下游四层硬绑定正反例与真实生成 E2E
- **WHEN** 分别篡改运行中资产摘要（`init-run`/运行时）、提交不存在的 `expression_id` 或越组 `variant_id`（`save-plan`）、将 Track B 变体直接用于 `compile-slide`、提交未继承指定底壳的输出（`build-pptx`）或陈旧盲审卡（`review --strict`），以及执行完整合法的蒸馏→确认→派生换色→生成→严格盲审 E2E
- **THEN** 五类越权或篡改反例均在对应阶段 Fail-Closed 阻断且零写入新有效状态；合法正例最终产出具备匹配可编辑母版、布局、Logo、图表与逐页渲染证据的 `.pptx`。
