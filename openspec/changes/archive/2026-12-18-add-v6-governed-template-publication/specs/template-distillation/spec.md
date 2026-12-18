# template-distillation Specification (Delta: V6 M2 Governed Publication)

## ADDED Requirements

### Requirement: Semantic Extraction Before Template Cleaning & Zero-Leakage Dual-Track Output
系统 SHALL 严格按 `S3 -> S4` 顺序执行：S3（`distill_semantics.py`）先基于代表页产出带摘要锁的 `s3_semantic_spec.json`（含《版式使用说明书》《客户设计语言卡》与 S4 清洗清单），S4 仅在校验 S3 有效提交哈希后执行；S4 SHALL 按 Path A/B/C 构建并重开实测 `clean_template_slide_count == 0` 的纯净底壳，彻底清洗业务文本/数值（转为 `[占位标签]`）、嵌入 Excel 工作簿、图表数值缓存、裁剪图片像素、Notes、隐藏页、alt text 与孤儿关系，执行独立零泄漏复扫（发现残留即 `SANITIZATION_FAILED` 且禁止豁免）；并输出 Track A（可编辑原生对象）与 Track B（仅参考 SVG），禁止 Track B 冒充可编辑资产。

#### Scenario: AC-46 S3 先于 S4、零页底壳重建与全链路零业务残留扫雷
- **WHEN** 在源稿文本、图表缓存、隐藏 Excel 工作表、公式、裁剪区域、Notes、隐藏页、alt text、孤儿关系与 SVG 中植入独立 canary 标记执行 V6 完整蒸馏，以及人为保留任一未清洗载荷执行 S4
- **THEN** 合法清洗后所有生产底壳重开实测为 0 页且递归解包与媒体复扫 canary 残留计数为 `0`；保留任一未清洗载荷 MUST 以 `SANITIZATION_FAILED` 阻断发布，Track B 不得豁免泄漏检查。

### Requirement: S6 Versioned Candidate Promotion, Partial Reruns & S5 3-Tier Trials
系统 SHALL 在 S5 通过统一 `theme_validator.py::evaluate_theme_rules()` 校验 9 色槽、品牌 RGB 锁、WCAG 2.2（正文 `>= 4.5:1`、图形 `>= 3.0:1`）与 BT.709（`>= 12`）并执行极简/正常/拥挤三档试写与渲染检查；在 S6 聚合 R/Y/G 门（红灯 `TEMPLATE_RED_FLAGS` 不可 Ack，黄灯逐项 `--ack`），生成生产候选 `preview_by_mode.pptx` 与单张 `template_health.png`（确认码仅印页眉），支持原子版本晋升（`--revision` 冲突报 `REVISION_CONFLICT`）、失败 `--force` 完整回滚，以及 `R-COLOR / R-SLIDE / R-TRACK / R-TABOO` 定向局部重跑（未点名资产摘要保持不变）。

#### Scenario: AC-47 S6 版本化晋升、局部重跑、并发冲突与跨客户隔离
- **WHEN** 对未确认/红灯/缺 `--ack` 候选执行 `confirm-template`、对已变更基线版本执行并发晋升或 `--force` 失败、执行 `R-COLOR`/`R-SLIDE`/`R-TRACK`/`R-TABOO` 局部重跑，以及使用旧确认码或跨客户越权调用
- **THEN** 未确认/红灯/缺 Ack/并发冲突/跨客户均零副作用拒绝，旧生产版本摘要保持不变；合法局部重跑仅更新声明依赖阶段的产物；确认码在 `distill`/CLI/插件响应中永不泄露。

### Requirement: Multi-Theme Derivation Without Re-Scan or Geometry Drift
系统 SHALL 支持基于已确认生产骨架的 `derive-theme` 与 `confirm-theme`（T1~T3）：复用已确认几何骨架（0 次源稿扫描、0 次重聚类、默认 0 次大模型调用），校验 `tokens_hash` 与 `geometry_hash` 严禁漂移（`THEME_GEOMETRY_DRIFT`），确保 `effective_theme_hash` 发生变化且 Logo RGB 锁及基础几何文件字节不变；派生主题在经 `confirm-theme` 人工视觉确认前 MUST NOT 用于 `freeze-contract` 或 `init-run`（`THEME_NOT_CONFIRMED`）。

#### Scenario: AC-48 色系对比度精确边界、三档试写阻断与 T1~T3 零重扫派生
- **WHEN** 提交正文对比度 `4.499`/`4.5`、图形 `2.999`/`3.0`、BT.709 `11.99`/`12`、NaN、伪布尔、未授权 RGB、拥挤档溢出，以及基于已确认模板执行合法 `derive-theme` 与 `confirm-theme`
- **THEN** 边界违规与溢出均 Fail-Closed 阻断；合法派生 0 扫源、0 重聚类、默认 0 模型，`tokens_hash` 与 `geometry_hash` 不变、`effective_theme_hash` 变化，未确认派生主题被下游拒绝，确认后可正常冻结与生成。
