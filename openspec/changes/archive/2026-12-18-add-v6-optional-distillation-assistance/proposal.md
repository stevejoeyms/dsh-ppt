# Change: V6 Optional Bounded LLM Assistance & Deterministic Offline Fallback (M3)

**Threat Model & Trust Boundary**: `T1 单人本机受信任环境` / `T2 内网可信宿主代办`（大模型适配器仅接收脱敏后的缩略图/摘要与强 Schema 提示，严禁外泄源业务原文、绝对路径或 `review_token`；缓存严格按 `clients/<alias>` 隔离；断网或模型不可用时无缝退回离线确定性结果，LLM 不拥有发布权、硬禁忌定义权或红灯豁免权）。
**Observable Outcome**: 在 M1/M2 完整离线路径之上新增 `distill_assist.py` 与 CLI `--assist-nodes s2,s3,s5` 可选受控模型节点（S2 同组候选终审裁判、S3 视觉修辞与软建议、S5 三档试写视觉初审）；强 JSON Schema 校验、超时/预算保护、按客户隔离缓存与自动降级；并完成 `scripts/run_gate.py` AC-44..AC-51 登记与 V6 全量封板。
**Out of Scope**: 模型自动改写坐标/哈希、模型直接清洗源文件、模型将软建议升格为硬禁忌、模型将 S6 红灯改绿或绕过人工确认。

## Why
M1/M2 已实现 100% 离线确定性蒸馏与生产发布闭环；为进一步提升多变体选页质量、视觉修辞理解与三档试写视觉预检能力，需在严格边界与离线回退保障下接入 S2/S3/S5 可选大模型节点。

## What Changes
- **受控模型适配器 (`distill_assist.py`)**：实现 `judge_candidates()`（S2 同组排序）、`describe_rhetoric()`（S3 视觉修辞与 `soft_recommendations`）、`inspect_trials()`（S5 视觉初审），支持可注入客户端/离线模式，超时与预算受控，按 `clients/<alias>/assist_cache/` 隔离缓存。
- **硬红线与降级门禁**：严格 Schema 校验（`distill_schemas.py`），拒绝虚构 `page_id`/越组重分派/注入 `hard_taboos`/红灯改绿/越权字段；脱敏输入检查确保无源业务原文、绝对路径或 `review_token` 外泄；异常自动降级到 M1/M2 确定性结果且 `llm_call_count` 可审计。
- **Gate 映射与全量归档闭环**：扩展 `scripts/run_gate.py` 纳入 `AC-44..AC-51`，完成 V5+V6 全量回归、插件契约与 Stage 2 封板 Gate。

## Impact
- Affected specs: `template-distillation`
- Affected code: `ppt_expert_engine/distill_assist.py`（新增）、`ppt_expert_engine/{distill_schemas,distill_catalog,distill_semantics,distill_trials,distill_pipeline,cli}.py`（增量扩展）、`scripts/run_gate.py`、`tests/test_v6_m3_assist.py`；`third_party/ppt-master` 零修改。
