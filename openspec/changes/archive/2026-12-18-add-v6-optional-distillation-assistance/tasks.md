# Tasks: V6 Optional Bounded LLM Assistance & Offline Fallback (M3)

**Impact Categories**: `template-distillation`, `optional-llm-assist`, `gate-seal`

## Adversarial & Boundary Test Matrix (Solidified for Audit & Blind Review)
1. **[单测 + 模型契约] 默认关闭、预算耗尽与异常/越权降级（AC-50）**：验证默认未启用时 `llm_call_count == 0`、`assist_status == "disabled"` 且结果与 M1/M2 确定性基线一致；`client_fn is None` 与 `max_calls_per_job` 耗尽安全降级；在 `s2,s3,s5` 注入断网、超时、非法 JSON、虚构/越组 `page_id`、注入 `hard_taboos`、试图将红灯改绿，断言自动降级、`assist_status == "degraded"`、覆盖率 `1.0` 与硬门禁不变。
2. **[单测 + 契约] 合法增效、脱敏外发（含图像元数据）与跨客户缓存隔离（AC-50）**：验证合法 S2 同组排序、S3 软建议、S5 软告警生效且硬字段不变、`llm_call_count` 准确；同客户缓存命中而跨客户未命中；Spy 捕获**最终序列化外发载荷与图像字节**（剥离 PNG/EXIF 元数据与 token），断言不含业务原文、绝对路径与 `review_token`。
3. **[全量回归 + 插件 + Stage 2 Gate] AC-01..AC-51 全量闭环（AC-51）**：`corp-default` 合法可用、伪造/删字段拒绝、`third_party/ppt-master` 零修改、CLI/插件 JSON 无确认码、`scripts/run_gate.py`（覆盖 `AC-01..AC-51`）与 `archive_check.py` 全绿通过。

## Implementation Steps
- [x] **T3.1 受控模型适配器 (`distill_assist.py`)**：实现 S2 `judge_candidates`、S3 `describe_rhetoric`、S5 `inspect_trials`，含严格 Schema 校验、脱敏外发检查、超时/异常降级与客户隔离缓存。
- [x] **T3.2 流水线与 CLI 接入**：更新 `distill_schemas.py`、`distill_catalog.py`、`distill_semantics.py`、`distill_trials.py`、`distill_pipeline.py`、`cli.py` 支持 `--assist-nodes` 与审计字段 `assist_status`/`llm_call_count`。
- [x] **T3.3 全量 Gate 映射与 M3 测试**：更新 `scripts/run_gate.py` 注册 `AC-44..AC-51`；编写 `tests/test_v6_m3_assist.py` 覆盖矩阵 1~3。
- [x] **T3.4 Stage 2 封板 Gate 与归档核验**：运行 `scripts/run_gate.py --run-id v6-distill-final` 与 `scripts/archive_check.py` 验证通过。
