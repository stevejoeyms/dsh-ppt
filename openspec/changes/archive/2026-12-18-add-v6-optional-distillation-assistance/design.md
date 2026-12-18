# Design: V6 Optional Bounded LLM Assistance & Offline Fallback (M3)

## 1. Threat Model & Blast Radius
- **Tier**: `T1 单人本机受信任环境` / `T2 内网可信宿主代办`。模型输出视为不可信结构化响应；严禁向模型发送业务原文、原始绝对路径或 `review_token`。
- **Blast Radius**: `--assist-nodes` 默认关闭（`llm_call_count == 0`）；关闭或离线时 M1/M2 行为 100% 不变；`third_party/ppt-master` 零修改。

## 2. Invariants & SSOT Ownership
| ID | 不变量 | 唯一权威 (SSOT) | 消费点 |
|---|---|---|---|
| I-15 | LLM 无发布权、无硬禁忌定义权、无确定性规则豁免权 | `distill_assist.py` | S2、S3、S5、S6 |
| I-19 | 模型输入脱敏（无业务原文/绝对路径/`review_token`）且缓存按 `clients/<alias>` 隔离 | `distill_assist.py` | S2、S3、S5 |

## 3. Module Architecture & Boundaries
- **`distill_assist.py`**:
  - `AssistConfig(enabled_nodes, timeout_s, max_calls_per_job, client_fn=None)`: 默认禁用；当 `client_fn is None` 或断网/超时/非法 JSON/越权输出时，自动降级为确定性结果并记录 `assist_status: "degraded" | "disabled"` 与 `llm_call_count`。
  - **S2 `judge_candidates(alias, mode, candidate_ids, sanitized_thumbnails, ...)`**: 仅允许在同组 `candidate_ids` 之间微调推荐顺序；所有外发图像均须经 `strip_image_metadata()` 剥离 PNG/EXIF 文本块与绝对路径/token；若模型返回虚构 ID、缺失 ID、跨组 ID 或异常格式，立即丢弃并回退确定性排序。
  - **S3 `describe_rhetoric(alias, expression_id, sanitized_png, sanitized_summary, ...)`**: 仅接收脱敏渲染图（不含页眉 `review_token` 与 EXIF/PNG 元数据）与脱敏摘要，仅输出视觉修辞标签与 `soft_recommendations`；若响应试图写入/修改 `hard_taboos` 或覆盖几何/占位约束，拒绝越权字段并保留确定性硬禁忌。
  - **S5 `inspect_trials(alias, variant_id, sanitized_trial_pngs, deterministic_gate, ...)`**: 仅接收脱敏试写图（已剥离元数据/token）并仅可追加软性视觉告警，严禁将确定性红灯（WCAG/溢出/泄漏）改判为绿灯或跳过 `--ack`。
  - **缓存隔离**: 缓存路径锁定 `clients/<alias>/jobs/<job_id>/private/assist_cache/<node>_<input_sha256>.json`，绝不跨客户共享缓存。
- **`distill_pipeline.py` & `cli.py`**: 接入 `--assist-nodes`（如 `s2,s3,s5`）并在检查点记录 `assist_status` 与 `llm_call_count`。
- **`scripts/run_gate.py`**: 注册 `AC-44..AC-51` 到 `REQUIRED_SCENARIOS` 与 `SCENARIO_EVIDENCE_MAP`。
