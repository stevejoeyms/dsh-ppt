# template-distillation Specification (Delta: V6 M3 Optional LLM Assistance)

## ADDED Requirements

### Requirement: Bounded Optional LLM Assistance With Deterministic Offline Fallback
系统 SHALL 支持通过 `distill_assist.py` 与 `--assist-nodes` 在 S2（同组候选排序）、S3（视觉修辞与软建议）与 S5（三档试写视觉初审）接入可选大模型节点，但默认关闭（`llm_call_count == 0`）且 MUST NOT 依赖公网模型完成核心蒸馏：断网、超时、非法 JSON、虚构/越组 `page_id`、尝试注入 `hard_taboos` 或将红灯改绿时，系统 SHALL 自动降级至确定性结果并维持完整表达覆盖与硬门禁不变；发送给模型的载荷 MUST 经过脱敏校验（无业务原文、绝对路径或 `review_token`），且模型缓存 MUST 严格按 `clients/<alias>` 隔离。

#### Scenario: AC-50 模型断网/超时/非法输出/越权降级、合法增效与脱敏缓存隔离
- **WHEN** 分别执行（a）未启用 assist 或 `client_fn is None` 或超出 `max_calls_per_job` 预算、（b）启用 `--assist-nodes s2,s3,s5` 并注入断网、超时、非法 JSON、虚构 `page_id`、跨组重分派、注入 `hard_taboos`、试图将 S5/S6 红灯改绿、（c）合法模型响应（S2 同组重排、S3 软建议、S5 软告警与同客户缓存命中 vs 跨客户未命中）
- **THEN** （a）与（b）均自动降级或保持确定性基线（默认 `llm_call_count == 0`、`assist_status` 准确记录），完整表达类别与硬门禁裁决不变，软建议不升格为 `hard_taboos`；（c）合法重排/软建议/软告警生效且同客户命中缓存、跨客户不命中；最终序列化外发载荷与脱敏图像（已剥离 PNG/EXIF 元数据与页眉 token）不包含原始业务文本、绝对路径或 `review_token`。

### Requirement: Full V5+V6 Regression, Legacy Allowlist & Vendor Immutability
系统 SHALL 在 V6 全量上线后继续保证全部 V5 既有契约（`AC-01..AC-43`，含默认入口 `AC-34`、`corp-default` 内置 allowlist 及 `AC-43` 无明文 `review_token`）与插件契约全量通过，禁止通过伪造同名或删除版本字段绕过确认门，且 `third_party/ppt-master` 字节保持零修改。

#### Scenario: AC-51 全量回归、Legacy Allowlist 防伪造与 Vendor 只读校验
- **WHEN** 运行包含 `AC-01..AC-50` 的全量门禁、验证 `corp-default` 可用性与伪造同名/删字段降级拒绝、验证未确认候选不可选及 CLI/插件 JSON 无 `review_token`，并核查 `third_party/ppt-master` 完整性
- **THEN** 全量回归与插件契约全部通过；合法 `corp-default` 可用而伪造/删字段被拒绝；任何 CLI/插件响应无确认码；`third_party/ppt-master` 零修改。
