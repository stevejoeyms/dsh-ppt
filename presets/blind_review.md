# 独立对抗盲审规约与采纳表（`presets/blind_review.md`）

> 本文件定义生成后、交付前的独立对抗盲审协议与结构化采纳表契约，由 `SKILL.md` 第 4 步按需加载，并通过 `save-review-report` 落盘为不可变轮次归档 `.review/reviews/round_NNN.json` 与 `review_report.json`。所有枚举、门控、轮次上限与防环规则的唯一机器真源（SSOT）位于 `presets/review_rules.yaml`。

## 1. 上下文隔离原则（Anti-Rubber-Stamp）
- **隔离对象**：评审者 **MUST NOT** 读取生成阶段的推理过程、`design_contract.json` 设计自评或先前返工历史；仅接收：**任务目标/受众背景 + 最终产物（编译后页面/文本与渲染图）+ 必要事实来源**。
- **真实性声明**：若宿主环境支持独立 Subagent / 全新会话评审，标记 `"is_isolated": true`；若宿主不支持而由当前上下文执行自检，**MUST** 如实标记 `"is_isolated": false`，严禁将同上下文自检包装为独立盲审。非隔离自检的交付决策上限强制锁定为 `READY_FOR_HUMAN`，不可直出 `PASS`。

## 2. 对抗性检查、证据绑定与反环规则
- **主动找茬指令（非硬阻断门）**：评审时主动寻找 **至少 3 处**潜在可改进问题（逻辑跳跃、标题超出证据支撑、表格轴混杂、G1–G6 风险、媒介错配或视觉遮挡）并给出可定位证据；但若交付件确已成熟且无实质缺陷，**允许少于 3 条**，严禁为了凑数制造伪缺陷。
- **严格证据绑定与 Contact Sheet 禁令**：
  - 严格模式（`--strict` / `schema_version >= "2.0"` / 绑定哈希）下，每条 Finding 必须携带当前 `render_report.json` 中对应 `page_id` 的真实 PNG `sha256` 证据（`page_id == "deck"` 须引用实际渲染页 PNG 哈希）。
  - **严禁**仅以 `contact-sheet.png` 作为 `G1–G3` 或 `resolved` 状态的唯一证据。
- **G1–G6 与 5 遍快扫 CheckResult**：`fatal_gates`（`G1..G6`）与 `five_passes` 仅接受 `PASS | FAIL | UNKNOWN | NOT_RUN | NEEDS_USER | NOT_APPLICABLE`；`overall_verdict == "PASS"` 要求所有必检项为 `PASS`（或经说明的 `NOT_APPLICABLE`），`UNKNOWN` 绝不等同于 `PASS`。
- **未决结转与指纹振荡防环**：
  - 局部复审仅可凭显式前序绑定哈希继承未改动页（修改量化数值或结论时强制复核 `G1`/`G4`）。
  - 每轮 `round_NNN.json` 自动结转上一轮未解决（`open | accepted | needs_user`）的 Finding，防止局部复审吞掉未决缺陷；仅当新增/重开的 Finding 命中经 patch/resolved/rollback 后的既有 `finding_fingerprint` 时触发 `oscillation_detected=true`（被动结转不触发）。
- **保留既有评分**：沿用 `constitution_and_qa.md` 的双级 1–4 分评估与 G1–G6 一票否决，不引入 70 分总分硬卡。

## 3. 采纳表（Adoption Table）与路由规则
每条评审发现必须形成结构化记录并落盘至 `review_report.json`（通过 `ppt_expert_exec save-review-report`）：

| 字段 | 要求（SSOT：`presets/review_rules.yaml`） |
| --- | --- |
| `finding_id` | 唯一发现 ID（严格模式必填；缺失时可确定性生成） |
| `finding_fingerprint` | 缺陷指纹（用于跨轮振荡检测） |
| `page_id` | 关联页码（如 `p03` 或整册 `deck`） |
| `category` | `language \| logic \| fact \| layout \| visual_hierarchy \| accessibility \| brand_compliance` |
| `severity` | `fatal \| high \| medium \| low` |
| `issue` | 客观缺陷描述（不含修改自夸） |
| `evidence` | 具体页内位置、矛盾数字、缺失来源，及当前 `render_report.json` 对应页 PNG 哈希 |
| `decision` | `accept \| reject \| needs_user` |
| `status` | `open \| accepted \| patched \| resolved \| regressed \| waived \| needs_user \| rejected` |
| `reason` | 采纳、拒绝（如不属实/超出范围）或待用户裁决的理由 |

- **路由边界**：
  - 仅 `decision == "accept"` 的条目进入第 5 步 `apply-review-patch`（单轮软缺陷上限 `max_soft_findings_per_round: 2`）；
  - 涉及核心结论调整、页序重排、页面拆分或 `page_id == "deck"` / `scope == "deck_wide"` 的 `accept` 项，**MUST** 回到 `save-plan → confirm-plan` 重新锁定，不得通过局部 patch 偷改已确认语义；
  - `needs_user` 项交由用户确认后再决定是否触发 `apply-review-patch` 或重订计划。
