# 独立对抗盲审规约与采纳表（`presets/blind_review.md`）

> 本文件定义生成后、交付前的独立对抗盲审协议与结构化采纳表契约，由 `SKILL.md` 第 4 步按需加载，并通过 `save-review-report` 落盘为 `review_report.json`。

## 1. 上下文隔离原则（Anti-Rubber-Stamp）
- **隔离对象**：评审者 **MUST NOT** 读取生成阶段的推理过程、`design_contract.json` 设计自评或先前返工历史；仅接收：**任务目标/受众背景 + 最终产物（编译后页面/文本与渲染图）+ 必要事实来源**。
- **真实性声明**：若宿主环境支持独立 Subagent / 全新会话评审，标记 `"is_isolated": true`；若宿主不支持而由当前上下文执行自检，**MUST** 如实标记 `"is_isolated": false`，严禁将同上下文自检包装为独立盲审。

## 2. 对抗性检查与反谄媚指令
- **主动找茬指令（非硬阻断门）**：评审时主动寻找 **至少 3 处**潜在可改进问题（逻辑跳跃、标题超出证据支撑、表格轴混杂、G1–G6 风险、媒介错配或视觉遮挡）并给出可定位证据；但若交付件确已成熟且无实质缺陷，**允许少于 3 条**，严禁为了凑数制造伪缺陷。
- **保留既有评分**：沿用 `constitution_and_qa.md` 的双级 1–4 分评估与 G1–G6 一票否决，不引入 70 分总分硬卡。

## 3. 采纳表（Adoption Table）与路由规则
每条评审发现必须形成结构化记录并落盘至 `review_report.json`（通过 `ppt_expert_exec save-review-report`）：

| 字段 | 要求 |
| --- | --- |
| `page_id` | 关联页码（如 `p03` 或整册 `deck`） |
| `category` | `language \| logic \| fact \| layout` |
| `severity` | `high \| medium \| low` |
| `issue` | 客观缺陷描述（不含修改自夸） |
| `evidence` | 具体页内位置、矛盾数字或缺失来源 |
| `decision` | `accept \| reject \| needs_user` |
| `reason` | 采纳、拒绝（如不属实/超出范围）或待用户裁决的理由 |

- **路由边界**：
  - 仅 `decision == "accept"` 的条目进入第 5 步 `apply-review-patch`；
  - 涉及核心结论调整、页序重排或页面拆分的 `accept` 项，**MUST** 回到 `save-plan → confirm-plan` 重新锁定，不得通过局部 SVG patch 偷改已确认语义；
  - `needs_user` 项交由用户确认后再决定是否触发 `apply-review-patch` 或重订计划。
