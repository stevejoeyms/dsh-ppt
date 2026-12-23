# Proposal

> 威胁模型：T1 单人本机受信任环境。可观测结果：F01 类跨页语义冲突、F05 类版式空洞、人工改稿后的质检真空被确定性检查捕获；蒸馏逐字重复页不再被拆分为不同表达模式。Out of Scope 见文末。

## Why

两份 2026-12-23 生产复盘证实：引擎把全部确定性算力花在形式层（像素/几何/OOXML），语义正确性覆盖为 0——事实基座只记「数」（`quantitative/qualitative/threshold`），不记「实体是谁、什么时候发生」，同一事实的多处表达全靠手写，错误在图表之间迁移（打码时点错 3 次、7 轮盲审 0 捕获）；蒸馏侧 40pt 取整几何签名把逐字重复页拆成不同模式（180 模式虚高）、Track 判据把 connector/group 流程图一律判为不可提取。根因同构：**语义缺少唯一真源（SSOT）与绑定校验**——与视觉层引入 `design_contract.json` 之前是同一种结构缺口。

## What Changes

- **事实基座扩展（对齐前置的载体）**：`facts.py` 新增 `entity`（术语→指什么→kind→`say/never`→`confidence`）与 `timing`（系统→触发时点→产出→落点→渠道→`confidence`）事实类型；`confidence=low` 条目 Fail-Closed 阻断 `confirm-fact-base`，不允许继承；对齐表（主题句/听众背景/术语/时点/语气样本）并入事实基座，不建第二真源文件。
- **声明式语义绑定与跨页勾稽**：计划页与 SVG 可声明 `fact_refs` / `data-fact-id`+`data-fact-value`；qa-lint 校验同一 fact 的跨页多处表达值一致且与事实基座一致，冲突 Fail-Closed 阻断（F01 根治路径）。
- **版式完整性检查（规则族 B）**：孤儿结论线、正文区竖向空洞 >150px、跨页重复标题、同级同类元素填充/描边不一致，进 `qa-lint --stage pre`，黄灯告警；阈值从 `design_contract.json` 骨架读取，不写死。
- **标题风格机检（AI 味 5 规则）**：≤9 字占比 ≥1/3、「A，B」两分句式 ≤1/3、问句 ≥2、抽象后缀禁令、动作词要求，在 `confirm-plan` 以黄灯输出，`--ack-title-style` 逐项放行。
- **`recheck-deck` 新命令**：对人工改过的 `.pptx` 重跑后置 QA + 版式完整性 + 语义绑定勾稽，落盘独立 `recheck_report.json`；对 `run_state` 零写入、不签发交付证书（解决「交付即起点」错配）。
- **蒸馏聚类修复**：F1 网格容差几何距离 + 文字感知近重复合并（角色互换页保持独立，AC-34 不变量不破坏）；F2 `VARIANT_SCARCITY` 降为 info（不再计入黄灯 ack 清单）、新增 `NEAR_DUPLICATE_MODE_SPLIT` 黄色告警；F4 超预算报错直接给出可行入口建议（`slide_count=21 → --entry case-deck`）。
- **Track A/B 判据重设（F3，行为级 BREAKING）**：从「命中 connector/group 即 Track B」改为「形状可编辑性 + 结构可抽象性」；真不可编辑载体（3d_chart/smartart/图片贴图/uneditable_vector）仍留 B。既有 B 类流程图页预计升 A，mode 统计口径变化。
- **蒸馏预览与交付分离**：`preview_by_mode.pptx` 显式标注 `human_preview_only`；新增机器可读 `mode_review_manifest`（逐 mode 人工看图复核清单 + Track A 交付候选索引），把「聚类只当缩小范围、人必须看图」制度化。
- **渲染后端补强**：`render_preview.py` 新增 Windows PowerPoint COM 后端（PowerShell 子进程实现，杀卡死进程 + finally Quit 兜底），纳入既有 `RendererBackend` 协议与 `--required` Fail-Closed 语义；非 win32 行为不变。
- **插件与 SKILL**：`ALLOWED_COMMANDS` 增加 `recheck-deck`（`index.js` 保持 ≤250 LOC）；SKILL.md 工作流第 1 步前插入「主题与背景对齐」阶段（七必问 + 四张对齐表 + 退出条件），三端字节一致。

## Capabilities

### New Capabilities

（无——全部落入既有能力域边界；「语义真源」是事实基座能力的扩展而非新域，避免出现 catch-all 能力）

### Modified Capabilities

- `qa-and-patch-engine`：事实基座类型扩展与低置信阻断、声明式语义绑定勾稽、版式完整性与标题风格黄灯、只读 `recheck-deck` 重验入口。
- `template-distillation`：近重复合并与告警语义修正（F1/F2）、入口路由报错指引（F4）、Track 判据重设（F3）、预览/交付分离与逐 mode 人工复核清单。
- `dsh-plugin-and-packaging`：白名单扩展（`recheck-deck`）与 SKILL.md 对齐阶段更新（三端一致约束不变）。

## Impact

- 引擎：`facts.py`、`workflow.py`、`qa_lint.py`、`render_preview.py`、`cli.py`、`contracts.py`（骨架阈值读取）、`distill_catalog.py`、`distill_index.py`、`distill_geometry.py`、`distill_tracks.py`、`distill_preview.py`、`delivery.py`（只读模式复用）
- 插件：`plugins/ppt-expert/index.js`（白名单 +1）、`SKILL.md` ×3（`plugins/`、`.dsh/`、`.agents/`）
- 测试：既有 v5/v6 fixture 中 `VARIANT_SCARCITY`/Track/告警断言同步更新；新增 AC-52..AC-62 场景（编号续接 AC-51）
- 依赖：零新增第三方依赖（COM 走 PowerShell 子进程）；`third_party/ppt-master` 字节零修改
- 兼容性：v5 既有 `fact_base.json`（仅三类事实）继续有效；无绑定声明的既有计划不受勾稽阻断（仅黄灯提示未绑定的结构化图形页）

## Out of Scope（MVP 裁剪）

- 从渲染产物事后自动提取 (实体,属性,值) 三元组（已决策走声明式绑定）
- 自动生成可编辑 `.potx` 版式库（只出机器可读 manifest，构建仍由人/脚本完成）
- 人工改稿完整重入 patch 流水线（复盘 P3 项，二期；本期只做只读 recheck）
- 纯 Python 降级渲染器（本期只补 COM 后端）
- LLM 语义审查、标题自动改写（只检不改）
- 既有 AC-01..AC-51 的重编号或语义变更
