# Proposal: v5-reliability-distill-mvp

**Threat Model**: `T1 单人本机受信任工作区 / T2 团队内网可信工作区`（外部 `.pptx`/ZIP/XML/SVG/PRD 按不可信内容校验；**Agent 自证**——即 Agent 自己生成并回传确认 token——是需要显式防御的主要失效模式）。  
**Observable Outcome**: (1) 环境、多层模板根（只读内置层 + 可写数据层）与平台感知的 240 字符嵌套写探针在开跑前一次性 Fail-Fast 探活；(2) 0-Token 确定性蒸馏显式采用「0 页纯净母版壳 + 代表页参考库」方案，如实拆出 `source_slide_count`、`clean_template_slide_count` 与 `geometry_family_count`，经独立人类渠道 `confirm-template`（含逐条 warning `ack` 与缩略图 `>0`）后方为 `production_ready`；(3) v5 run 默认强制 `fact_base` 门禁（支持定量/定性/阈值三类事实），删除 `fact_base.json` 仍阻断；(4) `apply-review-patch` 拒绝空改，`save-review-report --strict` 以 finding 自身的 `evidence_png_sha256` 为锚点校验真实像素变化；(5) 移除 `retokenize` 与 `style_contract.json`，保持 `design_contract.json` 为唯一视觉 SSOT。  
**Out of Scope**: 不使用 LLM/VLM 做图片理解或模板美学打分；不自动挑选 222 页源页、不自动清洗外部关系、不自动抽取 PRD 事实；不把全量 362 张源 SVG 塞入契约（推迟到后续版本，本版仅引用代表页 SVG）；不修改 `third_party/ppt-master`；不依赖 Windows 注册表长路径开关、Junction 或运行时修改 `._pth`；不实现 `retokenize` 或第二套 `style_contract.json`；不新增渲染后端或提高返工轮次上限。

## Why

真实线上运行（`tmp/problem_online_1.txt` 与 `tmp/problem_online_2.txt`）暴露了五类系统性“假绿”与阻断：
1. **运行时与 Windows 路径盲区**：`preflightPython()` 吞掉候选错误且未识别 `._pth`；`templates/.staging/` 与上游深层子目录叠加易超 260 字符，且缺少插件级 `dataRoot`/`stagingRoot` 配置通道。
2. **蒸馏指标失真与 `clean_template` 语义不清**：`_strip_sample_slides` 清空正文却无独立 `clean_template_slide_count` 校验，版式去重含 `master_index` 虚高，用色/字体降级缺透明报告。
3. **“人工确认门”缺统一原语且易退化为自证**：若工具返回值直接把 `review_token` 回传给 Agent，Agent 即可自证放行。
4. **事实门禁与返工证据链可被绕过**：`fact_base` 缺席时默认放行、无法表达定性口径；“最近一次渲染 + 补丁回执”启发式会被渲染两次或重编译路径绕过。
5. **CLI/SOP 漂移**：线上方案引用了不存在的 `retokenize` 与平行 `style_contract.json`。

## What Changes

1. **统一运行时、双层模板根与平台感知短路径预检**（`runtime_paths.py`、`preflight.py`、`plugins/ppt-expert/runtime.js`、`index.js`、`cordis.patch.yml`）。
2. **0-Token 蒸馏、诚实指标拆分与统一确认原语**（`attestation.py`、`distill_geometry.py`、`distill_style.py`、`template_health.py`、`template_registry.py`）。
3. **v5 强制事实门（含定性/阈值）与 Finding 锚定返工证据**（`run_state.py`、`facts.py`、`rework_evidence.py`、`patcher.py`、`render_preview.py`、`review.py`）。
4. **CLI / SKILL 三端对齐与兼容性**（明确超预算裁剪与 `--theme` 对比度修复路径，移除 `retokenize`）。
