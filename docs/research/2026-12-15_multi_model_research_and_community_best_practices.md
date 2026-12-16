# **AI Harness 专业 PPT 生成能力建设研究报告**

**研究基准日：2026 年 12 月 15 日**

**研究定位：Presentation Engineering × AI Agent Architecture × Professional Consulting × Design System**

本次研究的核心，不是寻找一个能够自动生成 PPT 的工具，而是确定如何为 AI Harness 建立一套能够长期使用、持续演进、跨业务场景复用的专业演示文稿生产能力。

经过两部分案卷、独立研究、事实核验、交叉质询及补充检索，我认为最值得关注的三个方向是：

- **PPT Master**：专业 PPT 生成、设计资产管理、SVG 到原生 PPTX 编译及已有文件编辑。
    
- **Presenton**：HTML-first 生成架构、模板系统、自托管及 API 服务化。
    
- **PPTAgent / DeepPresenter**：Agent 自主设计、环境反馈、视觉评审与迭代修正。
    

这三个方向分别解决了不同层次的问题。自主建设时，不应简单复制某个项目的完整架构，也不应在已有成熟实现的情况下，从底层重新开发整套 PPT 生成引擎。

## **0. 独有贡献及处置表**

以下按实际案卷中的轮次及作答席位登记。引文来自冻结材料，并不代表其中的事实已经得到独立验证。

|作答席与冻结坐标|独有贡献及原文引述|处置|
|---|---|---|
|Gemini · 20|“我只是一个语言模型，理解不了这个问题”|无有效研究贡献，不计入证据|
|Grok · 20 §7–10|“将上述原则编码为 Skill 规则与 QA 检查项”|采纳，形成设计方法论与工程执行分层|
|Kimi · 20 §3、§8|“双引擎+中间表示层”；参考资产四级利用|部分采纳。保留中间层及参考分级，不预设双引擎|
|GLM · 20 §7|“最大风险不在生成质量上限，而在失败模式的不可预测性”|采纳为工程设计原则；不采纳未经测算的 40% QA 投入比例|
|DeepSeek · 30|“选型结论仍应保留为‘暂定判断 + 可推翻条件’”|采纳核验框架，修正部分来源归属与证据强度|
|Gemini · 40 §5–8|“其默认模式是自由设计”；“取消‘MVP 默认双引擎’”|采纳。重新纳入 SVG/HTML 编译路线及单引擎方案|
|Grok · 40 争议1|“维护模式（maintenance mode）≠ 死亡”|采纳其逻辑区分；具体维护者声明仍需核实|
|Kimi · 40 §2–3|“新候选库 office-kit/pptx”；“路线 C 拆分为 C1……与 C2”|采纳。新增原生读写库与结构化编译候选|
|GLM · 40|sealed_unknown|缺席，未取得可用质询材料|
|DeepSeek · 50 §2–3|“Brand / Style / Layout / Deck 四类可复用工作区”；DSH 插件实例|采纳为资产架构与集成候选，并独立核查|
|Grok · 51|TASK_ABANDONED_BY_HUMAN|新媒体反馈未取得，覆盖与风险未知|
|小红书 · 新媒体渠道|未分配|未纳入，不构成亲历反馈证据|

案卷中最有价值的交叉质询，是纠正了首轮研究对 HTML/SVG 路线的过早排除，以及将高星开源项目误用为固定模板优越性的证明。

这两项修正会实质改变最终 MVP 方案。

## **1. 证据账本**

### **1.1 本成案新增核验记录**

以下仅登记本席独立检索、工程实测及新增判断。原案卷 [V-1] 至 [V-11] 保持原编号，不重新登记。

证据区分为：一手项目文档、厂商声明、学术研究、第三方观察、实际工程测试和研究推断。

|主张编号|核验结果|来源及证据边界|
|---|---|---|
|[S-1]|**已核实**：PPT Master 采用 SVG 中间表示及原生 PPTX 编译，并具有独立的已有 PPTX 保真编辑工作流|官方技术文档 E1|
|[S-2]|**已核实（功能声明）**：PPT Master 已支持 Brand、Style、Layout、Deck 分层设计资产|官方模板指南 E2；实际复用效率未知|
|[S-3]|**已核实（功能声明）**：PPT Master 可通过额外导出选项生成数据绑定的原生图表和表格|官方 FAQ E3；复杂图表覆盖率未知|
|[S-4]|**已核实**：Presenton 的自定义模板采用 HTML 与 Tailwind CSS，支持可编辑 PPTX 导出|官方仓库 E4；具体元素保真度未实测|
|[S-5]|**已核实**：dom-to-pptx 可以将部分 HTML/CSS 元素映射为原生 PowerPoint 对象，而非整页图片|官方仓库 E5；部分复杂图形仍需图片或 SVG 降级|
|[S-6]|**已核实**：PptxGenJS 官方维护者明确说明不能直接加载已有 PPTX 模板|2025-05-24 官方讨论 E6|
|[S-7]|**已核实**：python-pptx 官方包仍为 2024-08-07 发布的 1.0.2；不能仅凭发布频率判定不可用|PyPI E7，另有本席工程实测|
|[S-8]|**已核实**：office-kit/pptx 提供已有 PPTX 读写、验证及 TypeScript 生成能力|官方仓库 E8；生产成熟度未验证|
|[S-9]|**已核实**：Anthropic 官方 PPTX Skill 将新建与已有文件编辑划分为不同工作流，包含 OOXML 解包、修改与重新打包|官方 Skill 及许可证 E9；不视为可自由复制的开源代码|
|[S-10]|**已核实**：DSH 社区已经存在 PPT Master 封装插件及其他 PPT 生成插件|社区仓库及 DSH 官方插件机制 E10、E11|
|[S-11]|**已核实**：DeepPresenter 采用环境反馈与反思机制，具有公开研究论文及实现|学术论文及项目仓库 E12；不直接证明企业咨询场景效果|
|[S-12]|**已核实**：Gamma 官方文档承认部分图表静态化及导出布局、字体差异|官方帮助文档 E13；不扩大解释为所有图表均不可编辑|
|[S-13]|**已核实（功能声明）**：Microsoft Copilot、Plus AI、Beautiful.ai 均具有不同形式的原生 PowerPoint 或可编辑 PPTX 工作流|厂商官方文档 E14 至 E16|
|[S-14]|**已核实（功能声明）**：商业组件 Aspose.Slides 可读取、创建、编辑已有演示文稿及原生图表|官方文档 E17|
|[S-15]|**已实测**：python-pptx 1.0.2 能完成基础中文 PPTX 生成、原生图表与表格创建、局部文本修改、重新读取及 LibreOffice 渲染|本席 2026-12-15 容器实验，详见第 10 节|
|[S-16]|**研究推断**：复用已有生成能力并建设自主控制层，比直接开发完整生成引擎更适合当前 MVP|[S-1] 至 [S-15] 的能力边界；尚需目标 Harness 实测|
|[S-17]|**未知**：目标模型下，固定模板、组件组合、自由 SVG 设计的质量、耗时及人工修改成本排序|案卷与本席均未取得完整统一案例对照数据|
|[S-18]|**研究推断**：按页面类型选择生成方式，比整份 PPT 强制使用一种技术路线更有扩展价值|原生数据图表与 SVG/HTML 视觉表达的能力差异|
|[S-19]|**未知**：真实社区用户对各候选方案长期使用的负面反馈分布|新媒体任务未取得有效反馈，不能据此作满意度判断|
|[S-20]|**研究推断**：已有 PPTX 编辑与参考驱动新建应采用不同的保真合同与质量验收机制|[S-1]、[S-9]、[S-15]|

### **1.2 证据等级与研究状态**

|证据类型|本次状态|可以支持|不能支持|
|---|---|---|---|
|本席实时检索|已执行|官方项目能力、架构、部分技术限制|未实际运行项目的生产质量|
|案卷实时检索|已取得 DeepSeek 正文|提供候选及待核线索|自动视为全部事实已核验|
|学术研究|有公开论文|技术方法具有研究先例|直接外推到用户业务场景|
|本席工程测试|已完成有限冒烟测试|基础 PPTX 原生对象生成及局部修改可行|所有候选的相对优劣|
|GitHub 社区实践|已取得项目资料|工程实现、工作流与技术组合|社区普遍满意度|
|新媒体亲历反馈|未取得|无有效新增证据|不存在负面反馈或风险|

本席优先核查了可能改变最终架构的承重事实，而不是重新验证所有产品排名、下载量和宣传性指标。

## **2. 重大冲突及主张裁定**

### **2.1 不应将技术生成、模板生成和自由设计视为互斥路线**

这是首轮案卷中最关键的概念混淆。

实际上，PPT 生成至少有四个独立维度。

|维度|可选方式|
|---|---|
|设计决策|固定模板、参考驱动、AI 自主设计|
|布局表达|占位符、组件参数、JSON、SVG、HTML/CSS|
|工程实现|python-pptx、PptxGenJS、DrawingML 编译、商业组件|
|最终交付|原生 PPTX、PDF、HTML、图片|

例如：

- 固定模板可以通过原生 PPTX 技术实现。
    
- 自由设计可以通过 SVG 编译生成原生 PPTX。
    
- HTML 设计也可以转换为可编辑 PowerPoint 对象。
    
- 原生 PPTX 并不保证其中的每个图表都具有可编辑的底层数据。
    

**裁定：驳回将“技术生成”和“模板参考”作为二选一的比较框架。**

后续应分别比较设计策略、布局表达与工程引擎，再组合成不同工作流。

依据：[S-1]、[S-3] 至 [S-6]。

### **2.2 逐项冲突裁决**

|原主张及来源|新证据与适用条件|最终裁定|
|---|---|---|
|高星开源项目支持固定模板优先；Grok 20|PPT Master 当前技术文档明确存在自主 SVG 设计及模板路线|**改判**。星标不能证明模板优越|
|python-pptx 已停止维护，因此存在重大生产风险；Kimi 20、[V-1]|2024 年 8 月发布的版本仍存在，2026 年有公开 issue；本席基础工程测试通过|**附条件采用**。发布停滞属风险信号，不等于不可使用|
|2026-02-03 合并 AI Theme PR #1567；案卷 [V-2]|未取得可信原始 PR 证据，且本身为 Kimi 首答主动披露的冲突来源|**驳回该证据**。纠正其原材料归属|
|PptxGenJS 可以作为通用模板生成引擎；Grok 20、[V-11]|2025-05-24 官方维护者明确不能导入现有模板|**改判**。适用于从零创建及代码定义母版，不直接承担已有模板读取|
|HTML 转换通常等于图片化；GLM 20|2026 年可见的 Presenton、dom-to-pptx 文档支持原生对象生成|**改判**。区分扁平化导出与原生对象映射|
|LLM 永远不应写 OOXML；Kimi 20|Anthropic Skill 的已有文件工作流包含受控的 XML 修改|**附条件修正**。禁止无约束重建整包，不禁止验证后的局部修改|
|Gamma 导出的图表不可编辑；[V-5]|官方明确部分导入图表静态化，未证明所有图表统一如此|**缩小适用范围**。不得承诺全部图表数据可编辑|
|LibreOffice SSIM 约 0.888–0.909，因此溢出 QA 不可靠；[V-7]|指标来自特定版本、字体及测试集，且案卷提出竞品作者利益冲突|**降低把握**。保留多渲染器机制，不采用 SSIM 推算溢出误报率|
|Storyline 先行能够显著减少返工；[V-9]|存在厂商与社区工作流先例，没有受控效率比较|**维持流程要求，降级效果判断**|
|Tome 因缺失 PPTX 导出而关停；[V-6]|历史功能限制与产品关停并不能建立单一因果关系|**驳回因果断言**|
|外部 Skill 可以直接复用；Kimi 20|Anthropic 专有许可，以及多个社区项目的授权不明确|**改判**。先核查许可证及依赖，再决定复用|
|应默认采用 Python + JavaScript 双引擎；Kimi 20|两套引擎涉及重复样式映射、运行环境及维护逻辑|**暂缓**。单主引擎优先，按实际需要引入第二引擎|

关于时效性：这里采用的是当前可访问项目文档、带日期的维护者说明及实际测试结果。对于无明确更新时间的官方文档，仅将其视为本次访问时可见的能力声明，不擅自赋予精确发布日期。

## **3. 第一性原理：专业 PPT 生成到底要解决什么问题？**

我认为应该将 PPT 生成理解为一种 **Presentation Engineering（演示文稿工程）**，而非普通的文档格式转换。

一份专业 PPT 的价值由五部分构成：

|能力层|核心问题|
|---|---|
|Narrative|应该讲什么，逻辑顺序是什么？|
|Information Design|应该如何组织每一页的信息？|
|Visual Design|应该选择怎样的视觉语言和表达形式？|
|Presentation Engineering|如何稳定生成真正可编辑的 PPTX？|
|Quality Assurance|如何确保输出正确、专业且可维护？|

传统 AI PPT 工具的问题，不一定是生成引擎不够好，而是将这五类问题全部交给一个模型、一次生成过程解决。

这会产生典型问题：故事线正确但页面难看，视觉效果惊艳但无法编辑，版式整齐但缺少有效信息，或者内容和数据与来源不符。

因此，我更推荐以下分工：

|交给 AI 判断|交给工程系统执行|
|---|---|
|理解受众和任务|文件读取与写入|
|组织叙事结构|坐标、尺寸、布局计算|
|选择适当的表达形式|原生图表和表格构建|
|选择参考资产|模板读取及组件装配|
|评估视觉效果|结构校验和渲染|
|提出修改建议|局部修订及版本管理|

**AI 负责专业判断，工程系统负责可靠执行，设计资产负责提供成熟经验。**

三者缺一不可。

## **4. 行业与社区最佳实践**

### **4.1 主流商业产品**

不建议把商业 AI PPT 产品作为唯一技术依赖，但它们非常适合用来对标产品能力与交互工作流。

|产品|核心模式|最值得借鉴|主要局限及验证点|
|---|---|---|---|
|[Microsoft Copilot](https://www.microsoft.com/microsoft-365/copilot?utm_source=chatgpt.com)|PowerPoint 原生协作|企业模板、已有文件、文档联动|订阅、组织配置及模板遵循质量|
|[Plus AI](https://plusai.com/?utm_source=chatgpt.com)|原生演示生成与编辑|页面级操作、自有模板、Slide Library|商业服务依赖及数据安全|
|[Gamma](https://gamma.app/?utm_source=chatgpt.com)|生成式布局|信息组织、快速视觉初稿|导出后的对象结构、字体及图表保真|
|[Beautiful.ai](https://www.beautiful.ai/?utm_source=chatgpt.com)|智能模板与布局规则|自动排版、设计约束、一致性|复杂信息表达和自由设计|
|Canva|设计资产与模板|丰富的视觉资产及低门槛编辑|PPTX 导出保真需独立测试|
|WPS AI、Kimi、百度文库|中文内容与模板生成|中文长文档处理及本土化表达|本次未完成最新版本统一实测|

主要证据：[S-12]、[S-13]；Canva 和国内产品部分来自案卷，未进行完整官方功能核查。

商业产品最值得学习的其实不是“一句话生成 PPT”，而是其不同的设计约束机制：

- Beautiful.ai 代表规则约束的自动布局。
    
- Gamma 代表灵活的内容驱动布局。
    
- Copilot、Plus AI 代表已有 PowerPoint 工作流中的原生协作。
    

自主建设的 Presentation Expert 应当融合上述能力，而不是只模仿其中一个产品的交互。

### **4.2 最值得研究的开源项目**

|优先级|项目|核心能力|推荐用途|
|---|---|---|---|
|P0|[PPT Master](https://github.com/hugohe3/ppt-master?utm_source=chatgpt.com)|SVG→DrawingML、设计模板、原生编辑、已有 PPTX 工作流|首选整体能力底座|
|P0|[Presenton](https://github.com/presenton/presenton?utm_source=chatgpt.com)|HTML-first、模板系统、自托管、API|备选生成底座、模板服务化参考|
|P0|[PPTAgent / DeepPresenter](https://github.com/icip-cas/PPTAgent?utm_source=chatgpt.com)|Agent 生成、反思、视觉闭环|自主设计与 QA 方法参考|
|P1|[python-pptx](https://github.com/scanny/python-pptx?utm_source=chatgpt.com)|原生 PPTX 读取、创建、修改|稳定的基础对象操作|
|P1|[PptxGenJS](https://github.com/gitbrent/PptxGenJS?utm_source=chatgpt.com)|JavaScript 原生生成|从零生成、原生图表|
|P1|[dom-to-pptx](https://github.com/atharva9167j/dom-to-pptx?utm_source=chatgpt.com)|DOM 到可编辑 PPTX|复杂网页式视觉布局|
|P1|[office-kit/pptx](https://github.com/office-kit/pptx?utm_source=chatgpt.com)|TypeScript 原生读写与验证|Node 单栈候选|
|P1|[Anthropic Skills](https://github.com/anthropics/skills?utm_source=chatgpt.com)|Skill 封装、OOXML 编辑与验证|工作流参考，注意专有许可|
|P2|[awesome-ai-ppt](https://github.com/ningzimu/awesome-ai-ppt?utm_source=chatgpt.com)|社区方案分类与索引|持续发现及跟踪新项目|

这里的优先级代表**本次建设中值得投入验证的顺序**，不是经过统一性能测试的产品排行榜。

### **4.3 社区最佳实践的最终提炼**

通过案卷与本席检索，可以提炼出七项具有实际工程参考价值的实践。

|最佳实践|对应建设方式|
|---|---|
|Storyline 与视觉生成分离|先确认叙事，再进入设计和生产|
|专业设计知识 Skill 化|将咨询方法、图表选择、页面结构沉淀为可复用规则|
|结构化中间表示|使用 DeckSpec、SVG 或受限 HTML 表达生成计划|
|参考材料资产化|从已有文件中提取设计系统，而不是每次重新理解|
|原生对象优先|文本、数据图表、表格及流程结构保持可编辑|
|Generate–Render–Review–Fix|生成、渲染、检查、修正闭环|
|新建与编辑分离|自由生成可以重构页面，已有文件编辑强调保真|

这些实践均具有公开项目先例，但**尚不能宣称它们的质量增益已经在统一企业案例中被量化证明**。

其中，PPT Master 最值得关注的是其设计资产与生成能力；DeepPresenter 最值得关注的是自主反思与工具反馈机制；Presenton 最值得关注的是服务化与模板生产方式。

## **5. 候选方案比较与取舍**

### **5.1 生成模式比较**

以下评级为基于实现机制的工程预判，不是实测得分。

|生成模式|专业质量下限|设计自由度|一致性|典型用途|
|---|---|---|---|---|
|固定模板填充|高（依赖优质模板）|低|高|周报、经营报告、固定品牌文件|
|模板与组件组合|中高|中高|高|咨询报告、业务方案|
|参考驱动生成|中高|高|中高|客户风格、优秀案例复现|
|AI 自由设计|波动较大|很高|中|新型信息表达、复杂架构图|
|已有 PPTX 原生编辑|依赖原文件|中|高|内容更新、局部修改|
|混合生成|潜在较高|高|可控|通用 Presentation Expert|

固定模板的优势是限制了设计决策空间，自由生成的优势则是能够根据内容寻找更合适的表达方式。

因此，**模板应该成为可选择的设计约束，而不是强制套用的最终版式。**

### **5.2 候选技术路线逐项裁定**

|候选及来源归属|机会成本|翻转条件|可核查探针|
|---|---|---|---|
|A. PPT Master 直接复用；Grok 20、Gemini 40、[S-1]|依赖其工作流及模型能力，可能产生较长生成耗时|目标模型无法稳定生成 SVG，或复杂图表不达标|同一案例连续生成三次，检查质量、耗时和图表结构|
|B. Presenton 自托管/API；Kimi 20、[S-4]|服务部署、浏览器依赖及额外数据治理|API 和模板系统显著降低整体集成成本|本地部署后测试模板导入、API 生成及导出|
|C. python-pptx + 自建组件；GLM 20、[S-15]|需自行建设版式和设计方法，视觉上限取决于组件库|既有企业模板使用频率很高，且自由设计需求有限|真实模板内容替换、图表及表格测试|
|D. PptxGenJS；Kimi 20、[S-6]|既有模板编辑需要额外方案|新建文件占绝大多数，Node 环境具备优势|统一案例 Scratch 生成、图表编辑测试|
|E. HTML/SVG 编译；Gemini 40、[S-5]|复杂 CSS、字体、图表映射及部署成本|目标模型明显更擅长 Web/SVG 视觉设计|渲染对比及原生对象覆盖率测试|
|F. office-kit/pptx；Kimi 40、[S-8]|新生态的兼容性与维护风险|Node 单栈可显著减少维护成本且保真度达标|三份企业文件读写回归|
|G. Aspose.Slides；本席补充、[S-14]|商业授权、供应商依赖|复杂母版或原生编辑成为刚需，开源方案维护成本更高|SmartArt、动画、母版、嵌入对象保真测试|
|H. Gamma、Plus AI 等商业 API|数据外传、持续成本、平台锁定|在安全合规前提下，综合交付成本显著更低|合同、API 权限、真实输出文件测试|

### **5.3 决策规则**

建议采用硬约束淘汰与多维评分两阶段决策，不使用单一加权平均掩盖严重缺陷。

**第一阶段：硬约束**

- PPTX 必须能够正常打开和继续维护。
    
- 正文必须是可编辑文本。
    
- 数据分析页中需要更新的数据必须使用原生图表或表格。
    
- 不得未经许可复制客户模板、品牌资源或外部项目代码。
    
- 完整新建任务必须经过 Storyline 与页面规划确认。
    
- 内容不得包含未经确认的虚构事实或业务数字。
    

**第二阶段：候选评价权重（本席建议，尚未由用户确认）**

|评价维度|权重|
|---|---|
|专业视觉及信息表达|30%|
|原生可编辑性及维护便利|20%|
|内容准确性|15%|
|生成稳定性|15%|
|人工后编辑成本|10%|
|Harness 集成与运行成本|5%|
|设计资产扩展性|5%|

只有通过第一阶段的候选，才进入第二阶段排名。

## **结论**

- **建设自主 Presentation Expert 控制层，而非从零自研完整 PPT 引擎。** 优先验证并复用 PPT Master，将 Presenton 作为主要备选。[S-1]、[S-4]、[S-16]
    
- **采用设计资产约束下的混合生成。** 长期同时支持固定模板、组件组合、参考驱动及 AI 自由设计，不提前锁死单一模式。[S-17]、[S-18]
    
- **默认保留人工 Storyline 与页面规划确认门。** 这是用户已确定的工作流要求，其降低返工的实际幅度仍待验证。[V-9]
    
- **使用原生 PPTX 作为正式交付目标。** 将原生对象、数据绑定和母版保真分别验收，不简单地把生成 `.pptx` 文件视为满足可编辑要求。[V-5]、[S-3]、[S-15]
    
- **MVP 不默认建设双引擎、完整编辑器或多 Agent 系统。** 优先复用一个主引擎，只有主引擎不能满足关键需求时，再加入 python-pptx、PptxGenJS 或商业组件。[S-6] 至 [S-9]
    
- **设计资产是长期核心资产之一。** 采用 Brand、Style、Layout、Deck、Component、Reference 分层组织，优先复用合规成熟资源。[S-2]
    
- **强制生成后 QA 闭环。** 文件结构、内容准确性及明确的严重布局缺陷应阻断交付；主观视觉评价主要用于修正建议。[V-7]、[S-11]
    
- **目前具备进入 MVP 原型验证的证据，但尚不足以锁定最终生产引擎。** 目标模型、真实企业模板及完整候选对照测试仍是选型门禁。[S-15]、[S-17]、[S-19]
    

## **6. 推荐的 Presentation Expert 能力架构**

基于上述结论，我建议把自主建设重点放在 **专业方法论、生成路由、资产组织和质量控制** 上。

### **6.1 总体架构**

```
                 User Intent / Source Materials
                              │
                              ▼
              Presentation Expert（能力入口）
                              │
             ┌────────────────┼────────────────┐
             ▼                ▼                ▼
        Narrative         Information       Design
          Skill            Design Skill     Skill
             │                │                │
             └────────────────┼────────────────┘
                              ▼
                   Storyline + Page Plan
                       用户确认
                              │
                              ▼
                  DeckSpec / Design Brief
                              │
                 ┌────────────┴────────────┐
                 ▼                         ▼
           Generation Router         Design Assets
                 │                         │
        ┌────────┼────────┐       Brand / Style
        ▼        ▼        ▼       Layout / Deck
      New      Fill     Edit      Component / Reference
        │        │        │
        └────────┼────────┘
                 ▼
           Generation Plugin
          PPT Master / Adapters
                 │
                 ▼
            Native PPTX
                 │
                 ▼
           Quality Assurance
       内容 / 结构 / 渲染 / 视觉
                 │
          Fail ──┴── Pass
            │         │
           Fix      Delivery
```

### **6.2 Skill、Plugin、Agent 的职责**

|模块|职责|MVP 实现|
|---|---|---|
|Presentation Expert|理解用户意图，控制生成流程与交付标准|一个入口 Skill|
|Narrative Skill|故事线、结论组织、受众适配|SKILL.md + 方法论参考文件|
|Information Design Skill|页面信息结构、图表选择、表达形式|设计决策指南|
|Visual Design Skill|风格、配色、布局、设计资产选择|Style Guide + References|
|Generation Plugin|调用生成引擎、处理 PPTX 文件|封装成熟项目|
|Asset Library|管理品牌、样式、版式、参考材料|本地文件与元数据|
|QA Plugin|渲染、结构检查、数字核对|规则脚本 + 视觉评审|
|Presentation Agent|根据上下文自主编排上述能力|初期由 Harness 主 Agent 承担|

**MVP 无需真的拆成多个独立 Agent。**

可以先做一个 Presentation Expert Skill，其内部包含多个方法论模块，由现有 Harness Agent 按需读取。

等到任务复杂度、上下文隔离或并行生成确实成为瓶颈，再拆分 Narrative Agent、Design Agent 和 Reviewer Agent。

### **6.3 推荐 Plugin 工具接口**

不要直接把某个项目的所有底层工具暴露给主 Agent。建议保留一组稳定的高层能力接口。

|Tool|功能|
|---|---|
|`presentation_inspect`|分析已有 PPTX、参考材料和模板|
|`presentation_assets`|搜索或读取可用设计资产|
|`presentation_build`|根据确认后的页面规划生成 PPTX|
|`presentation_render`|生成逐页视觉预览|
|`presentation_validate`|检查内容、布局及文件结构|
|`presentation_edit`|对指定页面或元素进行修改|

底层可调用 PPT Master，后续可以替换为 Presenton 或其他引擎，而不改变用户侧核心工作流。

## **7. 专业演示设计方法论**

这一部分决定 Presentation Expert 是普通 PPT 生成器，还是能够承担专业咨询和业务表达的能力系统。

### **7.1 内容与叙事层**

|方法论|适用场景|Skill 应执行的动作|
|---|---|---|
|Pyramid Principle|咨询、研究报告|结论先行，组织支撑论据|
|SCQA / SCR|业务方案、决策汇报|建立问题背景、冲突及解决方案|
|MECE|分析与方案设计|检查分类重复与重要遗漏|
|BLUF|高管汇报|优先呈现结论与待决策事项|
|Action Title|咨询和分析页|使用表达洞察的结论型标题|
|Evidence-based Storytelling|数据分析|建立结论与来源证据的对应关系|
|Problem–Solution–Impact|功能介绍|说明问题、能力及预期价值|
|Concept–Example–Practice|培训|原理讲解、案例、实践行动|

需要特别注意：Action Title 和 MECE 并不是所有页面都必须执行的硬规则。

封面、目录、章节分隔、教学示例、操作指引都可能有不同的表达需求。

因此，Skill 应当根据页面承担的任务选择方法论，而不是机械地套用咨询报告规范。

### **7.2 信息设计层：从信息关系决定页面结构**

专业 PPT 不是把文字填进模板，而是把信息关系转换成视觉结构。

|信息表达目标|推荐页面形式|
|---|---|
|强调核心结论|Executive Summary|
|比较多个方案|Comparison Matrix|
|解释复杂系统|Architecture Diagram|
|展示业务流程|Process Flow|
|解释上下游关系|System Map|
|展示变化趋势|Line Chart|
|展示指标差异|Bar Chart|
|解释组成关系|Stacked Bar / Composition|
|展示项目阶段|Roadmap|
|说明能力优先级|Priority Matrix|
|介绍产品功能|Screenshot + Annotation|
|展示实施成果|Before / After|
|团队培训|Principle + Example|

长期需要沉淀的并不是几百份完整 PPT，而是上述表达形式及其参数化实现。

同样的 Comparison 页面，可以服务咨询选型、业务方案、技术方案和功能介绍。

### **7.3 视觉设计层**

建议首先建立一套克制、专业、适合高信息密度场景的默认视觉系统。

|设计要素|建议默认规则|
|---|---|
|页面比例|16:9|
|色彩|中性色为基础，1 个主色及必要的语义强调色|
|字体|中文与英文各使用稳定、兼容的字体组合|
|标题|明确层级，避免与正文混淆|
|网格|统一边距、对齐与间距规则|
|图表|图表服务结论，数据标签清晰|
|装饰|克制使用圆角、渐变、阴影和图标|
|信息密度|由阅读场景决定，不强制每页同样稀疏|
|图片|只在解释内容或改善理解时使用|

不建议第一期同时建设十几种风格。

优先做好一种真正专业的默认咨询风格，再扩展企业模板和产品培训风格。

## **8. 模板与参考资产体系**

### **8.1 不应该只建设一个 Template Library**

模板库是必要的，但传统整套 PPT 模板并不是最灵活的资产单位。

建议采用以下分层。

|资产类型|存储内容|示例|
|---|---|---|
|Brand|品牌身份规范|Logo、品牌色、企业字体|
|Style|视觉及信息表达风格|简约咨询、企业报告、产品培训|
|Layout|可复用页面结构|双栏、三栏、对比、数据图表|
|Component|可独立复用的视觉组件|KPI、流程节点、时间轴、矩阵|
|Deck|整套演示文稿结构|项目汇报、调研报告、功能介绍|
|Reference|优秀案例及其设计分析|历史优质页面、参考文件|

例如，同一份业务咨询报告可以由以下组合产生：

- Brand：企业品牌 A。
    
- Style：Minimal Consulting。
    
- Layout：Executive Summary、Comparison、Architecture。
    
- Component：KPI、Decision Matrix、Process Node。
    
- Deck：Business Solution Proposal。
    

后续更换 Brand，就可以在不重做全部版式的情况下适配另一客户。

这比持续维护大量高度重复的整套模板更具扩展价值。

### **8.2 参考已有 PPT 的五种利用方式**

|模式|用户意图|系统应执行的操作|
|---|---|---|
|Style Reference|“做成类似这种风格”|提取配色、字体、信息层级及视觉规律|
|Layout Reference|“参考这个页面的结构”|复用页面的布局关系|
|Component Reference|“复用这个图表或流程图”|提取或重建原生组件|
|Template Fill|“按这个模板生成新的汇报”|保留母版及占位符，填充新内容|
|Native Edit|“修改这份现有 PPT”|对目标页面或对象局部修改，尽量保留其余内容|

这里最容易出现的问题，是 AI 将“参考这个 PPT”误解为“重新设计这个 PPT”。

应明确区分：

- **Reference**：允许重新生成。
    
- **Template Fill**：应遵循指定设计结构。
    
- **Native Edit**：未经授权不得重构无关页面。
    

PPT Master 当前已经区分模板创建、普通生成及保真编辑工作流。这是其最值得复用的能力之一。E1、E2

### **8.3 初始资产库建议**

|MVP 资产|建议数量|
|---|---|
|默认专业 Style|1 套|
|企业 Brand|0–1 套，有授权材料时建立|
|基础 Slide Layout|8–12 种|
|高频 Component|10–15 个|
|常见 Deck Storyline|5 类|
|精选参考页面|15–30 页|

上述数字是控制初始工程范围的建议，不是业界经过验证的最佳数量。

参考素材优先来自自主设计、授权历史文件和明确允许复用的开源资产。公开可查看的咨询公司 PPT，不自动等于可以复制进企业模板库。

## **9. 推荐 MVP 技术栈与工作流**

### **9.1 首选：PPT Master + 自主 Presentation Expert**

经过本次研究，我不建议第一期直接编写一个庞大的 python-pptx 或 PptxGenJS 生成系统。

更合适的技术组合如下。

|技术层|推荐选型|
|---|---|
|Harness|现有 AI Harness / DSH|
|能力入口|自主 Presentation Expert Skill|
|生成底座|PPT Master，固定经过测试的版本|
|设计方法论|自主管理的 Markdown / YAML 规范|
|资产库|本地目录 + JSON 元数据|
|内容与页面契约|轻量 DeckSpec|
|原生 PPTX 辅助操作|python-pptx，按需引入|
|视觉 QA|LibreOffice / 可替换渲染器 + VLM|
|文件结构 QA|ZIP、OOXML、关系检查及原生对象检查|
|备选生成引擎|Presenton|
|最终交付|PPTX + 页面预览 + 内部生成记录|

本次独立检索还发现，DSH 社区已经存在多个 PPT Master 封装项目，包括 pn1024、dashan-0079 和 per1x 等实现。E10

因此，对 DSH 场景，第一步甚至可以先测试现成封装，而不立即开发自己的 Plugin。

不过，这些社区封装的维护质量、具体安装权限、依赖和安全性尚未全部核实。不建议采用每次启动时自动拉取上游最新版本的方式作为正式生产配置。

### **9.2 不建议重新发明庞大的 Deck JSON DSL**

案卷多份材料建议将 Deck JSON 作为唯一事实源。

我部分认同，但认为 MVP 应避免过度工程化。

DeckSpec 负责的是**语义层面的生成计划**，而不是重新定义 SVG、HTML 或 DrawingML 的全部功能。

例如，一个页面只需描述：

```
{
  "slideId": "s03",
  "purpose": "compare_options",
  "title": "混合生成能够兼顾设计自由度与可维护性",
  "evidenceRefs": ["source_01", "source_02"],
  "layoutIntent": "comparison_matrix",
  "content": {
    "options": ["固定模板", "自由设计", "混合生成"],
    "dimensions": ["视觉质量", "可编辑性", "稳定性"]
  },
  "styleRef": "minimal_consulting",
  "editability": "native_objects",
  "generationMode": "component"
}
```

这个中间层不必强制包含所有元素的绝对坐标。

底层引擎可以继续使用其成熟的 SVG、HTML 或原生对象表达，避免维护两套完全重复的布局描述语言。

### **9.3 人机协作工作流**

|阶段|AI 执行|用户参与|
|---|---|---|
|1. 理解任务|判断受众、用途、目标与资料完整性|补充关键意图|
|2. Storyline|生成叙事逻辑及页面标题|确认|
|3. Page Plan|确定每页信息及推荐表达形式|与 Storyline 合并确认|
|4. Design|选择 Style、参考资产与生成模式|通常不需要|
|5. Build|生成原生 PPTX|不需要|
|6. Review|检查内容、渲染及布局|必要时确认主观设计|
|7. Fix|局部修正问题|不需要|
|8. Deliver|交付 PPTX 和预览|继续人工编辑或反馈|

对一般的新建任务，Storyline 和 Page Plan 可以采用一次合并确认，不必强制要求两次独立操作。

对明确要求修改现有某一页的任务，则继承原故事线，仅确认必要的修改范围，避免重复规划整份演示文稿。

### **9.4 MVP 质量验证机制**

|检查维度|检查方式|处置|
|---|---|---|
|内容准确性|来源核对、数字对账|明确错误阻断|
|文件结构|ZIP、XML、关系及必要部件检查|阻断|
|原生可编辑性|检查文本、图表、表格对象|必要对象缺失时阻断|
|页面越界|元素边界检查|非预期越界阻断|
|文本溢出|字体测量、渲染检查|明确溢出阻断|
|元素重叠|几何关系及设计意图|非预期重叠阻断|
|品牌一致性|Token 与母版规则|硬品牌约束违规时阻断|
|信息拥挤|规则与 VLM 评价|修正建议|
|视觉专业性|多模态模型评审|修正建议|
|修改保真|对比未修改页面及相关资源|明确非预期改动阻断|

建议初期自动修正最多两轮。仍存在严重错误时，输出失败原因并进入人工处理，而不是无限循环消耗模型资源。

渲染器方面，LibreOffice 可以作为低成本的初始检查工具，但最终 PowerPoint 兼容性仍应使用实际目标应用进行抽样验证。

## **10. 典型业务案例生成效果验证**

为了避免本报告完全停留在方案设计和其他模型的自述层面，本席实际进行了一次有限的工程冒烟测试。

### **10.1 本次已执行的测试**

测试案例：**400 电话坐席 AI 标签推荐方案**。

使用模拟材料与模拟数据，生成三页中文 PPT：

|页面|测试目的|
|---|---|
|第 1 页：项目目标及约束|原生中文文本与已有页面局部修改|
|第 2 页：候选方案数据比较|原生数据图表及内嵌工作簿|
|第 3 页：试点实施计划|原生表格及中文信息表达|

实际使用环境：

- python-pptx 1.0.2。
    
- LibreOffice headless。
    
- Noto Sans CJK SC 中文字体。
    
- 当前研究容器。
    
- Python 程序直接构建，未调用外部 PPT 生成模型。
    

### **10.2 实测结果**

|检查项|实际观察结果|
|---|---|
|PPTX 创建|成功|
|生成页面数|3 页|
|原生 Chart 对象|1 个|
|内嵌 Excel 工作簿|1 个|
|原生 Table 对象|1 个|
|重新读取 PPTX|成功|
|修改第一页文本|成功|
|第二、三页 XML 字节级比较|一致|
|整个 PPTX 内发生变化的既有部件|仅 `slide1.xml`|
|LibreOffice 渲染|3 页全部成功|
|中文文字显示|可正常阅读|
|本地构建加文本修改耗时|约 0.034 秒，不包括模型和渲染|

从实际渲染预览看，三页没有观察到明显的文本截断或元素重叠，但第一页信息表达较简单，图表与表格仍具有默认 Office 风格，**没有达到足以证明咨询级设计能力的程度**。

这个结果非常重要：它证明了基础原生对象生成和简单局部修改并不是本项目最困难的技术问题。

真正需要建设或复用的，是专业叙事、信息设计、视觉设计与生成质量控制能力。

但必须明确，本次测试没有运行 PPT Master、Presenton 或目标 DSH 模型，也没有使用真实企业模板、SmartArt 或动画。

因此，它只能作为基础技术可行性验证，不能替代完整候选对比实验。[S-15]

### **10.3 正式业务验证集**

建议用五个与你计划建设的通用能力直接对应的场景，而不是仅测试一种咨询报告。

|测试案例|页面数建议|重点能力|
|---|---|---|
|AI 应用研究报告|10–12|Storyline、证据引用、方案取舍|
|业务解决方案|8–12|架构图、流程、Roadmap|
|BI 数据分析报告|6–10|原生图表、数据准确性|
|软件功能介绍|5–8|页面截图、注释、功能说明|
|AI Harness 团队培训|8–12|原则讲解、示例、视觉表达|

先用其中一个案例完成 PPT Master、Presenton 和原生组件路线的对照测试，再用其余案例验证获胜路线的通用性。

### **10.4 建议验收标准**

|指标|MVP 建议门槛|
|---|---|
|PowerPoint 正常打开|100%|
|关键业务数字正确|100%|
|必需正文原生可编辑|100%|
|要求数据编辑的图表具备数据绑定|100%|
|明显截断、遮挡等严重视觉缺陷|0|
|未指定修改页面的非预期变化|0|
|人工视觉质量评价|平均至少 4/5|
|后编辑总耗时|相比人工从零制作明显下降|
|自动修正收敛率|持续记录并建立基线|

视觉评分应由专业用户盲评，而非单独由生成模型自评。

上述为建议性验收门槛，尚未经实际业务团队确认。

## **11. MVP 实施路线**

我建议将建设分为三个阶段，第一阶段的重点不是做出所有能力，而是尽快确认现有社区能力能否直接解决大部分问题。

|阶段|工作内容|通过条件|
|---|---|---|
|Phase 0：技术验证|运行 PPT Master、Presenton、现有 DSH 封装；验证中文、原生图表与模板|找到可用主引擎|
|Phase 1：MVP|自主 Skill、默认 Style、基础资产、Storyline 确认、生成和 QA|五类场景基本可用|
|Phase 2：增强|参考资产提取、原生编辑、增量修订、更多组件|多场景稳定复用|
|Phase 3：长期能力|多品牌、动态引擎路由、自动资产沉淀、高级图表|专业生产系统|

### **MVP 功能优先级**

|优先级|功能|建议|
|---|---|---|
|P0|Storyline + 页面规划|自建|
|P0|专业设计方法论|自建|
|P0|原生 PPTX 生成|复用|
|P0|基础图表、表格、流程图|优先复用|
|P0|生成后预览与 QA|复用并补充|
|P0|一种专业默认设计风格|自主沉淀|
|P1|参考已有 PPT 风格|优先利用现有引擎|
|P1|企业母版及模板复用|优先利用现有引擎|
|P1|已有 PPTX 局部编辑|先开放已验证子集|
|P2|多引擎自动路由|暂缓|
|P2|完整模板市场|暂缓|
|P2|多 Agent 协作|暂缓|
|P2|自研 PPT 编辑器|不建设|

如果已有底座天然支持某项 P1 功能，可以在通过测试后直接开放，无需为了遵循阶段划分而人为删除。

## **12. 判官独立补充与证伪条件**

以下是本席基于独立检索、实际工程测试、跨材料关联及反例推演形成的原创增量，不只是复述其他席位结论。

### **12.1 原创补充一：控制层自主，生成层可替换**

多份首答材料倾向于选择 python-pptx 或 PptxGenJS 后开始建设自己的生成系统。

我的修正是：**先建设 Presentation Expert Control Plane，再选择 Generation Engine。**

真正应该自主掌握的是：

|自主控制层|外部可替换执行层|
|---|---|
|用户意图及业务上下文|PPTX 文件生成|
|Storyline 与表达方法|SVG 编译|
|设计标准|HTML 布局计算|
|资产组织|原生对象构建|
|质量规则|文件渲染|
|修订策略|具体编辑执行|

这样，即使未来社区出现更优秀的生成引擎，也只需要替换 Adapter，而不必废弃整个专业能力体系。

**证伪条件：**如果现有引擎高度耦合其自身 Agent、不能接受外部页面计划，且适配成本高于自主实现，则应收缩复用范围，只复用其编译器或具体组件。

### **12.2 原创补充二：页面级混合生成，而非 Deck 级单一模式**

整套 PPT 并不需要每页使用相同生成技术。

例如，同一份 10 页咨询报告：

|页面|最适合的生成方式|
|---|---|
|封面|固定模板|
|Executive Summary|组件组合|
|市场趋势|原生数据图表|
|业务架构|SVG 自由设计|
|方案对比|原生表格|
|业务流程|参考驱动设计|
|Roadmap|参数化组件|
|结尾|固定模板|

整个 Deck 共享统一设计语言，但允许不同页面采用不同的生产路径。

这比强制所有内容使用固定模板或自由 SVG 更符合实际业务表达需求。

**证伪条件：**如果多模式页面组合导致明显的字体、母版和视觉一致性问题，或者带来过大的渲染与维护成本，则退回单引擎、有限页面模式。

### **12.3 原创补充三：可编辑性不是二元属性**

建议将 Editable PPTX 拆成以下层级，而不是简单使用 Yes / No。

|等级|能力|
|---|---|
|L0|整页图片，不可元素级编辑|
|L1|正文可编辑，部分视觉元素图片化|
|L2|文本、形状、流程图可编辑|
|L3|原生图表、表格及底层数据可编辑|
|L4|母版、主题、占位符和已有文件结构可维护|

对专业数据分析和业务咨询场景，至少应追求 L2，并对需要更新数据的页面达到 L3。

对企业模板及长期维护场景，还需要特定的 L4 能力。

**证伪条件：**若实际用户主要消费 PDF 或一次性交付材料，不进行数据或结构编辑，则可以针对该类任务降低编辑性要求，以获得更高视觉自由度。

但这不是当前通用能力的默认选择。

### **12.4 原创补充四：优秀设计资产比模板数量更重要**

固定模板的主要价值并不是漂亮，而是把专业设计师已经完成的判断沉淀下来，降低 AI 每次重新决策的成本。

因此，可以逐步建立一个 **Slide Pattern Library**，每个 Pattern 同时保存：

|内容|用途|
|---|---|
|页面适用目的|告诉 AI 什么时候使用|
|示例页面|提供视觉参照|
|信息结构|告诉 AI 需要什么输入|
|内容容量|限制页面过度拥挤|
|参数化构建方式|提供稳定执行|
|失败反例|告诉 AI 应避免什么|
|来源与许可|保证可持续复用|

这种资产比仅保存漂亮的 PPT 截图更有价值，因为 AI 不仅知道“长什么样”，还知道“为什么这样设计、何时使用”。

**证伪条件：**若目标模型在无参考条件下长期稳定地产出同等质量且成本更低，则降低结构化资产建设优先级。

### **12.5 原创补充五：原生编辑必须具有 Preservation Contract**

当用户要求修改已有 PPT 时，系统应声明这次修改允许改变什么、不允许改变什么。

|内容|默认策略|
|---|---|
|目标文本|允许修改|
|指定数据图表|允许修改数据及必要视觉元素|
|非目标页面|保持不变|
|母版与主题|默认保持|
|动画、备注、嵌入对象|默认保留|
|未支持的复杂对象|明确提示，不静默降级|

本次实际实验已经证明，在简单文件中，局部文本修改可以做到其他既有部件不变。

但真实企业 PPT 的复杂对象和共享资源仍需专项测试。

**证伪条件：**如果某引擎无法稳定保持未修改内容，则不能将它作为 Native Edit 后端，只能作为重新生成或重新设计工具使用。

## **13. 承重脆弱事实、未知条件及审计降级**

### **13.1 仍影响技术选型的未知条件**

|未知项|决策影响|
|---|---|
|目标 Harness 实际使用模型|决定 SVG 自由设计是否可靠|
|Python、Node、浏览器运行条件|决定部署与引擎组合|
|已有 PPTX 资产数量与授权|决定参考驱动优先级|
|真实企业模板复杂度|决定原生编辑后端|
|商业 API 数据安全与预算|决定外部服务是否可用|
|目标业务视觉质量阈值|决定 QA 及人工评审机制|
|中文字体与 Office 版本|决定渲染兼容性|
|实际生成时延与 Token 成本|决定自由设计模式使用频率|

不建议在上述条件尚未明确时，预先承诺所有已有 PPTX 均能无损编辑。

### **13.2 审计与实况降级**

|审计环节|最终状态|
|---|---|
|两部分案卷|已完整纳入|
|首轮 Gemini|无有效研究结果|
|GLM 交叉质询|缺席，未取得正文|
|原核验账本|[V-1] 至 [V-11] 可见|
|原账本结构校验异常|保留；不能假设所有被拒收项均已核验|
|DeepSeek 实时检索|有正文，原生来源回执未知|
|本席独立检索|已完成关键技术事实核查|
|新媒体反馈|未取得有效答复|
|完整候选统一对照|尚未执行|
|基础工程冒烟测试|已执行|
|外部独立终审|未取得|

需要强调，Grok、Kimi、Gemini 多个席位可能引用了相同的 GitHub 项目文档。即使三个模型都给出同一个主张，也不等于获得三个独立证据。

本报告属于综合成案与独立补充研究，不宣称已通过另一独立审计席位的最终裁决。

### **13.3 许可证与复用风险**

|项目|当前处置|
|---|---|
|PPT Master|MIT 主体代码可进入复用评估；检查可选依赖与资产许可|
|Presenton|Apache-2.0 核心代码可进入复用评估|
|dom-to-pptx|MIT，可进入复用评估|
|Anthropic PPTX Skill|专有许可，作为工作流研究参考|
|MiniMax、OneWave、jwynia 等 Skill|未完成许可证及代码审计，不直接纳入生产|
|企业历史 PPT|需明确内容、模板及品牌资产授权|

特别是 PPT Master 的官方 README 提醒，其可选 PDF 转换依赖涉及不同于主体 MIT 的许可证。因此不能只检查仓库首页的主许可证。E18

## **14. 来源清单**

以下日期分别表示来源明确的发表日期或本席访问日期。项目功能文档属于一手能力声明，不自动等同于独立测试结果。

### **evidence-E1**

[E1] PPT Master Technical Design，官方技术文档，访问于 2026-12-15。  
[https://github.com/hugohe3/ppt-master/blob/main/docs/technical-design.md](https://github.com/hugohe3/ppt-master/blob/main/docs/technical-design.md?utm_source=chatgpt.com)

### **evidence-E2**

[E2] PPT Master Templates Guide，官方模板指南，访问于 2026-12-15。  
[https://github.com/hugohe3/ppt-master/blob/main/docs/templates-guide.md](https://github.com/hugohe3/ppt-master/blob/main/docs/templates-guide.md?utm_source=chatgpt.com)

### **evidence-E3**

[E3] PPT Master FAQ，原生数据图表与表格导出机制，访问于 2026-12-15。  
[https://github.com/hugohe3/ppt-master/blob/main/docs/faq.md](https://github.com/hugohe3/ppt-master/blob/main/docs/faq.md?utm_source=chatgpt.com)

### **evidence-E4**

[E4] Presenton 官方仓库，HTML/Tailwind CSS 模板及 PPTX 导出，访问于 2026-12-15。  
[https://github.com/presenton/presenton](https://github.com/presenton/presenton?utm_source=chatgpt.com)  
[https://presenton.ai/about](https://presenton.ai/about?utm_source=chatgpt.com)

### **evidence-E5**

[E5] dom-to-pptx 官方仓库，DOM 转换、模板继承及 SVG 编辑限制，访问于 2026-12-15。  
[https://github.com/atharva9167j/dom-to-pptx](https://github.com/atharva9167j/dom-to-pptx?utm_source=chatgpt.com)  
[https://github.com/atharva9167j/dom-to-pptx/blob/master/USAGE.md](https://github.com/atharva9167j/dom-to-pptx/blob/master/USAGE.md?utm_source=chatgpt.com)

### **evidence-E6**

[E6] PptxGenJS 官方维护者关于现有模板导入的说明，2025-05-24；访问于 2026-12-15。  
[https://github.com/gitbrent/PptxGenJS/discussions/1393](https://github.com/gitbrent/PptxGenJS/discussions/1393?utm_source=chatgpt.com)

### **evidence-E7**

[E7] python-pptx 官方 PyPI 发布记录，1.0.2 发布于 2024-08-07；访问于 2026-12-15。  
[https://pypi.org/project/python-pptx/](https://pypi.org/project/python-pptx/?utm_source=chatgpt.com)

### **evidence-E8**

[E8] office-kit/pptx 官方仓库及技术文档，访问于 2026-12-15。  
[https://github.com/office-kit/pptx](https://github.com/office-kit/pptx?utm_source=chatgpt.com)  
[https://office-kit.github.io/pptx/](https://office-kit.github.io/pptx/?utm_source=chatgpt.com)

### **evidence-E9**

[E9] Anthropic PPTX Skill 及使用许可，访问于 2026-12-15。  
[https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md](https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md?utm_source=chatgpt.com)  
[https://github.com/anthropics/skills/blob/main/skills/pptx/LICENSE.txt](https://github.com/anthropics/skills/blob/main/skills/pptx/LICENSE.txt?utm_source=chatgpt.com)

### **evidence-E10**

[E10] DSH 社区 PPT Master 封装项目，访问于 2026-12-15。社区项目声明，未进行完整代码安全审计。  
[https://github.com/pn1024/dsh-ppt-master](https://github.com/pn1024/dsh-ppt-master?utm_source=chatgpt.com)  
[https://github.com/per1x/dsh-plugin-ppt-master](https://github.com/per1x/dsh-plugin-ppt-master?utm_source=chatgpt.com)  
[https://findharness.com/plugins/dashan-0079-dsh-ppt-master](https://findharness.com/plugins/dashan-0079-dsh-ppt-master?utm_source=chatgpt.com)

### **evidence-E11**

[E11] DeepSeek Harness 官方插件市场机制，访问于 2026-12-15。  
[https://github.com/deepseek-ai/deepseek-harness/blob/master/docs/user/guide/plugin-market.md](https://github.com/deepseek-ai/deepseek-harness/blob/master/docs/user/guide/plugin-market.md?utm_source=chatgpt.com)

### **evidence-E12**

[E12] DeepPresenter: Environment-Grounded Reflection for Agentic Presentation Generation，2026 年 2 月公开论文；访问于 2026-12-15。  
[https://arxiv.org/abs/2602.22839](https://arxiv.org/abs/2602.22839?utm_source=chatgpt.com)  
[https://github.com/icip-cas/PPTAgent](https://github.com/icip-cas/PPTAgent?utm_source=chatgpt.com)

### **evidence-E13**

[E13] Gamma 官方帮助中心，PPTX 导出及视觉保真限制，访问于 2026-12-15。  
[https://help.gamma.app/en/articles/8022861-what-s-the-easiest-way-to-export-my-gamma](https://help.gamma.app/en/articles/8022861-what-s-the-easiest-way-to-export-my-gamma?utm_source=chatgpt.com)  
[https://help.gamma.app/en/articles/15939201-why-doesn-t-my-exported-pdf-or-powerpoint-match-what-i-see-in-gamma](https://help.gamma.app/en/articles/15939201-why-doesn-t-my-exported-pdf-or-powerpoint-match-what-i-see-in-gamma?utm_source=chatgpt.com)

### **evidence-E14**

[E14] Microsoft Copilot PowerPoint 原生工作流及企业品牌模板文档，访问于 2026-12-15。  
[https://support.microsoft.com/en-us/powerpoint/frequently-asked-questions-about-copilot-in-powerpoint](https://support.microsoft.com/en-us/powerpoint/frequently-asked-questions-about-copilot-in-powerpoint?utm_source=chatgpt.com)  
[https://support.microsoft.com/en-us/powerpoint/copilot/keep-your-presentation-on-brand-with-copilot](https://support.microsoft.com/en-us/powerpoint/copilot/keep-your-presentation-on-brand-with-copilot?utm_source=chatgpt.com)

### **evidence-E15**

[E15] Plus AI Agent for Presentations，厂商功能说明，访问于 2026-12-15。  
[https://plusai.com/features/ai-agent-for-presentations](https://plusai.com/features/ai-agent-for-presentations?utm_source=chatgpt.com)

### **evidence-E16**

[E16] Beautiful.ai Editable PowerPoint Export，厂商导出说明，访问于 2026-12-15。  
[https://support.beautiful.ai/hc/en-us/articles/360035562031-How-do-I-export-as-an-editable-PowerPoint](https://support.beautiful.ai/hc/en-us/articles/360035562031-How-do-I-export-as-an-editable-PowerPoint?utm_source=chatgpt.com)

### **evidence-E17**

[E17] Aspose.Slides 官方 Python 技术文档，访问于 2026-12-15。  
[https://docs.aspose.com/slides/python-net/](https://docs.aspose.com/slides/python-net/?utm_source=chatgpt.com)  
[https://docs.aspose.com/slides/python-net/create-chart/](https://docs.aspose.com/slides/python-net/create-chart/?utm_source=chatgpt.com)

### **evidence-E18**

[E18] PPT Master 官方 README 与依赖许可说明，访问于 2026-12-15。  
[https://github.com/hugohe3/ppt-master/blob/main/README.md](https://github.com/hugohe3/ppt-master/blob/main/README.md?utm_source=chatgpt.com)

### **evidence-E19**

[E19] awesome-ai-ppt 社区项目索引，访问于 2026-12-15。用于项目发现，不作为项目质量排名证据。  
[https://github.com/ningzimu/awesome-ai-ppt](https://github.com/ningzimu/awesome-ai-ppt?utm_source=chatgpt.com)

## **15. 最终 MVP 建议**

回到你的实际建设目标，我建议将这次研究进一步压缩成一个非常明确的建设方案。

**一个 Skill、一个 Plugin、一个设计资产库、一个经过验证的生成引擎、一套 QA 闭环。**

```
Presentation Expert
│
├── Skill
│   ├── Storyline
│   ├── Information Design
│   ├── Visual Design
│   └── Review
│
├── Plugin
│   ├── Inspect
│   ├── Generate
│   ├── Render
│   ├── Validate
│   └── Edit
│
├── Design Assets
│   ├── Brands
│   ├── Styles
│   ├── Layouts
│   ├── Components
│   └── References
│
└── Engine
    └── PPT Master（首选验证）
```

第一期真正值得投入精力的地方：

|建设内容|推荐投入|
|---|---|
|PPT Master 底层生成能力|优先复用，不重复造轮子|
|DSH Plugin 封装|优先测试社区已有实现|
|专业咨询与信息设计方法论|重点自建|
|默认视觉风格与高质量参考资产|重点沉淀|
|Storyline 与页面规划工作流|自主控制|
|原生 PPTX 质量与可编辑性验证|重点建设|
|多 Agent、多引擎与完整编辑器|暂不投入|

如果现在就开始执行，建议首先做三件事：

1. **在 DSH 中实际运行 PPT Master**，用同一份业务材料验证自由生成、模板生成及已有文件编辑。
    
2. **建立自己的 Professional Presentation Skill**，补足专业叙事、信息设计、咨询表达与质量标准，而不是重复实现 PPTX 编译。
    
3. **沉淀第一套高质量 Minimal Consulting 设计资产**，用真实工作中的优质页面不断完善 Pattern、Component 和 Reference Library。
    

我认为这才是当前投入产出比最高的建设路线。

**长期竞争力不在于拥有一个自动画 PPT 的 Plugin，而在于拥有一套能够持续积累专业表达经验、设计知识和业务资产，并且可以随底层 AI 模型及生成技术进步而不断升级的 Presentation Expert。**