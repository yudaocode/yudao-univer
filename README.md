<div align="center">

# yudao-univer

**基于开源 [Univer 1.6.3](https://github.com/dream-num/univer) 构建的企业级全栈办公与复杂报表开源增强套件（Excel · Word · Slides · Bases · Boards · PDF）**

*补齐 **Univer 开源生态** 六大办公产品矩阵、纯前端多格式双向读写、工作树可视化审阅与实时多人协同 · 深度拓展 **中国式复杂报表 / 物理毫米套打 / 结构化合同公文 / 多维项目管理 / 自动化汇报演示 / 架构白板** 场景*

[![License](https://img.shields.io/badge/License-Apache%202.0-2563eb.svg)](./LICENSE)
[![Version](https://img.shields.io/badge/Version-1.6.304-059669.svg)](./package.json)
[![Univer](https://img.shields.io/badge/Univer-1.6.3-274fee.svg)](https://github.com/dream-num/univer)
[![Packages](https://img.shields.io/badge/NPM%20Packages-13-7c3aed.svg)](./packages)
[![E2E](https://img.shields.io/badge/Playwright-57%20E2E%20Cases%20Verified-16a34a.svg)](./e2e)

</div>

---

## 项目背景与简介：为什么构建 `yudao-univer`？

`yudao-univer` 是 **[ruoyi-vue-pro](https://github.com/YunaiV/ruoyi-vue-pro)**（芋道 Spring Boot 快速开发平台）与 **[yudao-cloud](https://github.com/YunaiV/yudao-cloud)**（芋道 Spring Cloud 微服务平台）中 **`yudao-module-report` 企业报表与数字化办公模块** 的核心前端设计器与渲染引擎底座，在 **[yudao-ui-admin-vue3](https://github.com/yudaocode/yudao-ui-admin-vue3)** 与 **[yudao-ui-admin-vben](https://github.com/yudaocode/yudao-ui-admin-vben)**（覆盖 Element Plus / Ant Design Vue / Antdv-Next / Naive UI / TDesign 全端）中开箱承载 **Excel 复杂报表、Word 结构化合同公文、Slides 自动化汇报演示、Bases 多维项目协同表、Boards 架构共创白板、PDF 物理毫米票据套打** 六大文档形态的在线可视化设计、数据集绑定、动态预览、在线填报、矢量打印与多格式双向导入导出，同时作为零业务耦合的独立 Apache-2.0 组件包向社区开放，任何前端项目均可独立引入使用。

在企业数字化、协同办公与报表中心（ERP、财务核算、供应链、政务 OA、电子合同、医疗电子病历、项目排期、研发架构建模、仓储物流面单）建设中，研发团队往往同时需要 **电子表格、分页文档、演示文稿、多维数据表、无限白板与版式签批** 六类能力：

- **散装拼凑多套异构开源库的痛点**：若表格、合同（如 `canvas-editor`）、套打（如 `pdfme`）、幻灯片、多维表与白板分别采用六套异构 DOM/Canvas 库拼装，不仅工具栏交互割裂、快捷键与 `Ctrl+Z` 撤销栈互相冲突，在跨多套后台 UI 框架接入时，还需要把「数据集字段树、系统字典、属性检查器、脏状态保存令牌、工作树审阅与前后端导入导出分流」重复开发维护多遍。
- **单一通用开源底座的场景缺口**：[Univer](https://github.com/dream-num/univer) 官方开源版提供了极其优秀的微内核（并在 `UniverInstanceType` 中原生预留了 `DOC / SHEET / SLIDE / BASE / BOARD / PDF` 单元枚举）、公式引擎与渲染底座，但开源仓库尚未涵盖 **Bases 多维表格、Boards 无限白板、PDF 票据套打及适配 `1.6.x` 的 Slides 幻灯片**，同时在 **纯前端 `.xlsx / .docx / .pptx / .pdf` 原生双向读写、数据透视表/扩展图表/迷你图/浮动形状往返、文档富块与内嵌计算表、中国式父子格交叉报表、合同修订留痕与红头骑缝章** 等企业刚需上仍有大量留白。

为此，`yudao-univer` 站在 Univer 开源微内核肩膀上，严格遵循 `@univerjs/design` 原生极简视觉规范，采用 **100% Clean-Room 独立研发（Apache-2.0 开源协议，纯宽松协议依赖、零 GPL 传染依赖）**，一次性补齐并贯通 **六大核心办公引擎 + 跨端协同审阅底座**：

1. **① Excel 的深度优化（`@yudaocode/univer-sheets` · 标准 `.xlsx / .xlsb / .ods / .xls / .docx / .pdf`）**：补齐开源版满血 `.xlsx` 原生双向往返（含 **纯前端 `.xlsx` 口令加密与验密解密**、**纯 TS BIFF12 `.xlsb` 二进制工作簿与 OpenDocument `.ods` 双向无损读写**、**`xl/chartsheets` 独立图表工作表（Chart Sheet）**、**交互式切片器（`FSheetSlicer`）与日期时间轴（`FSheetTimeline`，含零参构建器与序列日历边界）双向保存**、**`xl/pivotTables` 原生数据透视表（支持占比/累计/排名/环比差 8 类值显示方式与计算项、`FGenericPivotTable`）及 73+ 方法联动透视图（`FSheetPivotChart` 多层级钻取折叠、画布字段浮层控制与切片器/时间轴直连）**、**48 类二维/三维图表与 28 类类型化 `*ChartBuilder` 构建器、对数坐标轴（`<c:logBase>`）、多级层级分类轴、`<c:trendline>` 趋势线与 `<c:errBars>` 误差线**、**`<x14:sparklineGroups>` 迷你图**、**行列 `outlineLevel` 大纲分级折叠条**、**`<xdr:sp>` 公式驱动浮动形状、智能连接线与浮动图片批注线程（`FOverGridImage`）**、**`FRange.getScreenshot` 区域矢量截图**、按工作表严格隔离的页面打印配置与可拖拽分页预览线）、**单/双变量模拟运算表与方案管理器**、**操作宏录制回放与 JS 脚本生成**、命名函数（`LAMBDA`）、动态溢出引用（`#`）、类 SQL **`=QUERY()`** 及标准 `FWorkbook / FWorksheet / FRange / FFormula` 原型混入；同时深度融合中国式复杂报表与 20 类行式填报。
2. **② PDF 的从零新增与深化（`@yudaocode/univer-pdfs` · 标准 `.pdf / .docx / .xlsx / .pptx`）**：基于 `UNIVER_PDF` 构建完整版式单元，涵盖 **64+ 套 `univer*` 表格主题预设（`getPdfTableThemePresets`）与 12 类有序/无序列表预设（`PdfListPresetId`）**、**双版本 PDF 文本与版式差异比对弹窗（`PdfCompareModal`）**、**纯前端 `.pdf -> 可编辑 .docx / .xlsx / .pptx / .csv` 全套转换器**、**ISO 32000 PDF Portfolio 文件包（`/Collection`）构建与提取**、**PDF/X-1a 印前预检（低 DPI/极细线/出血安全距）与 `/TrimBox` `/BleedBox` CMYK 套准线输出**、**智能识别下划线与方框自动生成可填表单域（`AutoDetectPdfFormFieldsCommand`）**、**二进制级主动脚本与元数据脱敏（`sanitizePdfBytes`）**、**PDF/UA 无障碍阅读顺序树（`/StructTreeRoot`）检查与自动修复**、**按页码区间拆分提取与画布 8 手柄拖拽裁切框**、**8 款标准审批动态图章库与五态批注回复线程**、**多级 `/Outlines` 书签树与 `/OCProperties` 图层面板**、**128-bit 口令加密/解密与权限控制**、`AcroForm` + `XFDF/FDF` 双向往返；全面融合 **[pdfme](https://github.com/pdfme/pdfme)** 物理毫米（`mm`）套打、13 类工业条码与 SHA-256 电子签章核验。
3. **③ Word 的结构化与富块优化（`@yudaocode/univer-docs` · 标准 `.docx / .odt / .doc / .rtf / .md` 引擎）**：*(注：包名沿用上游 `@univerjs/docs` 命名体系，实质为完整的 **A4 分页 Word 文档与 `.docx` 引擎**)* 通过标准 `FDocument / FDocumentParagraph / FDocumentTextRange` 原型混入统一暴露完整门面，新增 **带精确行列号 `SourceMap` 的双向 Markdown 文档即代码增量编译器（`compileDocMarkdown / compileDocMarkdownUpdate / readDocMarkdown`）**、**`RichTextBuilder.latex()` 行内数学公式构建器与文档插图批注线程（`FDocumentImage`）**、**纯前端 `.docx` 敏捷口令加密与验密解密（MS-OFFCRYPTO Agile Encryption）**、**OpenDocument `.odt` 双向无损读写（`exportDocToOdtBytes / importOdtBytes`）**、**页面边框与装订线（`<w:pgBorders>` / `<w:pgMar w:gutter>`）、小数点/竖线制表位（`decimal / bar`）及 SHA-512 内容摘要数字印鉴**、**跨表格与跨工作簿实时行内数据公式（`FDocumentFormula`）**、**12 类国际与国标引文参考文献（`GB/T 7714 / APA / IEEE / MLA / Chicago / Harvard / Vancouver / AMA / Turabian / ISO 690 / CSE / Bluebook` 与 `<b:Sources>` 往返）及法规判例引证表（`Table of Authorities`）**、**拼音分组多页术语索引（`XE / INDEX`）**、**多审阅人合同副本修订合并引擎（`combineReviewedDocuments`）**、**双击交互 `SmartArt` 节点树编辑器**、**正文页边行号尺（`<w:lnNumType>`）**、**自动编号题注、图表目录与交叉引用（`SEQ / REF`）**、**多栏分栏 `FDocumentColumn`、多级列表 `FDocumentList` 与 45+ 方法 `FDocumentTable`**、**画布提示块 / 引用块 / 10 语言语法高亮代码块**、**26 种原生 `word/charts/chart*.xml` 图表双向往返**、**可计算内嵌迷你表格**、**底端实时脚注/尾注栏**，以及 **17 类 `<w:sdt>` 结构化控件与跨页矢量骑缝章**。
4. **④ Bases 多维关系表格的新增（`@yudaocode/univer-bases` · `.xlsx / .csv / .pdf`）**：基于原生 `UNIVER_BASE` 从零构建多表关系型数据库工作台，支持 **30+ 种字段类型与标准枚举**（新增 `Progress` 进度条、`Group` 用户组、`RecordLink`、`Numbering`、`RecordId`、`CreatedAt / UpdatedAt / UpdatedBy`、`{ text, url }` 超链接，含双向对称关联 `link`、关联查找 `lookup`、多维汇总 `rollup`、计数 `count` 与支持 **`Table[[#This Row],[Field]]` / `Table[Field]` 结构化引用** 的公式引擎），内置 **表格、看板、日历、画廊、带前置依赖连线的甘特图、时间轴、支持条件显隐规则（`visibleWhen`）的表单视图、父子缩进折叠的层级列表视图，以及支持「表格 / 图表 / 图表+表格」三态切换的交叉透视视图（`Pivot View`）**（共 **9 大表视图**），搭配 **12 列自由网格数据仪表盘 2.0（支持交互式全局筛选器 `tableFilter` 跨卡片联动、透视图、公式指标卡与富文本卡）**、**记录级锚定评论回复线程**、**口令/域名/有效期受控只读分享包（`createBaseSharedViewLink`）**、**多页中文矢量 `.pdf` 与分页打印导出**、**可视化多步自动化工作流（含沙箱派生转换步骤 `evaluateTransform`）**、**单/双向/多源跨库同步**、**行级读范围脱敏**，以及完整的 `FBase / FBaseTable / FBaseUI`（`univerAPI.getBaseUI()`）与 12 项可取消 `BeforeBase* / Base*` 事件体系。
5. **⑤ Slides 演示文稿的新增（`@yudaocode/univer-slides` · 标准 `.pptx / .pdf / .png`）**：基于原生 `UNIVER_SLIDE` 构建适配 `1.6.x` 的 `16:9 / 4:3 / A4` 幻灯片设计与放映引擎，内置 **纯前端 `.pptx` 敏捷口令加密与解密**、**`FSlideTableBuilder` 流式表格构建器与 48 方法 `FSlideTable`（区域合并/底色/边框/文本样式）**、**OOXML OfficeArt URN 智能图示引擎（`insertSmartArt`）与可交互节点树升降级大纲窗格**、**多图元编组与等比缩放解组（`FGroup` 与 `<p:grpSp>` 双向往返）**、**全稿跨页查找替换栏（`Ctrl+F`）及拼写与术语一致性检查器**、**五种二维平面布尔运算合并形状（`union / intersect / subtract / fragment / combine`）**、**路径弯曲艺术字（`<a:prstTxWarp>`）**、**自定义运动路径动画（`<p:animMotion>`）与交互对象点击触发器**、**音视频起止剪裁、淡入淡出与媒体书签（`<p14:media>`）**、**页面与元素锚定评论线程**、**无障碍阅读顺序与替代文本检查器**、**细粒度权限（`FPresentationPermission`）**、**跨页平滑变形（Morph）60fps 插值过渡**、**可视化母版版式编辑**、**25 种矢量图表与 `FSlideChartBuilder`**、**`${}`/`#{}` 数据集超行自动克隆续页**，以及讲义备注多版式打印（`printSlidesAsync`）与双窗全屏演讲者提词视图。
6. **⑥ Boards 无限画布白板的新增（`@yudaocode/univer-boards` · `.svg / .pdf / .pptx / .png / .csv`）**：基于原生 `UNIVER_BOARD` 构建无限缩放平移协作白板，新增 **三次贝塞尔矢量钢笔拟合与锚点/切线手柄交互编辑引擎（`convertBrushModelToPenModel`、`corner / smooth / symmetric` 切柄锁定与画布实时拖拽）**、**横向/纵向多泳道容器（拖拽调宽/折叠显隐）与 `parentId + laneId` 任意层级嵌套容器联动平移**、**五大标准图元构建函数（`createBoardSwimlaneElement` 等）与 `BoardConnectorSite` 四向连接桩**、**UML 类图 / 时序图 / ER 实体关系图连线构建器与 128+ 项 `FBoard` 标准门面方法**、**零依赖纯 TS LaTeX 数学公式卡片与便签/图形行内 `$...$` 矢量渲染**、**4 套静态矢量资源模具库（`#resource=` 云架构/BPMN 流程/UI 线框/状态徽章）与 5 套整板场景模板**、**高清多倍率（`1x~4x`）多格式打印与导出弹窗**、**画框演讲者备注、遮幕逐步揭示（`concealed`）与主讲人聚光灯移交（`handoffSpotlight`）**、**激光笔自动消隐轨迹与分组讨论画框（Breakout Frame）权限绑定**、**私密头脑风暴揭晓**、**配额投票会话与排行榜**、**多页 `.pdf / .pptx` 拆页自动平铺上墙**、**全类型画布图表（`FBoardChartBuilder` / `FBoardChart`）**，以及 **5 类 Mermaid 代码与原生图元双向互转引擎**。

### 五大核心工程设计
- **双模按需开关（`features`）**：默认关闭增强开关时即 **100% 纯净通用办公编辑器**；按需开启 `features` 即刻切换为 **企业级报表 / 合同 / 套打 / 经营汇报设计器工作台**。
- **前后端双通道按次可选导入导出（`target: 'browser' | 'server'`）**：每次导入导出均支持按操作自由选择 **浏览器纯前端处理**（内置零依赖纯 TS `.xlsx / .docx / .pptx / .pdf / .svg / .csv` 编解码器，离线可用）或 **服务端处理**（无缝委托后端 Spring Boot），内置导出保真预检与 `*IoTargetError` 零静默降级保护。
- **快照绑定的单调保存令牌（`getSnapshotWithSaveToken` & `markSaved`）**：六端句柄统一内置不透明版本化保存令牌，防止异步持久化飞行期间用户二次编辑被旧请求误标为干净状态，并在跨实例误传令牌时主动抛出 `FOREIGN_SAVE_TOKEN`。
- **首屏零负担按需分包、双向数据绑定、六端版本历史、工作树审阅与多人协同（`@yudaocode/univer-runtime-bundle`）**：提供统一的 `mountDesigner({ type: 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards' })`、**12 路自包含 CDN 浏览器分发入口（含 W3C `sha384` SRI 清单校验）**、**`renderHtmlView` + `window.univerBinding` 声明式多单元双向 HTML 数据绑定引擎**、**`FCollaboration` 协同门面与跨六端通用版本历史抽屉（`mountVersionHistoryDrawer` / `prepareUnitComparison`）**、**七类 `FEmbedHostSurface` 交互式跨端嵌入画块**、**六端确定性矢量截图与墨迹/连线智能巡检**、**多单元原子三路合并工作树审阅（`Worktree`）**、**FIFO 独占租约池 `acquireLease`**、**7 套主题与 19 种语言映射**，以及 **标准 WebSocket / `BroadcastChannel` 实时多人协同状态栏**。
- **单元测试 + Playwright 真实浏览器 E2E 双重保障**：内置 **112 套 Vitest 单元与契约测试** 及 **22 套共 57 项真实 Chrome 端到端回归测试**（`pnpm test:e2e`），持续守护迭代稳定性。

---

## Monorepo 子包矩阵与版本号约定

> **版本号规则**：采用标准三段式 SemVer `Major.Minor.(Patch×100 + 修订号)` 与上游版本对齐。当前 **`1.6.304`** 表示基于 **`@univerjs/*@1.6.3`** 官方开源底座构建的第四个正式修订版本（后续迭代依次为 `1.6.305`、`1.6.306`），全仓共 **13 个公开发布 npm 包**。

| 对应办公文档形态 | 核心内核包 (Model / Engine / IO SPI) | 可开关工作台 UI 包 (Ribbon / Sidebar / Canvas) | 统一挂载 `type` | 自包含 CDN `browser/` 入口 | 核心亮点概览 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **Excel 电子表格与复杂报表** | `@yudaocode/univer-sheets` | `@yudaocode/univer-sheets-ui` | `'excel'` | `sheets` / `sheets-workbench` | 28类图表构建器 + 切片器/时间轴/图表页 + `.xlsx`加密/`.xlsb`/`.ods` + 模拟运算/宏录制 |
| **PDF 票据套打、加密与签批** | `@yudaocode/univer-pdfs` | `@yudaocode/univer-pdfs-ui` | `'pdf'` | `pdf` / `pdf-workbench` | 64+表格主题/12类列表预设 + 版本比对 + 转`.docx/.xlsx/.pptx` + PDF/X印前 + 套打 |
| **Word 分页合同、富块与公文** | `@yudaocode/univer-docs` | `@yudaocode/univer-docs-ui` | `'word'` | `docs` / `docs-workbench` | `.docx`加密/`.odt` + 跨单元公式 + 12类引文/引证表/术语索引 + 修订合并 + `<w:sdt>` |
| **Bases 多维关系表与项目库** | `@yudaocode/univer-bases` | `@yudaocode/univer-bases-ui` | `'bases'` | `bases` / `bases-workbench` | 30+类字段 + 结构化行表公式 + 9大视图 + 12列联动仪表盘 + `FBaseUI` + 矢量打印/PDF |
| **Slides 幻灯片与动态汇报** | `@yudaocode/univer-slides` | `@yudaocode/univer-slides-ui` | `'slides'` | `slides` / `slides-workbench` | 表格构建器(48方法) + URN智能图示树 + 5种布尔合并 + `.pptx`加密 + Morph/母版 |
| **Boards 无限画布与架构建模** | `@yudaocode/univer-boards` | `@yudaocode/univer-boards-ui` | `'boards'` | `boards` / `boards-workbench` | 多泳道嵌套容器 + 128+项`FBoard`门面 + LaTeX公式 + 静态模具 + 私密风暴/投票 + Mermaid |
| **跨端协同、智能体与桥接包** | `@yudaocode/univer-runtime-bundle` | 聚合 6 大按需分包 + 12 路自包含 CDN 包 + 双向 HTML 绑定 + 六端历史/嵌入/审阅 | `mountDesigner` | `index.js`（`<15KB` 动态加载器） | `renderHtmlView` + `FCollaboration` + 七宿主面嵌入 + 多单元Worktree + 7主题19语言 |

---

## ① Excel 的深度优化（`@yudaocode/univer-sheets`）

### 1.1 能力补齐与横向对比（对比 `@univerjs/sheets` 基础底座 / 帆软 FineReport / UReport2）

| 能力维度 | `@univerjs/sheets` 通用开源底座 | 帆软 FineReport / UReport2 等报表方案 | `@yudaocode/univer-sheets` (`1.6.304`) |
| :--- | :--- | :--- | :--- |
| **现代电子表格与分级分组体验** | ✔ 提供公式、验证、条件格式、筛选、超级表等独立包 | ⚠ 偏传统报表设计，现代协同交互较重 | ✔ **一站式预装配官方插件 + `<row>/<col>` `outlineLevel` 原生 `.xlsx` 往返与外置分级折叠条 + 独立协作筛选视图 + 按色排序** |
| **`.xlsx / .ods / .xls / .docx / .pdf` 双向高保真** | ➖ 开源底座未内置文件编解码 | ⚠ 强依赖后端导出，前端无法离线独立运行 | ✔ **纯 TS `.xlsx` 原生双向往返（含口令加密解密、工作表级打印隔离、透视表、扩展图表、迷你图、形状连接线）+ OpenDocument `.ods` 双向读写 + 旧版 `.xls` + 矢量 `.pdf`** |
| **父子格嵌套、分桶重分组、并排子表与树形折叠** | ➖ 无报表模板展开机制 | ✔ 核心强项（左/上父格与分版报表） | ✔ **双语法（`${}`/`#{}`）纵横交叉扩展 + 左/上父格嵌套 + 自定义区间分桶重分组 + 分版并排子表（`zoneId`）+ 树形缩进折叠** |
| **分组小计、循环块、查询筛选栏与条件分页** | ➖ 无 | ✔ 经典财务/工资条/动态条件属性能力 | ✔ **交互式顶部 7 类查询筛选栏 + 主子嵌套 `LoopBlock` + 横向平铺分栏 + 可拖拽蓝虚线分页预览与强制换页** |
| **模拟运算表、方案管理、宏录制与 `=QUERY` 求值** | ➖ 仅通用 Excel 函数 | ✔ 内置 `SEQ / DBSUM` 与页级汇总 | ✔ **单/双变量模拟运算表（Data Table）+ 方案管理器与「方案摘要」表生成 + 操作宏录制回放与 JS 脚本生成 + 类 SQL `=QUERY()` + 50+ 报表函数与单变量求解** |
| **原生透视表/透视图、切片器/时间轴、图表页与迷你图** | ➖ 开源底座未内置 | ⚠ 有图表与透视，缺迷你图与现代切片器/时间轴 | ✔ **`xl/pivotTables` 双向读写（含 8 类值显示方式、计算项与 51 方法 `FPivotTable / FGenericPivotTable`）+ 交互式切片器 (`FSheetSlicer`) 与日期时间轴 (`FSheetTimeline`) + `<chartsheet>` 独立图表页 + 48 类图表与 28 类类型化 `*ChartBuilder` + `<x14:sparklineGroups>` 迷你图 + `FRange.getScreenshot` 矢量截图** |
| **20 类行式填报、异步判重、结构锁与套打** | ➖ 无填报回写与票据套打 | ✔ 企业填报核心场景 | ✔ **20 类填报控件 + 身份证/信用代码/车牌校验 + `onCheckUnique` 异步唯一性拦截 + 三态 Diff + 工作簿结构锁 + 4 种打印缩放与表尾置底** |

### 1.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**增强全开态：`@yudaocode/univer-sheets` 中国式复杂报表与填报工作台**（左侧双语法数据集树 + 画布斜线表头 / 分组合并 / 钻取角标 / 迷你图 / 二维码 / 联动图表 + 右侧纯净无 Emoji 属性检查器）

![yudao-univer Sheets 中国式复杂报表全开态](./assets/screenshots/08-sheets-enhanced.png)

<table>
  <tr>
    <td width="50%" align="center"><b>高阶特写 A：一键生成 2D 交叉数据透视表 &amp; 联动透视图</b></td>
    <td width="50%" align="center"><b>高阶特写 B：针式三联套打 + 4种打印缩放 + 表尾置底 + 防伪水印</b></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/09-sheets-pivot.png" alt="2D 交叉数据透视表实机截图" /></td>
    <td><img src="./assets/screenshots/10-sheets-print-modal.png" alt="Sheets 针式套打与防伪水印打印预览" /></td>
  </tr>
</table>

<details>
<summary>展开查看：对比关闭增强开关时的 <code>@univerjs/sheets</code> 纯净通用编辑基线</summary>
<br/>
<img src="./assets/screenshots/07-sheets-pure.png" alt="Univer Sheets 通用开源基线" />
</details>

---

## ② PDF 的从零新增与深化（`@yudaocode/univer-pdfs`）

### 2.1 能力补齐与横向对比（对比 Univer 开源底座 / `pdfme`）

| 能力维度 | Univer 官方开源底座 | `pdfme` (`@pdfme/ui` / `@pdfme/schemas`, MIT) | `@yudaocode/univer-pdfs` (`1.6.304`) |
| :--- | :--- | :--- | :--- |
| **书签树、图层树、版本比对、拆分裁切与查找替换** | ➖ 开源仓暂未包含 PDF 模块 | ⚠ 仅叠加图层，无法管理书签、比对、拆分与裁切 | ✔ **原生 `UNIVER_PDF` + 双版本文本与布局可视化比对弹窗 + 拆分提取弹窗 + 8 手柄裁切框 + `/Outlines` 书签树 + `/OCProperties` 图层面板 + 跨页查找替换** |
| **口令加密、脚本脱敏、无障碍结构树与全格式互转** | ➖ 无 | ➖ 无加密、脚本脱敏、PDF/UA 与 Office 互转 | ✔ **128-bit 口令加密解密 + 二进制脚本与元数据脱敏 (`sanitizePdfBytes`) + PDF/UA `/StructTreeRoot` 无障碍检查修复 + 智能识表 + 纯 TS 转 `.docx / .xlsx / .pptx / .csv`** |
| **物理毫米标尺、硬件偏移补偿与剥离底图** | ➖ 无 | ⚠ 支持 `mm` 与底图，缺硬件进纸补偿与剥离底图 | ✔ **`0.01mm/pt` 标尺、`240×140mm` 三联单预设、导出自动剥离底图、针式硬件 `X/Y (mm)` 偏移补偿与 `1mm/10mm` 校准测试尺 PDF** |
| **动态排版、64+ 表格主题、12 类列表与跨页表** | ➖ 无 | ✔ 支持多变量文本与动态增高，缺丰富表格预设与发票小计 | ✔ **内置 64+ 套 `univer*` 表格主题预设 (`getPdfTableThemePresets`) 与 12 类 `PdfListPresetId` 列表样式 + 多变量安全键值替换 + `overflow: 'expand'` 动态增高跨页 + 跨页表「表头重复 + 连续斑马纹 + 本页小计 + 尾页总计」** |
| **全表单图元、圈选标记与 `AcroForm` 双向** | ➖ 无 | ⚠ 支持网页填报与圈选，无已有 PDF 表单逆向解析 | ✔ **完整支持复选/单选/下拉/圈选椭圆标记 (`circleMark`)/格式化日期时间/手写签名 + 已有 `AcroForm` 逆向导入与 `XFDF/FDF` 数据读写** |
| **严格字体诊断契约、条码与红章验签** | ➖ 无 | ✖ **默认西文字体下中文显示为豆腐块** | ✔ **纯 TS TTF 子集化与 `ToUnicode` 可选中文 + 显式字体失败严格抛出 `FONT_UNAVAILABLE / MISSING_GLYPH` + 13 类工业条码 + 电子红章 SHA-256 验签** |

### 2.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**自研全开态：`@yudaocode/univer-pdfs` 物理毫米套打、交互表单与电子签批工作台**（左侧页面/书签/图层/数据集导航 + 顶部 `0~210mm` 标尺 + 动态跨页表 / 工业条码 / 电子红章 / 手写签批 + 右侧加密权限与属性检查器）

![yudao-univer PDFs 毫米套打全开态](./assets/screenshots/02-pdfs-enhanced.png)

<table>
  <tr>
    <td width="50%" align="center"><b>高阶特写：免大字体包中文高清导出 + 硬件毫米偏移补偿 + 自动剥离底图 + SHA-256 签章核验</b></td>
    <td width="50%" align="center"><b>社区参考对照：<code>@pdfme/ui</code> 默认状态（未挂载中文字体包时中文渲染为豆腐块，且无红章签批）</b></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/03-pdfs-preview-modal.png" alt="PDFs 中文零乱码导出与剥离底图预览" /></td>
    <td><img src="./assets/screenshots/12-pdfs-pdfme.png" alt="pdfme 默认中文渲染与能力对照" /></td>
  </tr>
</table>

<details>
<summary>展开查看：关闭套打特性后的按需极简纯阅读签批界面</summary>
<br/>
<img src="./assets/screenshots/01-pdfs-pure.png" alt="PDFs 纯签批阅读态" />
</details>

---

## ③ Word 的结构化与富块优化（`@yudaocode/univer-docs` · 标准 `.docx` 引擎）

> **关于命名说明**：上游 Univer 将电子表格命名为 `sheets`、将分页文字处理文档命名为 `docs`（`@univerjs/docs`）。为保持插件生态命名一致，本包命名为 `@yudaocode/univer-docs`，其本质即是 **完整的 Microsoft Word 分页文档（`.docx`）结构化合同、现代富块笔记、电子病历与红头公文引擎**；在 `@yudaocode/univer-runtime-bundle` 统一挂载入口中直接使用直观的 `type: 'word'`。

### 3.1 能力补齐与横向对比（对比 `@univerjs/docs` 基础底座 / `canvas-editor`）

| 能力维度 | `@univerjs/docs` 通用开源底座 | `@hufe921/canvas-editor` (MIT) | `@yudaocode/univer-docs` (`1.6.304`) |
| :--- | :--- | :--- | :--- |
| **画布实时富块、`/` 快捷指令与语法高亮** | ➖ 仅基础段落文本编辑 | ⚠ 偏传统表单控件，缺现代富块与代码高亮 | ✔ **画布提示块（信息/警告/成功/危险）、引用块、10 语言语法高亮代码块（行号/切换/复制）实时装饰 + `/` 斜杠快捷菜单与 Markdown 自动转换** |
| **26 种原生图表、跨单元行内公式与内嵌表格** | ➖ 不支持原生图表或行内数据公式 | ➖ 无原生 `<c:chartSpace>` 与跨工作簿公式引擎 | ✔ **`word/charts/chart*.xml` 26 种图表双向读写 + 跨表格与跨工作簿实时行内数据公式 (`FDocumentFormula`) + 可计算内嵌迷你表格** |
| **12 类引文样式、引证表、术语索引、分栏与交叉引用** | ➖ 无引文索引、多栏、行号、题注与底端脚注栏 | ⚠ 有简单表格，缺学术引文、术语索引与交叉引用 | ✔ **12 类国际与国标引文样式 (`GB/T 7714 / APA / IEEE / MLA / Chicago / Harvard` 等) 与 `<b:Sources>` 往返 + 法规判例引证表 (`Table of Authorities`) + `XE / INDEX` 术语索引 + `FDocumentColumn` 多栏 + `<w:lnNumType>` 行号 + 题注/交叉引用 + 底端脚注尾注栏** |
| **`.docx` 口令加密、多审阅人修订合并与骑缝章** | ➖ 提供线程评论，无加密与修订合并 | ⚠ 无 `.docx` 口令加密、多副本合并与 `<w:ins>/<w:del>` | ✔ **纯 TS `.docx` 敏捷口令加密与解密 + 多审阅人文档副本自动合并 + 17 类 `<w:sdt>` 控件与级联规则 + 红头双红线版头与跨页矢量骑缝章 PDF** |

### 3.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**自研全开态：`@yudaocode/univer-docs` 原生 Word `<w:sdt>` 结构化合同与电子病历工作台**（左侧控件插入器、专科公式工具、控件导航树与字数完成度统计 + 画布彩色语义控件与日历/下拉浮层 + 右侧 4 级锁定、分角色权限与修订留痕审阅面板）

![yudao-univer Docs 结构化合同全开态](./assets/screenshots/05-docs-enhanced.png)

<table>
  <tr>
    <td width="50%" align="center"><b>高阶特写：政务/集团红头双红线版头 + 防伪水印 + 仅打填空值 + 切片跨页骑缝章 PDF</b></td>
    <td width="50%" align="center"><b>社区参考对照：<code>@hufe921/canvas-editor</code> 结构化合同引擎（独立 Canvas 私有 JSON 体系）</b></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/06-docs-redheader-modal.png" alt="Docs 红头公文与防伪水印套打预览" /></td>
    <td><img src="./assets/screenshots/13-docs-canvaseditor.png" alt="canvas-editor 结构化合同对照" /></td>
  </tr>
</table>

<details>
<summary>展开查看：对比关闭增强开关时的 <code>@univerjs/docs</code> 纯净流式文档基线</summary>
<br/>
<img src="./assets/screenshots/04-docs-pure.png" alt="Univer Docs 通用开源纯净态" />
</details>

---

## ④ Bases 多维关系表格的新增（`@yudaocode/univer-bases` · `.xlsx / .csv`）

### 4.1 能力补齐与横向对比（对比 Univer 开源底座 / 独立多维表组件）

| 能力维度 | Univer 官方开源底座 | 常规轻量看板 / 数据表格组件 | `@yudaocode/univer-bases` (`1.6.304`) |
| :--- | :--- | :--- | :--- |
| **微内核统一与多表关系建模** | ➖ 仅预留 `UNIVER_BASE` 枚举，无开源实现 | ⚠ 单表扁平 JSON，无跨表关系与共享撤销栈 | ✔ **原生挂载 `UNIVER_BASE` + 多数据表目录 + 双向对称关联 `link` (`symmetricFieldId` 自动反向同步) + 共享 `IUndoRedoService` 撤销重做** |
| **30+ 种字段类型与结构化公式引擎** | ➖ 无 | ⚠ 仅文本/数字/单选等基础列 | ✔ **覆盖 `Progress` 进度条、`Group` 用户组、`RecordLink`、`Numbering`、`{ text, url }` 超链接等 30+ 类业务/审计/关系字段 + 支持 `Table[[#This Row],[Field]]` / `Table[Field]` 结构化引用与 `SUMIF/COUNTIF/AVERAGEIF` 表级聚合的公式引擎** |
| **9 大表视图、12 列自由仪表盘、`FBaseUI` 与评论串** | ➖ 无 | ⚠ 通常仅含网格或简单看板，无交叉透视与全局筛选 | ✔ **同源切换「表格、看板、日历、画廊、甘特图、时间轴、条件表单、父子层级树、交叉透视视图 (`Pivot View`)」+ 12 列自由仪表盘 (`tableFilter` 全局联动) + 24 项 `FBaseUI` 界面控制门面 + 记录级评论线程** |
| **多页矢量打印/PDF、多步自动化与跨库同步** | ➖ 无 | ⚠ 无多页分页打印导出、循环自动化与跨库同步 | ✔ **多页中文矢量 `.pdf` 与分页打印导出 + 多步自动化工作流 (`ifElse / loopRecords / httpWebhook`) + 单/双向/多源跨库同步 + 行级脱敏 + `.xlsx/.csv` 双向读写** |

### 4.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**`@yudaocode/univer-bases` 多维关系表主工作台**（左侧多数据表与全景仪表盘目录 + 顶部 9 大视图与筛选/排序/分组/条件着色栏 + 30+ 类字段行内编辑与底部汇总栏 + 右侧多维表字段结构检查器）

![yudao-univer Bases 多维关系表工作台](./assets/screenshots/14-bases-grid-workbench.png)

<table>
  <tr>
    <td width="50%" align="center"><b>高阶特写 A：带前置任务 SVG 正交依赖连线与里程碑节点的甘特图排期视图</b></td>
    <td width="50%" align="center"><b>高阶特写 B：跨表实时重算的 KPI 核心指标卡与柱/环/折线/饼图全景数据仪表盘</b></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/15-bases-gantt-dependencies.png" alt="Bases 甘特图前置依赖连线视图" /></td>
    <td><img src="./assets/screenshots/16-bases-dashboard-charts.png" alt="Bases 跨表实时聚合数据仪表盘" /></td>
  </tr>
</table>

---

## ⑤ Slides 演示文稿的新增（`@yudaocode/univer-slides` · 标准 `.pptx / .pdf`）

### 5.1 能力补齐与横向对比（对比上游历史 `@univerjs/slides@1.3.1` / 常规网页幻灯片库）

| 能力维度 | 上游开源仓历史包 | 常规 HTML 演示库（如 Reveal.js 等） | `@yudaocode/univer-slides` (`1.6.304`) |
| :--- | :--- | :--- | :--- |
| **`1.6.x` 兼容、编组 `<p:grpSp>`、平滑变形与母版** | ⚠ 停更于 `1.3.1`，无法与 `@univerjs/core@1.6.3` 混装 | ⚠ 纯代码或富文本展示，缺编组、自由舞台与母版 | ✔ **适配 `1.6.3` + 多元素编组/等比缩放解组 (`FGroup` 与 `<p:grpSp>` 往返) + 跨页平滑变形 (`Morph`) + 可视化母版视图 + 全稿跨页查找替换栏 (`Ctrl+F`)** |
| **`.pptx` 口令加密、双向读写、评论与权限** | ➖ 无 `.pptx` 导入导出与加密权限 | ✖ 无法无损读写或加密保护标准 `.pptx` | ✔ **纯 TS `.pptx` 敏捷口令加密与双向编解码（含 `<p:grpSp>`、`<a:prstTxWarp>`、`<a:custGeom>`、`<p159:morph>`、`<a:hlinkClick>`）+ 评论线程 + 无障碍阅读顺序 + 对象级权限** |
| **表格构建器、URN 智能图示、布尔合并与 25 种图表** | ➖ 仅基础文本与矩形 | ➖ 无流式表格构建器、布尔造型、25 类图表与自动续页 | ✔ **`FSlideTableBuilder` 与 48 方法 `FSlideTable` + OOXML URN `insertSmartArt` 树大纲 + 5 种平面布尔合并形状 (`union / intersect / subtract / fragment / combine`) + 弯曲艺术字 + 25 类图表 + `${}`/`#{}` 自动续页 + 讲义备注 `.pdf/.png` 导出** |

### 5.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**`@yudaocode/univer-slides` 16:9 幻灯片设计与汇报模板工作台**（左侧可折叠章节与实时矢量缩略图栏 + 中央高保真舞台与底端演讲者备注栏 + 右侧页面母版/主题色/切换过渡与动画时间轴检查器）

![yudao-univer Slides 幻灯片设计舞台](./assets/screenshots/17-slides-stage-workbench.png)

<p align="center"><b>高阶特写：全屏双窗演讲者放映视图（左侧主放映屏 + 右上「下一页图表预览」+ 右下可调字号提词器 + 顶部计时器 / 激光笔 / 实时画笔批注）</b></p>

![yudao-univer Slides 演讲者提词放映视图](./assets/screenshots/18-slides-presenter-view.png)

---

## ⑥ Boards 无限画布白板的新增（`@yudaocode/univer-boards` · `.svg / .pdf / .pptx / .csv`）

### 6.1 能力补齐与横向对比（对比 Univer 开源底座 / 通用绘图白板库）

| 能力维度 | Univer 官方开源底座 | 通用手绘白板或纯静态 Mermaid 渲染器 | `@yudaocode/univer-boards` (`1.6.304`) |
| :--- | :--- | :--- | :--- |
| **多泳道嵌套容器、私密风暴、激光笔与分组画框** | ➖ 仅预留 `UNIVER_BOARD` 枚举，无开源实现 | ⚠ 偏自由涂鸦，缺多泳道层级容器、主持控场与匿名共创 | ✔ **原生挂载 `UNIVER_BOARD` + 横向/纵向多泳道容器（拖拽调宽/折叠）与 `parentId + laneId` 嵌套联动平移 + 128+ 项 `FBoard` 标准门面 + 私密头脑风暴揭晓 + 全员聚光灯 + 配额投票排行榜 + 分组画框 (`Breakout Frame`)** |
| **LaTeX 矢量公式、静态资源模具库与整板模板** | ➖ 无 | ⚠ 缺离线数学公式排版与标准化架构/流程模具 | ✔ **零依赖 LaTeX 数学公式卡片与行内 `$...$` 矢量渲染 + 4 套静态资源模具库 (`#resource=` 云架构/BPMN/线框/徽章) + 5 套多画框整板场景模板** |
| **五类 Mermaid 双向互转、16 种图表与拆页上墙** | ➖ 无 | ✖ 传统 Mermaid 仅输出不可拆解编辑的静态图片 | ✔ **5 类 Mermaid 代码与原生图元双向编译 + 多页 `.pdf / .pptx` 自动拆页网格上墙 + 曼哈顿正交避障连线 + 自动布局脑图 + 16 种矢量图表** |
| **高清打印弹窗与多格式生产级矢量导出** | ➖ 无 | ⚠ 多仅支持位图或单格式导出 | ✔ **交互式高清打印与多倍率 (`1x~4x`) 导出弹窗 + 独立矢量 `.svg`、单页全景或按框分页矢量 `.pdf`、原生可编辑 `.pptx`、高清 `.png/.jpeg` 与便签 `.csv`** |

### 6.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**`@yudaocode/univer-boards` 无限画布架构与产研共创白板**（左侧画框大纲栏与浮动创作坞 + 微服务架构框 / ER 数据库模型卡 / 自动布局脑图 / 敏捷回顾投票泳道 + 右下鹰眼小地图 + 顶部画框巡游放映与研讨倒计时栏）

![yudao-univer Boards 无限画布全景工作台](./assets/screenshots/19-boards-infinite-canvas.png)

<p align="center"><b>高阶特写：Mermaid 五类架构代码与原生可编辑图元双向互转工作台（左栏实时编辑 DSL 或从画布反向生成代码 · 右栏 Sugiyama 分层自动布局预览并一键插入画布）</b></p>

![yudao-univer Boards Mermaid 双向互转工作台](./assets/screenshots/20-boards-mermaid-studio.png)

---

## ⑦ 跨端智能体工具集、实时联动嵌入、工作树审阅与多人协同（`@yudaocode/univer-runtime-bundle`）

除六大办公引擎外，`@yudaocode/univer-runtime-bundle` 还内置了面向 **AI Agent 辅助起草审阅**、**跨文档实时数据联动** 与 **私有化轻量多人协同** 的跨端底座能力：

1. **全栈六端 MCP 智能体工具集、统一 PDF 打印与版式校验器、API 符号检索与内容执行器（`createUniverAgentTooling` + `createUnitPdfPrinter` + `createUnitLayoutLint` + `createStandardApiReference` + `executeContentProgram`）**：
   - 开箱提供覆盖 `Sheets / Docs / PDFs / Bases / Slides / Boards` 全部六端的标准 MCP 工具协议与编程式工厂（含六端统一 PDF 打印导出器 `createUnitPdfPrinter`、幻灯片与白板版式越界/连线穿模校验器 `createUnitLayoutLint`、全门面符号搜索渲染器 `createStandardApiReference`、带 `read` 只读变异拦截保护的内容执行器 `executeContentProgram`、`FUniver.runOnServer` 服务端脚本桥，以及 **SVG 转可编辑幻灯片、Typst 转分页文档与 SourceMap 双向 Markdown 编译器**）。
2. **多单元声明式双向 HTML 数据绑定与 `window.univerBinding` 桥接（`renderHtmlView` + `createHtmlDataBindingEngine` + `mountBoundHtmlView`）**：
   - 支持通过 `renderHtmlView`、`window.univerBinding`、`data-univer-cell-text`、`data-univer-cell-model`（`<input> / <select> / <textarea> / checkbox / range` 双向同步并自动触发公式重算级联）、`data-univer-cell-subscribe` 与 `data-univer-range-subscribe` 将业务 HTML 视图与多个 `Sheets` 工作簿或 `Bases` 记录实时双向绑定。
3. **跨六端七宿主面交互式联动嵌入、同构 SVG 安全清洗与 `ResourcePicker` 静态资源选择器（`FEmbedHostSurface` + `ResourcePicker` + `sanitizeResourceSvg` + `createStaticResourceCatalog`）**：
   - 支持 `#unit=...` 与 `#resource=...` 标准资源引用解析（`parseResourceRef`）、带键盘导航与同构 SVG 安全脱敏（`sanitizeResourceSvg`）的 `ResourcePicker` 模态图标/模具选择器、七类宿主嵌入面（`doc-block / sheet-float / sheet-tab / pdf-page / slide-element / board-card / base-dashboard`）、`UniverChartEmbedPlugin` 跨文档图表数据源，以及 4 套跨端静态矢量模具目录。
4. **跨六端版本历史抽屉、`FUnitComparison` 与多单元原子三路合并工作树（`mountVersionHistoryDrawer` + `prepareUnitComparison` + `Worktree`）**：
   - 支持全部六大引擎的时间窗口版本分组、里程碑命名与非破坏性历史恢复，提供 `univerAPI.prepareUnitComparison / compareUnitData` 分页比对会话，并支持跨多单元原子冻结、冲突检测与逐条采纳合并的 `Worktree` 审阅抽屉。
5. **`FCollaboration` 协同门面、FIFO 独占租约池、7 套主题与 19 种语言（`univerAPI.getCollaboration()` + `acquireLease` + `createRealtimeCollabClient`）**：
   - 零专有后端锁定：同时支持 `FCollaboration` 标准协同状态与事件门面、标准 `ws://` / `wss://`（`FNetwork / createSocket`）、`BroadcastChannel` 多标签页实时协同、断网离线队列重连自动三路合并、并发热实例池 FIFO 独占租约（`acquireLease`），以及 7 套官方主题与 19 种 BCP-47 语言映射。

---

## 快速上手与统一接入指南

### 1. 本地运行全套件十态工作台与自动化测试

```bash
# 安装依赖
pnpm install

# 启动本地全套件交互演练场 (http://localhost:5188)
# 同屏一键切换体验 PDFs / Docs / Sheets / Bases / Slides / Boards 全部六大产品线与前后端双通道 IO
pnpm dev

# 构建全部 13 个 npm 子包 (ESM + CJS + .d.ts + CSS + 12 路自包含 browser/ CDN 包)
pnpm build

# 运行全仓发包门禁校验 + 112 套 Vitest 单测 + 22 组 57 项 Playwright 真实 Chrome E2E 测试
pnpm run release:check
pnpm test
pnpm test:e2e
```

### 2. 方式 A：通过 NPM `@yudaocode/univer-runtime-bundle` 统一按需挂载六端（Vue 3 / React / Vben 5 通用）

无论是 Element Plus、Ant Design Vue、Naive UI 还是 TDesign 宿主，均只需一套统一控制器按路由动态加载对应引擎分片，首屏零冗余体积负担：

```ts
import { mountDesigner } from '@yudaocode/univer-runtime-bundle';

const handle = await mountDesigner(containerEl, {
  type: 'bases',                 // 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards' 六端统一类型
  mode: 'workbench',             // 'workbench' (完整工作台) | 'canvas' (轻量画布) | 'form' | 'view'
  enableWorktreeReview: true,    // 可选：挂载右上角「分支审阅」工作树可视化 Diff 抽屉
  collab: {                      // 可选：开启 WebSocket 或 BroadcastChannel 实时多人协同状态栏
    roomId: 'proj-roadmap-01',
    user: { id: 'u-1', name: '林工', color: '#2563eb' },
    channelName: 'yudao-univer-demo-room',
  },
  snapshot: initialSnapshot,
  onSave: async (nextSnapshot) => {
    await saveSnapshotToBackend(nextSnapshot);
  },
});

// 快照绑定的安全保存令牌：避免异步保存飞行期间覆盖用户新编辑
const { snapshot, saveToken } = handle.getSnapshotWithSaveToken();
await saveSnapshotToBackend(snapshot);
handle.markSaved(saveToken);

// 按操作显式选择浏览器纯前端导出（如 xlsx / docx / pptx / pdf / svg / csv）：
const fileBytes = await handle.exportFile({ format: 'xlsx', target: 'browser' });
```

### 3. 方式 B：免打包器固定版本 CDN 直连（12 路自包含 `browser/` 分发包 + SRI 完整性校验）

无需本地配置 Vite / Webpack 或安装复杂依赖，浏览器直接通过原生 ESM `import()` 按需加载任意引擎与样式（已内置 `pdf.worker.min.js`、CMap 与标准字体资源）：

```ts
import { createBrowserLoader } from 'https://cdn.jsdmirror.com/npm/@yudaocode/univer-runtime-bundle@1.6.304/browser/index.js';

const loader = createBrowserLoader(
  'https://cdn.jsdmirror.com/npm/@yudaocode/univer-runtime-bundle@1.6.304/browser/',
  {
    expectedVersion: '1.6.304',
    expectedManifestIntegrity: 'sha384-99PzH0IkcnvjtGI6NWXIPn6Mb5HVUsgaVc7++PH5iBecg2cqUvJi6N1/dzQMR7gC',
  }
);

// 可按需加载 12 路入口之一：
// 'sheets' | 'sheets-workbench' | 'docs' | 'docs-workbench' | 'pdf' | 'pdf-workbench'
// 'bases'  | 'bases-workbench'  | 'slides' | 'slides-workbench' | 'boards' | 'boards-workbench'
const slidesWb = await loader.loadEntry('slides-workbench');
const deckHandle = await slidesWb.mountWorkbench(
  document.getElementById('app')!,
  slidesWb.createEmptySnapshot({ name: '季度经营分析汇报' })
);
const pptxBytes = await slidesWb.io.encodePptx(deckHandle.getSnapshot());
```

### 4. 方式 C：按子包独立引入（精细化插件定制场景）

- **Excel 报表套件**：[`@yudaocode/univer-sheets`](./packages/sheets) + [`@yudaocode/univer-sheets-ui`](./packages/sheets-ui)（含 `/facade`）
- **PDF 套打加密签批套件**：[`@yudaocode/univer-pdfs`](./packages/pdfs) + [`@yudaocode/univer-pdfs-ui`](./packages/pdfs-ui)（含 `/facade` 与 `/jsx`）
- **Word 合同与富块公文套件**：[`@yudaocode/univer-docs`](./packages/docs) + [`@yudaocode/univer-docs-ui`](./packages/docs-ui)（含 `/facade`）
- **Bases 多维关系表套件**：[`@yudaocode/univer-bases`](./packages/bases) + [`@yudaocode/univer-bases-ui`](./packages/bases-ui)（含 `/facade`）
- **Slides 幻灯片演示套件**：[`@yudaocode/univer-slides`](./packages/slides) + [`@yudaocode/univer-slides-ui`](./packages/slides-ui)（含 `/facade`）
- **Boards 无限画布白板套件**：[`@yudaocode/univer-boards`](./packages/boards) + [`@yudaocode/univer-boards-ui`](./packages/boards-ui)（含 `/facade`）

---

## 自动化质量门禁（Release Check + Unit + Chrome E2E）

| 测试层级 | 目录与命令 | 覆盖范围 |
| :--- | :--- | :--- |
| **发包与 SRI 完整性门禁** | `scripts/verify-release.mjs` (`pnpm run release:check`) | 校验全部 13 个 npm 包版本号、导出入口存在性、零未声明运行时依赖、自包含 `browser/` 12 路入口全文件 `sha384` SRI 摘要及 `pnpm pack` 产物纯净度 |
| **Vitest 单元与契约测试（106 套 / 573 项）** | `packages/*/src/__tests__/*.spec.ts` (`pnpm test`) | `.xlsx / .xlsb / .ods / .docx / .odt / .pptx / .pdf / .svg / .csv` 双向二进制往返保真（含三端 Office 口令加密、`<customSheetViews>` 独立筛选视图与 `moveFormulaRefOffset`、28 类类型化图表构建器与 PNG 导出、切片器/时间轴/独立图表页、跨单元行内公式、12 类引文标准/法规判例引证表 `TA/TOA`/术语索引与对象级权限持久化、PDF 64+ 表格主题预设与 12 类列表样式、Portfolio 文件包与 PDF/X-1a 印前预检及转 `.docx/.xlsx/.pptx`）、多维表 `FBaseRenderedView` 视口命中测试与超链接 `.xlsx` 往返、幻灯片表格构建器与 28 套 OfficeArt URN DiagramML 往返、白板多泳道嵌套容器及 `@yudaocode/univer-boards-ui/facade`、双向 HTML 绑定、六端版本历史与智能视觉巡检 |
| **Playwright 真实 Chrome E2E（21 套 / 53 项）** | `e2e/01~21-*.spec.ts` (`pnpm test:e2e`) | 真实 Chrome 浏览器驱动验证六大产品线工作台快速热切换、六端二代深度编程门面/枚举/事件全零差异契约、前后端双通道无刷切换、自包含 CDN `browser/` 12 路入口动态加载与瞬断重试恢复、多工作表打印与筛选视图隔离、乱序异步保存令牌单调保护、异常快照原子回滚、多页签隔离、工作台样式引用计数以及全套件企业级高阶编解码全链路往返 |

---

## 芋道生态完整报表与协同全栈体系

`yudao-univer` 已与芋道前后端仓库深度协同，提供从「SQL/API 数据集管理 → 六大文档与数据可视化设计 → 参数筛选查询、在线填报、分支审阅与盖章套打导出」的开箱即用闭环：

- **Spring Boot 单体后端（含 `yudao-module-report` 报表引擎）**：[https://github.com/YunaiV/ruoyi-vue-pro](https://github.com/YunaiV/ruoyi-vue-pro)
- **Spring Cloud 微服务后端（含 `yudao-module-report` 报表服务）**：[https://github.com/YunaiV/yudao-cloud](https://github.com/YunaiV/yudao-cloud)
- **Vue 3 + Element Plus 前端后台**：[https://github.com/yudaocode/yudao-ui-admin-vue3](https://github.com/yudaocode/yudao-ui-admin-vue3)
- **Vben 5 多 UI 矩阵前端后台（Antd / Antdv-Next / Ele / Naive / TDesign 五端集成）**：[https://github.com/yudaocode/yudao-ui-admin-vben](https://github.com/yudaocode/yudao-ui-admin-vben)

---

## 开源协议与致谢声明

1. **开源协议**：本仓库全部代码基于 **[Apache License 2.0](./LICENSE)** 开源发布，商业友好，详见 [LICENSE](./LICENSE) 与 [NOTICE](./NOTICE)。
2. **生态致谢与合规声明**：
   - 衷心感谢 [Univer](https://github.com/dream-num/univer) 开源社区提供的高水准微内核与基础办公插件底座（Apache-2.0）；本项目运行时仅包含宽松协议开源库（`pdfjs-dist` Apache-2.0、`pdf-lib` MIT、`qrcode` MIT、`jsbarcode` MIT）。
   - 产品交互体验与标准实现吸收参考了 [pdfme](https://github.com/pdfme/pdfme)（MIT）、[@hufe921/canvas-editor](https://github.com/Hufe921/canvas-editor)（MIT）、[Apache FastExcel](https://github.com/fast-excel/fastexcel)（Apache-2.0）、[UReport2](https://github.com/youseries/ureport)（Apache-2.0）以及帆软 FineReport 等公开设计理念。**全仓源码 100% Clean-Room 独立编写，无任何 GPL/AGPL 传染性依赖，可安心用于商业与开源项目**。
   - **Univer** 为上海梦数科技有限公司（DreamNum Co., Ltd.）的项目名称或注册商标，本项目由芋道开源社区（`yudaocode`）独立研发维护。
