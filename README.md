<div align="center">

# yudao-univer

**基于开源 [Univer 1.6.2](https://github.com/dream-num/univer) 构建的企业级全栈办公与复杂报表开源增强套件（Excel · Word · Slides · Bases · Boards · PDF）**

*补齐 **Univer 开源生态** 六大办公产品矩阵、纯前端多格式双向读写、工作树可视化审阅与实时多人协同 · 深度拓展 **中国式复杂报表 / 物理毫米套打 / 结构化合同公文 / 多维项目管理 / 自动化汇报演示 / 架构白板** 场景*

[![License](https://img.shields.io/badge/License-Apache%202.0-2563eb.svg)](./LICENSE)
[![Version](https://img.shields.io/badge/Version-1.6.218-059669.svg)](./package.json)
[![Univer](https://img.shields.io/badge/Univer-1.6.2-274fee.svg)](https://github.com/dream-num/univer)
[![Packages](https://img.shields.io/badge/NPM%20Packages-13-7c3aed.svg)](./packages)
[![E2E](https://img.shields.io/badge/Playwright-12%20E2E%20Suites%20Verified-16a34a.svg)](./e2e)

</div>

---

## 项目背景与简介：为什么构建 `yudao-univer`？

`yudao-univer` 是 **[ruoyi-vue-pro](https://github.com/YunaiV/ruoyi-vue-pro)**（芋道 Spring Boot 快速开发平台）与 **[yudao-cloud](https://github.com/YunaiV/yudao-cloud)**（芋道 Spring Cloud 微服务平台）中 **`yudao-module-report` 企业报表与数字化办公模块** 的核心前端设计器与渲染引擎底座，在 **[yudao-ui-admin-vue3](https://github.com/yudaocode/yudao-ui-admin-vue3)** 与 **[yudao-ui-admin-vben](https://github.com/yudaocode/yudao-ui-admin-vben)**（覆盖 Element Plus / Ant Design Vue / Antdv-Next / Naive UI / TDesign 全端）中开箱承载 **Excel 复杂报表、Word 结构化合同公文、Slides 自动化汇报演示、Bases 多维项目协同表、Boards 架构共创白板、PDF 物理毫米票据套打** 六大文档形态的在线可视化设计、数据集绑定、动态预览、在线填报、矢量打印与多格式双向导入导出，同时作为零业务耦合的独立 Apache-2.0 组件包向社区开放，任何前端项目均可独立引入使用。

在企业数字化、协同办公与报表中心（ERP、财务核算、供应链、政务 OA、电子合同、医疗电子病历、项目排期、研发架构建模、仓储物流面单）建设中，研发团队往往同时需要 **电子表格、分页文档、演示文稿、多维数据表、无限白板与版式签批** 六类能力：

- **散装拼凑多套异构开源库的痛点**：若表格、合同（如 `canvas-editor`）、套打（如 `pdfme`）、幻灯片、多维表与白板分别采用六套异构 DOM/Canvas 库拼装，不仅工具栏交互割裂、快捷键与 `Ctrl+Z` 撤销栈互相冲突，在跨多套后台 UI 框架接入时，还需要把「数据集字段树、系统字典、属性检查器、脏状态保存令牌、工作树审阅与前后端导入导出分流」重复开发维护多遍。
- **单一通用开源底座的场景缺口**：[Univer](https://github.com/dream-num/univer) 官方开源版提供了极其优秀的微内核（并在 `UniverInstanceType` 中原生预留了 `DOC / SHEET / SLIDE / BASE / BOARD / PDF` 单元枚举）、公式引擎与渲染底座，但开源仓库尚未涵盖 **Bases 多维表格、Boards 无限白板、PDF 票据套打及适配 `1.6.x` 的 Slides 幻灯片**，同时在 **纯前端 `.xlsx / .docx / .pptx / .pdf` 原生双向读写、数据透视表/扩展图表/迷你图/浮动形状往返、文档富块与内嵌计算表、中国式父子格交叉报表、合同修订留痕与红头骑缝章** 等企业刚需上仍有大量留白。

为此，`yudao-univer` 站在 Univer 开源微内核肩膀上，严格遵循 `@univerjs/design` 原生极简视觉规范，采用 **100% Clean-Room 独立研发（Apache-2.0 开源协议，纯宽松协议依赖、零 GPL 传染依赖）**，一次性补齐并贯通 **六大核心办公引擎 + 跨端协同审阅底座**：

1. **① Excel 的深度优化（`@yudaocode/univer-sheets` · 标准 `.xlsx / .xls / .docx / .pdf`）**：补齐开源版满血 `.xlsx` 原生双向往返（含 **`xl/pivotTables` 原生数据透视表与透视图**、**散点/气泡/雷达/双轴组合图及 `<c:trendline>` 趋势线与 `<c:errBars>` 误差线**、**`<x14:sparklineGroups>` 折线/柱形/盈亏迷你图**、**行列 `outlineLevel` 大纲分级折叠条**、**`<xdr:sp>` 浮动形状与智能连接线**、按工作表严格隔离的页面打印配置与可拖拽分页预览线）、公式分步求值与监视窗口、类 SQL **`=QUERY()`** 函数；同时深度融合中国式复杂报表（左/上父格多级嵌套、分版并排子表、主子循环块、交互式顶部查询筛选栏、`=CNMONEY / =SEQ / =CASE / =DBSUM / =MOM / =YOY / =PAGESUM` 等 50+ 报表函数、20 类行式填报控件与唯一性校验）。
2. **② PDF 的从零新增与深化（`@yudaocode/univer-pdfs` · 标准 `.pdf`）**：基于 `UNIVER_PDF` 构建完整版式单元，涵盖 **左侧多级书签 `/Outlines` 大纲树与 `/OCProperties` 可选内容图层显隐/打印/锁定面板**、**跨页文本查找高亮与一键替换栏**、**纯前端标准 `/Standard` 128-bit 口令加密/解密与打印复制编辑权限控制**、原生文字层提取替换、五类审阅批注、`AcroForm` 表单双向往返、`REDACTION` 涂黑脱敏、PDF/A-1b 合规；全面融合 **[pdfme](https://github.com/pdfme/pdfme)** 物理毫米（`mm`）套打（含 13 类工业条码、显式字体严格校验 `FONT_UNAVAILABLE / MISSING_GLYPH` 与独立字库辅助函数、跨页表本页小计与尾页总计、电子红章与 SHA-256 验签）。
3. **③ Word 的结构化与富块优化（`@yudaocode/univer-docs` · 标准 `.docx / .doc / .rtf / .odt` 引擎）**：*(注：包名沿用上游 `@univerjs/docs` 命名体系，实质为完整的 **A4 分页 Word 文档与 `.docx` 引擎**)* 新增 **画布提示块（Callout）/ 引用块 / 10 语言语法高亮代码块实时卡片**、**`/` 斜杠快捷插入面板与 Markdown 自动快捷语法**、**原生 `word/charts/chart*.xml`（`<c:chartSpace>`）双向往返与双击图表数据编辑器**、**可计算内嵌迷你电子表格**、**底端实时脚注/尾注编辑栏**、文本与表格分隔符互转、`<w:tl2br>` 斜线表头与 **`=SUM(ABOVE) / =SUM(LEFT)` 表格位置公式**；同时落地 **ECMA-376 `<w:sdt>`** 17 类结构化合同/病历控件、局部 `Area` 权限隔离、`<w:ins>/<w:del>` 修订留痕与跨页矢量骑缝章。
4. **④ Bases 多维关系表格的新增（`@yudaocode/univer-bases` · `.xlsx / .csv`）**：基于原生 `UNIVER_BASE` 从零构建多表关系型数据库工作台，支持 **27 种字段类型**（含跨表双向对称关联 `link`、关联查找 `lookup`、多维汇总 `rollup`、计数 `count` 与递归下降公式求值引擎），内置 **表格、看板、日历、画廊、带 SVG 前置依赖正交连线的甘特图与时间轴、表单设计/收集、以及 KPI 指标卡与多维聚合图表数据仪表盘** 7 大交互视图，支持多表 `.xlsx` 与 RFC-4180 `.csv / .tsv` 双向无损导入导出。
5. **⑤ Slides 演示文稿的新增（`@yudaocode/univer-slides` · 标准 `.pptx / .pdf`）**：基于原生 `UNIVER_SLIDE` 构建适配 `1.6.x` 的 `16:9 / 4:3 / A4` 幻灯片设计与放映引擎，内置零依赖纯前端 **`.pptx` OpenXML 双向编解码器**（保留母版版式、主题色方案、章节折叠、`notesSlideN.xml` 演讲者备注、页面切换过渡、时间轴动画、表格与原生 `<c:chart>` 图表）、**`${}`/`#{}` 数据集自动化汇报与超行自动跨页克隆引擎**、矢量 `.pdf` 与讲义模式直出，以及带**下一页预览、备注提词字号调节、计时器、激光笔与实时画笔批注**的全屏演讲者视图。
6. **⑥ Boards 无限画布白板的新增（`@yudaocode/univer-boards` · `.svg / .pdf / .pptx / .csv`）**：基于原生 `UNIVER_BOARD` 构建无限缩放平移协作白板，支持画框（Frame）、多泳道（Swimlane）、共创投票便签、正交曼哈顿避障智能连接线、无重叠自动布局思维导图、ER/UML 实体模型卡与自由墨迹，内置 **5 类 Mermaid 代码（`flowchart` 含 `subgraph`、`sequenceDiagram`、`classDiagram`、`erDiagram` 鸦爪连线、`mindmap`）与原生可编辑图元双向互转引擎**，支持一键导出矢量 `.svg`、单页/逐画框多页 `.pdf`、原生可编辑 `.pptx` 与 `.csv`。

### 五大核心工程设计
- **双模按需开关（`features`）**：默认关闭增强开关时即 **100% 纯净通用办公编辑器**；按需开启 `features` 即刻切换为 **企业级报表 / 合同 / 套打 / 经营汇报设计器工作台**。
- **前后端双通道按次可选导入导出（`target: 'browser' | 'server'`）**：每次导入导出均支持按操作自由选择 **浏览器纯前端处理**（内置零依赖纯 TS `.xlsx / .docx / .pptx / .pdf / .svg / .csv` 编解码器，离线可用）或 **服务端处理**（无缝委托后端 Spring Boot），内置导出保真预检与 `*IoTargetError` 零静默降级保护。
- **快照绑定的单调保存令牌（`getSnapshotWithSaveToken` & `markSaved`）**：六端句柄统一内置不透明版本化保存令牌，防止异步持久化飞行期间用户二次编辑被旧请求误标为干净状态，并在跨实例误传令牌时主动抛出 `FOREIGN_SAVE_TOKEN`。
- **首屏零负担按需分包、工作树可视化审阅与实时多人协同（`@yudaocode/univer-runtime-bundle`）**：提供统一的 `mountDesigner({ type: 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards' })`、**12 路自包含 CDN 浏览器分发入口（含 W3C `sha384` SRI 清单校验）**、无框架 `Vue 3 / Vben 5` 桥接控制器、**跨六端三路合并工作树（Worktree）与逐项可视化变更审阅抽屉**，以及 **标准 WebSocket / `BroadcastChannel` 实时多人协同与离线重连自动同步状态栏**。
- **单元测试 + Playwright 真实浏览器 E2E 双重保障**：内置 **356 项 Vitest 单元与契约测试** 及 **12 组真实 Chrome 端到端回归测试**（`pnpm test:e2e`），持续守护迭代稳定性。

---

## Monorepo 子包矩阵与版本号约定

> **版本号规则**：采用标准三段式 SemVer `Major.Minor.(Patch×100 + 修订号)` 与上游版本对齐。当前 **`1.6.218`** 表示基于 **`@univerjs/*@1.6.2`** 官方开源底座构建的第 `16` 个修订版本（后续迭代依次为 `1.6.219`、`1.6.220`），全仓共 **13 个公开发布 npm 包**。

| 对应办公文档形态 | 核心内核包 (Model / Engine / IO SPI) | 可开关工作台 UI 包 (Ribbon / Sidebar / Canvas) | 统一挂载 `type` | 自包含 CDN `browser/` 入口 | 核心亮点概览 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **Excel 电子表格与复杂报表** | `@yudaocode/univer-sheets` | `@yudaocode/univer-sheets-ui` | `'excel'` | `sheets` / `sheets-workbench` | 原生透视表/扩展图表/迷你图/分组/形状 `.xlsx` 往返 + `=QUERY` + 中国式报表 |
| **PDF 票据套打、加密与签批** | `@yudaocode/univer-pdfs` | `@yudaocode/univer-pdfs-ui` | `'pdf'` | `pdf` / `pdf-workbench` | 书签树/图层树/跨页查找替换/标准口令加密 + `0.01mm` 套打与中文子集化 |
| **Word 分页合同、富块与公文** | `@yudaocode/univer-docs` | `@yudaocode/univer-docs-ui` | `'word'` | `docs` / `docs-workbench` | 画布提示/代码块 + `/` 菜单 + 原生图表/内嵌计算表 + `<w:sdt>` 合同留痕 |
| **Bases 多维关系表与项目库** | `@yudaocode/univer-bases` | `@yudaocode/univer-bases-ui` | `'bases'` | `bases` / `bases-workbench` | 27 种字段 + 双向关联/查找/汇总/公式 + 表格/看板/日历/画廊/甘特/表单/仪表盘 |
| **Slides 幻灯片与动态汇报** | `@yudaocode/univer-slides` | `@yudaocode/univer-slides-ui` | `'slides'` | `slides` / `slides-workbench` | 纯 TS `.pptx` 双向读写 + `${}`/`#{}` 跨页克隆 + 矢量 PDF + 全屏演讲者提词 |
| **Boards 无限画布与架构建模** | `@yudaocode/univer-boards` | `@yudaocode/univer-boards-ui` | `'boards'` | `boards` / `boards-workbench` | 无限画布 + 画框/泳道/便签 + 脑图自动布局 + 5 类 Mermaid 代码双向互转 |
| **跨端协同、审阅与多端桥接包** | `@yudaocode/univer-runtime-bundle` | 聚合 6 大按需分包 + 12 路自包含 CDN 包 + Worktree 审阅抽屉 + 实时协同栏 | `mountDesigner` | `index.js`（`<15KB` 动态加载器） | 首屏零负担 + 六端统一保存令牌生命周期 + 三路分支审阅 + 实时多人协同 |

---

## ① Excel 的深度优化（`@yudaocode/univer-sheets`）

### 1.1 能力补齐与横向对比（对比 `@univerjs/sheets` 基础底座 / 帆软 FineReport / UReport2）

| 能力维度 | `@univerjs/sheets` 通用开源底座 | 帆软 FineReport / UReport2 等报表方案 | `@yudaocode/univer-sheets` (`1.6.218`) |
| :--- | :--- | :--- | :--- |
| **现代电子表格与分级分组体验** | ✔ 提供公式、验证、条件格式、筛选、超级表等独立包 | ⚠ 偏传统报表设计，现代协同交互较重 | ✔ **一站式预装配官方插件 + `<row>/<col>` `outlineLevel` 原生 `.xlsx` 往返与外置分级折叠条 + 独立协作筛选视图 + 按色排序** |
| **`.xlsx / .xls / .docx / .pdf` 双向高保真** | ➖ 开源底座未内置文件编解码 | ⚠ 强依赖后端导出，前端无法离线独立运行 | ✔ **纯 TS `.xlsx` 原生双向往返（工作表级独立打印设置隔离、透视表、扩展图表、迷你图、浮动形状连接线）+ 旧版 `.xls` + 直出矢量 `.pdf`** |
| **父子格嵌套、分桶重分组、并排子表与树形折叠** | ➖ 无报表模板展开机制 | ✔ 核心强项（左/上父格与分版报表） | ✔ **双语法（`${}`/`#{}`）纵横交叉扩展 + 左/上父格嵌套 + 自定义区间分桶重分组 + 分版并排子表（`zoneId`）+ 树形缩进折叠** |
| **分组小计、循环块、查询筛选栏与条件分页** | ➖ 无 | ✔ 经典财务/工资条/动态条件属性能力 | ✔ **交互式顶部 7 类查询筛选栏 + 主子嵌套 `LoopBlock` + 横向平铺分栏 + 可拖拽蓝虚线分页预览与强制换页** |
| **类 SQL `=QUERY`、报表函数与公式分步求值** | ➖ 仅通用 Excel 函数 | ✔ 内置 `SEQ / DBSUM` 与页级汇总 | ✔ **原生支持类 SQL `=QUERY()` + `=CNMONEY / =SEQ / =CASE / =DBSUM / =MOM / =YOY / =PAGESUM` + 公式分步求值器、监视窗口与单变量求解** |
| **原生透视表/透视图、扩展图表、迷你图与形状** | ➖ 开源底座未内置 | ⚠ 有图表与透视，缺迷你图与现代切片器 | ✔ **`xl/pivotTables` 原生透视表双向读写与四象限配置器 + 散点/气泡/雷达/双轴组合图/趋势线/误差线 + `<x14:sparklineGroups>` 迷你图 + 8 向缩放旋转形状连接线** |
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

| 能力维度 | Univer 官方开源底座 | `pdfme` (`@pdfme/ui` / `@pdfme/schemas`, MIT) | `@yudaocode/univer-pdfs` (`1.6.218`) |
| :--- | :--- | :--- | :--- |
| **书签树、可选图层树与跨页查找替换** | ➖ 开源仓暂未包含 PDF 模块 | ⚠ 仅叠加图层，无法管理书签图层与跨页替换 | ✔ **原生 `UNIVER_PDF` + 左侧多级书签 `/Outlines` 树 + `/OCProperties` 图层显隐/打印/锁定面板 + `Ctrl+F` 跨页高亮查找与一键替换** |
| **标准口令加密与权限控制 (`/Standard`)** | ➖ 无 | ➖ 无加密与权限控制 | ✔ **纯前端零 Node 依赖 128-bit 标准安全处理器（打开密码 + 权限主密码 + 打印/复制/编辑/批注位掩码控制 + 导入自动验密解密）** |
| **物理毫米标尺、硬件偏移补偿与剥离底图** | ➖ 无 | ⚠ 支持 `mm` 与底图，缺硬件进纸补偿与剥离底图 | ✔ **`0.01mm/pt` 标尺、`240×140mm` 三联单预设、导出自动剥离底图、针式硬件 `X/Y (mm)` 偏移补偿与 `1mm/10mm` 校准测试尺 PDF** |
| **动态排版、多变量安全替换与跨页表** | ➖ 无 | ✔ 支持多变量文本与动态增高，缺发票本页小计 | ✔ **多变量安全键值替换 + `overflow: 'expand'` 动态增高跨页 + JPEG EXIF 方向校正 + 跨页表「表头重复 + 连续斑马纹 + 本页小计 + 尾页总计」** |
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

| 能力维度 | `@univerjs/docs` 通用开源底座 | `@hufe921/canvas-editor` (MIT) | `@yudaocode/univer-docs` (`1.6.218`) |
| :--- | :--- | :--- | :--- |
| **画布实时富块、`/` 快捷指令与语法高亮** | ➖ 仅基础段落文本编辑 | ⚠ 偏传统表单控件，缺现代富块与代码高亮 | ✔ **画布提示块（信息/警告/成功/危险）、引用块、10 语言语法高亮代码块（行号/切换/复制）实时装饰 + `/` 斜杠快捷菜单与 Markdown 自动转换** |
| **原生 Word 图表与可计算内嵌电子表格** | ➖ 不支持原生图表或内嵌计算表格 | ➖ 无原生 `<c:chartSpace>` 与表内公式引擎 | ✔ **`word/charts/chart*.xml` 原生 `<c:chartSpace>` 双向读写与双击图表编辑器 + 可计算内嵌迷你表格（支持 `=SUM/AVERAGE/IF` 及跨格四则运算）** |
| **增强表格、斜线表头、位置公式与底端脚注** | ➖ 无表内公式、斜线表头与底端脚注栏 | ⚠ 有简单表格，缺 Word 位置公式与斜线往返 | ✔ **`w:tcMar/w:tblCellMar` 像素级分页保真 + `<w:tl2br>` 斜线表头 + `=SUM(ABOVE)/=SUM(LEFT)` 位置公式 `<w:fldSimple>` 往返 + 文本表格互转 + 底端实时脚注尾注栏** |
| **全量 `<w:sdt>` 控件、局部 `Area` 与级联规则** | ➖ 底层预留 `SDT` 接口，未暴露业务 UI | ✔ 核心强项（控件、级联与医疗病历公式） | ✔ **17 类 `<w:sdt>` 控件（含级联 `cascader`、重复节 `repeatingSection`）+ 命名子区域 `Area` 权限隔离 + 声明式 `Cascade` 联动 + LaTeX 与医疗专科公式** |
| **法务合同「修订留痕」与红头跨页骑缝章** | ➖ 提供线程评论，无行内增删留痕与骑缝章 | ⚠ 无原生 OOXML `<w:ins>/<w:del>` 双向往返 | ✔ **行内绿底 `<w:ins>` / 红底 `<w:del>` 微软 Word 原生互通 + 红头双红线版头 + 证照仅打填空值 + 多记录邮件合并 + 切片跨页矢量骑缝章 PDF** |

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

| 能力维度 | Univer 官方开源底座 | 常规轻量看板 / 数据表格组件 | `@yudaocode/univer-bases` (`1.6.218`) |
| :--- | :--- | :--- | :--- |
| **微内核统一与多表关系建模** | ➖ 仅预留 `UNIVER_BASE` 枚举，无开源实现 | ⚠ 单表扁平 JSON，无跨表关系与共享撤销栈 | ✔ **原生挂载 `UNIVER_BASE` + 多数据表目录 + 双向对称关联 `link` (`symmetricFieldId` 自动反向同步) + 共享 `IUndoRedoService` 撤销重做** |
| **27 种字段类型与汇总公式引擎** | ➖ 无 | ⚠ 仅文本/数字/单选等基础列 | ✔ **覆盖 17 类业务字段 + 5 类系统审计字段 + 5 类关系计算字段（`link / lookup / rollup / count / formula` 递归公式求值与循环引用保护）** |
| **7 大交互视图与前置依赖甘特图** | ➖ 无 | ⚠ 通常仅含网格或简单看板，无依赖甘特与仪表盘 | ✔ **同源实时切换「表格、看板、日历、画廊、甘特图（含前置任务 SVG 正交依赖箭头与里程碑菱形）、时间轴、表单设计/收集、数据仪表盘」** |
| **多维筛选分组着色与 `.xlsx/.csv` 互通** | ➖ 无 | ⚠ 导出仅限单表 CSV | ✔ **10 类条件过滤算子 + 多列排序 + 多级折叠分组 + 条件行底色高亮 + 纯前端零依赖多工作表 `.xlsx`（自动推断列类型）与 RFC-4180 `.csv/.tsv` 双向读写** |

### 4.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**`@yudaocode/univer-bases` 多维关系表主工作台**（左侧多数据表与全景仪表盘目录 + 顶部 7 大视图与筛选/排序/分组/条件着色栏 + 27 类字段行内编辑与底部汇总栏 + 右侧多维表字段结构检查器）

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

| 能力维度 | 上游开源仓历史包 | 常规 HTML 演示库（如 Reveal.js 等） | `@yudaocode/univer-slides` (`1.6.218`) |
| :--- | :--- | :--- | :--- |
| **`1.6.x` 微内核兼容与舞台交互** | ⚠ 停更于 `1.3.1`，无法与 `@univerjs/core@1.6.2` 混装，功能极简 | ⚠ 纯代码或富文本展示，缺自由排版设计舞台 | ✔ **基于 `UNIVER_SLIDE` Clean-Room 重构适配 `1.6.2` + `16:9 / 4:3 / A4` 画布 + 章节折叠缩略图 + 智能吸附对齐线 + 8 向缩放旋转手柄** |
| **纯前端 `.pptx` OpenXML 双向读写** | ➖ 无 `.pptx` 导入导出 | ✖ 无法无损打开或导出标准 PowerPoint `.pptx` | ✔ **零依赖纯 TS `.pptx` 双向编解码（完整保留母版占位符、主题色、`notesSlideN.xml` 演讲者备注、隐藏页、切换过渡、时间轴动画、表格与原生 `<c:chart>` 图表）** |
| **丰富图元、SmartArt 与自动化汇报模板** | ➖ 仅基础文本与矩形 | ➖ 无数据集动态绑定与自动加页 | ✔ **16 种几何形状 + 艺术字 + 连接线 + 9 类矢量图表 + 5 类结构化智能图示 (`SmartArt`) + `${}`/`#{}` 数据集动态填充与表格超行自动克隆续页** |
| **全屏双窗演讲者提词视图与讲义 PDF** | ➖ 无演讲者放映与讲义导出 | ⚠ 有基础放映，缺独立矢量讲义 PDF 直出 | ✔ **双窗演讲者视图（下一页预览 + 提词器字号缩放 + 计时器 + 激光笔轨迹 + 画笔实时批注 + 页面跳转网格）+ 直出横向矢量 `.pdf` 与 A4 备注讲义 PDF** |

### 5.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**`@yudaocode/univer-slides` 16:9 幻灯片设计与汇报模板工作台**（左侧可折叠章节与实时矢量缩略图栏 + 中央高保真舞台与底端演讲者备注栏 + 右侧页面母版/主题色/切换过渡与动画时间轴检查器）

![yudao-univer Slides 幻灯片设计舞台](./assets/screenshots/17-slides-stage-workbench.png)

<p align="center"><b>高阶特写：全屏双窗演讲者放映视图（左侧主放映屏 + 右上「下一页图表预览」+ 右下可调字号提词器 + 顶部计时器 / 激光笔 / 实时画笔批注）</b></p>

![yudao-univer Slides 演讲者提词放映视图](./assets/screenshots/18-slides-presenter-view.png)

---

## ⑥ Boards 无限画布白板的新增（`@yudaocode/univer-boards` · `.svg / .pdf / .pptx / .csv`）

### 6.1 能力补齐与横向对比（对比 Univer 开源底座 / 通用绘图白板库）

| 能力维度 | Univer 官方开源底座 | 通用手绘白板或纯静态 Mermaid 渲染器 | `@yudaocode/univer-boards` (`1.6.218`) |
| :--- | :--- | :--- | :--- |
| **无限画布、画框泳道与团队共创** | ➖ 仅预留 `UNIVER_BOARD` 枚举，无开源实现 | ⚠ 偏自由涂鸦，缺结构化泳道、画框巡游与投票计时 | ✔ **原生挂载 `UNIVER_BOARD` + `10%–400%` 缩放平移 + 画框 (`Frame`) 联动拖拽与巡游放映 + 多泳道 (`Swimlane`) + 便签 `+1` 投票 + 研讨倒计时器 + 鹰眼小地图** |
| **五类 Mermaid 代码与原生图元双向互转** | ➖ 无 | ✖ 传统 Mermaid 仅输出不可拆解编辑的静态 SVG 图片 | ✔ **纯 TS 双向编译器：将 `flowchart (含 subgraph)` / `sequenceDiagram` / `classDiagram` / `erDiagram (含 PK/FK 与鸦爪连线)` / `mindmap` 直接解析为独立可拖拽编辑的原生节点与连接线，并支持从画布反向生成 Mermaid 代码** |
| **正交避障连接线、脑图自动布局与模型卡** | ➖ 无 | ⚠ 连线易穿过节点，缺无重叠脑图树排布与 ER 卡 | ✔ **曼哈顿正交避障路由引擎 + 无重叠平衡思维导图自动布局（支持 `Tab/Enter` 快捷增删折叠）+ UML 类图 / ER 数据库表结构卡片 + 画布内嵌表格与图表** |
| **多格式生产级矢量与演示文稿导出** | ➖ 无 | ⚠ 多仅支持位图或单格式导出 | ✔ **一键导出独立矢量 `.svg`、单页全景或「一画框一页」多页矢量 `.pdf`、将每个画框转为原生可编辑幻灯片的 `.pptx`、`.png/.jpeg` 以及便签明细 `.csv`** |

### 6.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**`@yudaocode/univer-boards` 无限画布架构与产研共创白板**（左侧画框大纲栏与浮动创作坞 + 微服务架构框 / ER 数据库模型卡 / 自动布局脑图 / 敏捷回顾投票泳道 + 右下鹰眼小地图 + 顶部画框巡游放映与研讨倒计时栏）

![yudao-univer Boards 无限画布全景工作台](./assets/screenshots/19-boards-infinite-canvas.png)

<p align="center"><b>高阶特写：Mermaid 五类架构代码与原生可编辑图元双向互转工作台（左栏实时编辑 DSL 或从画布反向生成代码 · 右栏 Sugiyama 分层自动布局预览并一键插入画布）</b></p>

![yudao-univer Boards Mermaid 双向互转工作台](./assets/screenshots/20-boards-mermaid-studio.png)

---

## ⑦ 跨端工作树可视化审阅与实时多人协同（`@yudaocode/univer-runtime-bundle`）

除六大办公引擎外，`@yudaocode/univer-runtime-bundle` 还内置了面向 **AI Agent 辅助起草审阅** 与 **私有化轻量多人协同** 的跨端底座能力：

1. **跨六端三路合并工作树与可视化变更审阅抽屉（`WorktreeManager` + `mountWorktreeReviewDrawer`）**：
   - 支持对 `'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards'` 任一文档一键拉出隔离的草稿分支（Worktree），让 AI Agent 工具集（内置 `mcp-agent-tools`）或批处理脚本在草稿分支上安全试算修改，绝不直接污染主干快照；
   - 提供开箱即用的可视化审阅抽屉 UI：以绿（新增）/ 黄（修改）/ 红（删除）卡片展示单元格、段落、版式元素、多维表记录、幻灯片页面或白板节点的 `变更前 -> 变更后` 明细，支持 **逐条勾选采纳 (`Accept`) / 退回 (`Reject`)**、三路冲突策略选择（`保留草稿 / 保留主干`）以及一键合并回主干。
2. **标准 WebSocket / 多标签页实时多人协同与离线重连同步（`createRealtimeCollabClient` + `mountCollabPresenceBar`）**：
   - 零专有后端锁定：同时支持标准 `ws://` / `wss://` 自建协同网关、浏览器原生 `BroadcastChannel` 同机多标签页零配置实时协同以及内存测试集线器；
   - 顶部右侧实时渲染在线协作者彩色头像栈、远程活动位置徽章（如 `张工 · Sheet1!B4` / `Slide 2`）与连接状态指示器；断网期间自动将本地编辑压入离线队列，重连后自动执行三路合并刷新同步。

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

# 运行全仓发包门禁校验 + 356 项 Vitest 单测 + 12 组 Playwright 真实 Chrome E2E 测试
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
import { createBrowserLoader } from 'https://cdn.jsdmirror.com/npm/@yudaocode/univer-runtime-bundle@1.6.218/browser/index.js';

const loader = createBrowserLoader(
  'https://cdn.jsdmirror.com/npm/@yudaocode/univer-runtime-bundle@1.6.218/browser/',
  {
    expectedVersion: '1.6.218',
    expectedManifestIntegrity: 'sha384-281+hLljl/4ccTJ3u168gH2+IqSoixD0v/lYbRtuJm8LR/1+T8byszM7NssGiwiI',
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
| **Vitest 单元与契约测试（356 项）** | `packages/*/src/__tests__/*.spec.ts` (`pnpm test`) | `.xlsx / .docx / .pptx / .pdf / .svg / .csv` 双向二进制往返保真（含原生透视表、扩展图表、迷你图、大纲分组、`<c:chartSpace>`、位置公式、标准加密解密）、27 类多维表字段与公式、5 类 Mermaid 双向互转、三路工作树合并、实时协同离线重连同步及 UI 无 Emoji 纯净约束 |
| **Playwright 真实 Chrome E2E（12 组）** | `e2e/01~10-*.spec.ts` (`pnpm test:e2e`) | 真实 Chrome 浏览器驱动验证六大产品线工作台渲染切换、自包含 CDN `browser/` 12 路入口动态加载、多工作表打印隔离、快照绑定保存令牌单调保护、字体严格诊断与全格式实时往返链路 |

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
