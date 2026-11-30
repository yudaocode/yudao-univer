<div align="center">

# yudao-univer

**基于开源 [Univer 1.6.2](https://github.com/dream-num/univer) 构建的企业级办公与复杂报表开源增强套件（Excel · PDF · Word）**

*补齐 **Univer 开源生态** 高阶办公与导入导出能力 · 深度拓展 **中国式复杂报表 / 物理毫米套打 / 结构化合同与红头公文** 场景*

[![License](https://img.shields.io/badge/License-Apache%202.0-2563eb.svg)](./LICENSE)
[![Version](https://img.shields.io/badge/Version-1.6.202-059669.svg)](./package.json)
[![Univer](https://img.shields.io/badge/Univer-1.6.2-274fee.svg)](https://github.com/dream-num/univer)
[![E2E](https://img.shields.io/badge/Playwright-E2E%20Verified-16a34a.svg)](./e2e)

</div>

---

## 🌟 项目背景与简介：为什么构建 `yudao-univer`？

`yudao-univer` 是 **[ruoyi-vue-pro](https://github.com/YunaiV/ruoyi-vue-pro)**（芋道 Spring Boot 快速开发平台）与 **[yudao-cloud](https://github.com/YunaiV/yudao-cloud)**（芋道 Spring Cloud 微服务平台）中 **`yudao-module-report` 企业报表模块** 的核心前端设计器与渲染引擎底座，在 **[yudao-ui-admin-vue3](https://github.com/yudaocode/yudao-ui-admin-vue3)** 与 **[yudao-ui-admin-vben](https://github.com/yudaocode/yudao-ui-admin-vben)**（覆盖 Element Plus / Ant Design Vue / Antdv-Next / Naive UI / TDesign 全端）中开箱承载 **Excel 复杂报表、Word 结构化合同公文、PDF 物理毫米票据套打** 的在线可视化设计、数据集拖拽绑定、动态预览、在线数据填报、矢量打印与多格式导入导出，同时作为零业务耦合的独立 Apache-2.0 组件包向社区开放，任何前端项目均可独立引入使用。

在企业数字化与报表中心（ERP、财务核算、供应链、政务 OA、电子合同、医疗电子病历、仓储物流面单）建设中，研发团队往往同时需要 **Excel 报表**、**Word 合同公文**、**PDF 票据套打** 三大设计器能力：

- **散装拼凑多套异构开源库的痛点**：若 Excel 用一套表格库、Word 合同用 `canvas-editor`、PDF 套打用 `pdfme`，三套异构 DOM/Canvas 引擎不仅工具栏交互割裂、快捷键与 `Ctrl+Z` 撤销栈互相冲突，在跨 `yudao-ui-admin-vue3` 与 `yudao-ui-admin-vben` 多套 UI 框架接入时，还需要把「数据集字段树、系统字典、属性检查器与前后端导入导出分流」重复开发维护多遍。
- **单一通用开源底座的场景缺口**：[Univer](https://github.com/dream-num/univer) 官方开源版提供了极其优秀的微内核、公式引擎与渲染底座，但开源仓库聚焦通用协同底座，尚未涵盖 **PDF 票据套打模块**、**纯前端 `.xlsx / .docx` 读写与分页打印**、**迷你图 / 浮动图表 / 数据透视表** 以及 **中国式父子格交叉报表、行式填报、合同修订留痕与红头骑缝章** 等本土化企业刚需。

为此，`yudao-univer` 站在 Univer 开源微内核肩膀上，采用 **100% Clean-Room 独立研发（Apache-2.0 开源协议，纯宽松协议依赖、零 GPL 传染依赖）**，补齐开源生态拼图并贯通三大核心办公引擎：

1. **① Excel 的深度优化（`@yudao/univer-sheets` · 标准 `.xlsx`）**：补齐开源版 `.xlsx / .csv / .pdf` 读写、分页打印、Sparkline 迷你图、浮动图表、2D 数据透视表与透视图、区域编辑保护锁；同时融合 **帆软 FineReport、Apache FastExcel、UReport2、Luckysheet** 的中国式复杂报表与行式在线填报特性。
2. **② PDF 的从零新增（`@yudao/univer-pdfs` · 标准 `.pdf`）**：为 Univer 开源生态新增完整的 `UNIVER_PDF` 单元引擎，吸收 **[pdfme](https://github.com/pdfme/pdfme)** 物理毫米（`mm`）套打与 `Form` 表单交互理念（双向兼容其模板 JSON），解决默认无中文字体包乱码痛点，新增标准 `AcroForm` 交互域、纯 TS TrueType 字体子集化、9 类一维/二维工业条码、电子红章与手写签批、针式打印自动剥离底图及本地静默直打桥接。
3. **③ Word 的结构化优化（`@yudao/univer-docs` · 标准 `.docx`）**：*(注：包名沿用上游 `@univerjs/docs` 命名体系，实质为完整的 **A4 分页 Word 文档与 `.docx` 引擎**)* 补齐开源版多部件 `.docx` 读写、表内公式、目录大纲与矢量打印，深度融合 **[@hufe921/canvas-editor](https://github.com/Hufe921/canvas-editor)** 在电子合同/病历领域的结构化控件与局部防删锁体验，底层落地于国际标准 **ECMA-376 OOXML `<w:sdt>`**，并拓展合同修订留痕、跨控件实时级联计算、敏感词风控标红、明细表格循环、红头版头与跨页切片骑缝章。

### 四大核心工程设计
- **🎛️ 双模按需开关（`features`）**：默认关闭增强开关时即 **100% 纯净通用 Office 编辑器**；按需开启 `features` 即刻切换为 **企业级报表 / 合同 / 套打设计器工作台**。
- **🔀 前后端双通道按次可选导入导出（`target: 'browser' | 'server'`）**：每次导入导出均支持按操作自由选择 **浏览器纯前端处理**（内置零依赖纯 TS `.xlsx / .docx / .pdf` 编解码器，纯静态环境离线可用）或 **服务端处理**（无缝委托后端 Spring Boot Apache POI / FastExcel / PDFBox），内置**导出前快照体积与保真预检、导入降级提示清单及 `*IoTargetError` 零静默降级保护**。
- **📦 首屏零负担动态按需分包（`@yudao/univer-runtime-bundle`）**：提供直观统一的 `mountDesigner({ type: 'excel' | 'word' | 'pdf' })` 入口与无框架 `Vue 3 / Vben 5` 桥接控制器，按路由动态加载对应引擎分片。
- **🛡️ 单元测试 + Playwright 真实浏览器 E2E 双重保障**：内置 36 项 Vitest 单测与 5 大套件真实 Chrome E2E 回归测试（`pnpm test:e2e`），持续守护迭代稳定性。

---

## 📦 Monorepo 子包矩阵与版本号约定

> **版本号规则**：采用标准三段式 SemVer `Major.Minor.(Patch×100 + 修订号)` 与上游版本对齐。当前 **`1.6.202`** 表示基于 **`@univerjs/*@1.6.2`** 官方开源底座构建的第 `02` 个修订版本（后续迭代依次为 `1.6.203`、`1.6.204`）。

| 对应办公文档形态 | 核心内核包 (Model / Engine / IO SPI) | 可开关工作台 UI 包 (Ribbon / Sidebar / Canvas) | 统一挂载 `type` | 开源增强项 |
| :--- | :--- | :--- | :--- | :--- |
| **📗 Excel 电子表格与复杂报表 (`.xlsx`)** | `@yudao/univer-sheets` | `@yudao/univer-sheets-ui` | `'excel'` | **26 项** |
| **📕 PDF 票据套打、表单与签批 (`.pdf`)** | `@yudao/univer-pdfs` | `@yudao/univer-pdfs-ui` | `'pdf'` | **20 项** |
| **📘 Word 分页合同与红头公文 (`.docx`)** | `@yudao/univer-docs` | `@yudao/univer-docs-ui` | `'word'` | **19 项** |
| **🔌 动态按需分包与多端宿主桥接包** | `@yudao/univer-runtime-bundle` | 输出 `excel / word / pdf` 独立 ESM 块 + `manifest.json` | `mountDesigner` | **首屏零负担** |

---

## ① 📗 Excel 的深度优化（`@yudao/univer-sheets`）

### 1.1 能力补齐与横向对比（对比 `@univerjs/sheets` 基础底座 / 帆软 FineReport / FastExcel）

| 能力维度 | `@univerjs/sheets` 通用开源底座 | 帆软 FineReport / 传统报表方案 | ⭐ `@yudao/univer-sheets` (`1.6.202`) |
| :--- | :--- | :--- | :--- |
| **现代电子表格基础体验** | ✔ 提供公式、验证、条件格式、筛选、超级表等独立包 | ⚠ 偏传统报表设计，现代协同交互较重 | ✔ **一站式预装配全套官方开源插件**（含 `Ctrl+F/H` 查找替换、结构化超级表、线程式批注评论、十字聚光灯） |
| **`.xlsx / .csv / .pdf` 导入导出** | ➖ 开源底座未内置文件编解码 | ⚠ 依赖后端服务导出，前端无法离线独立运行 | ✔ **按次可选 `browser`（零依赖纯 TS 满血含图片/数据验证/条件格式 + 直出矢量 PDF）或 `server`（POI/FastExcel）** |
| **父子格多级嵌套、交叉表与树形折叠** | ➖ 无报表模板展开机制 | ✔ 核心强项（左父格 / 上父格模型） | ✔ **双语法（`${}`/`#{}`）纵横交叉扩展 + 帆软式「左父格/上父格」多级嵌套 + 树形缩进折叠报表** |
| **分组小计、多行循环块与多栏分栏** | ➖ 无 | ✔ 经典财务/工资条/价目表能力 | ✔ **分组自动插入小计行（防下游 `=SUM` 重复统计）+ 工资条/吊牌多行 `LoopBlock` + `2~4` 栏自动分栏** |
| **斜线表头、工业条码与人民币大写** | ➖ 无 | ✔ 支持 | ✔ **单/双斜线矢量表头 + 9 类一维/二维工业条码（含 `GS1-128/DataMatrix/PDF417`）+ 原生 `=CNMONEY()` 函数** |
| **迷你图、浮动图表与 2D 透视分析** | ➖ 开源底座未内置 | ⚠ 支持图表与透视，缺单元格内迷你图 | ✔ **内置 SVG 迷你图（折线/柱状/盈亏）+ 随展开自动扩充区间的浮动图表（兼容宿主 ECharts）+ 2D 透视表 & 联动透视图** |
| **行式动态在线填报、钻取、保护锁与套打** | ➖ 无填报回写与票据套打 | ✔ 企业填报王牌场景 | ✔ **8 类填报控件 + 远程字典 SPI + 动态增删行与 `{inserted,updated,deleted}` 三态 Diff + Excel 批量导入回填 + 区域保护锁 + 剥离底图套打** |

### 1.2 实机运行对比截图

<table>
  <tr>
    <td width="50%" align="center"><b>基础底座态：<code>@univerjs/sheets</code> 纯净通用编辑态</b><br/><sub>面向通用电子表格编辑，未开启数据集扩展、斜线表头、迷你图与填报面板</sub></td>
    <td width="50%" align="center"><b>增强全开态：<code>@yudao/univer-sheets</code> 中国式复杂报表工作台</b><br/><sub>双语法数据集拖拽树 + 斜线表头 + 同值分组合并 + 钻取角标 + 迷你图 + 条码 + 联动图表 + 填报</sub></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/07-sheets-pure.png" alt="Univer Sheets 通用开源基线" /></td>
    <td><img src="./assets/screenshots/08-sheets-enhanced.png" alt="yudao-univer Sheets 复杂报表全开态" /></td>
  </tr>
  <tr>
    <td width="50%" align="center"><b>高阶特写 A：一键生成 2D 交叉数据透视表 &amp; 联动透视图</b><br/><sub>自动识别明细表头与分组合并维度，新建独立透视表工作表</sub></td>
    <td width="50%" align="center"><b>高阶特写 B：针式三联套打 + 斜向防伪水印 + 矢量打印 / 直出 PDF</b><br/><sub>支持 <code>240×140mm</code> 三联票据校准底图，打印与导出时自动剥离底图</sub></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/09-sheets-pivot.png" alt="2D 交叉数据透视表实机截图" /></td>
    <td><img src="./assets/screenshots/10-sheets-print-modal.png" alt="Sheets 针式套打与防伪水印打印预览" /></td>
  </tr>
</table>

### 1.3 Excel 优化细节一览
- **满血纯前端 `.xlsx / .csv / .pdf` 编解码**：零外部运行时依赖，纯 TS 实现多 Sheet、公式、合并、边框颜色、自定义数字格式、冻结窗格、**浮动图片（`xl/drawings/drawing1.xml`）、数据验证下拉框（`<dataValidations>`）、条件格式规则（`<conditionalFormatting>`）** 双向无损往返，并支持纯前端直出多页矢量 `%PDF-1.4`（`exportWorkbookToPdfBytes`）。
- **中国式复杂报表核心引擎**：支持 `leftParentCell / topParentCell` 多级父子格嵌套扩展、树形缩进折叠（`ToggleSheetTreeNodeCommand`）、工资条/吊牌多行循环块（`LoopBlock`）、窄长表自动拆 `2~4` 栏并重复表头、分组自动插入小计行（防总计双倍累加）、同表多子表独立展开、发货单自动补足 N 倍空白行、画布实时绿色打印分页虚线、单/双斜线矢量表头、9 类工业条码与 `=CNMONEY()` 人民币大写公式（单步 `Ctrl+Z` 原子还原模板）。
- **BI 分析、行式填报与 AI 助手**：内置 Sparklines 微图表、可拖拽联动浮动图表、2D 交叉透视表与透视图、单元格点击 `↗` 下钻联动、8 类高阶填报控件（单选/开关/级联/图片/金额 + 远程字典）、填报动态插删明细行 + 上传本地 Excel 自动映射回填 + 三态变更集提取、单元格区域保护锁、大数据分页切片预览、历史版本时光机与 `ISheetAiCopilotAdapter` 智能公式/建表插槽。

---

## ② 📕 PDF 的从零新增（`@yudao/univer-pdfs`）

### 2.1 能力补齐与横向对比（对比 Univer 开源底座 / `pdfme`）

| 能力维度 | Univer 官方开源底座 | `pdfme` (`@pdfme/ui`, MIT) | ⭐ `@yudao/univer-pdfs` (`1.6.202`) |
| :--- | :--- | :--- | :--- |
| **微内核统一性与架构集成** | ➖ 开源仓暂未包含 PDF 模块 | ⚠ 独立异构 UI，无统一命令撤销栈 | ✔ **基于 `@univerjs/core` 原生构建 `UNIVER_PDF`**，共享 Ribbon、侧栏、`Ctrl+Z/Y` 与多版本时光机 |
| **物理毫米标尺、三联单与剥离底图** | ➖ 无 | ⚠ 支持 `mm` 与底图，缺导出剥离底图模式 | ✔ **`0.01mm/pt` 双轴标尺、磁吸参考线、`240×140mm` 针式三联预设、底图校准 & 导出自动剥离底图** |
| **交互式表单填报与标准 `AcroForm`** | ➖ 无 | ⚠ 支持网页 `Form` 态，导出拍平为静态文本 | ✔ **同时支持网页 `mode: 'form'` 填报 + 导出标准可交互 `AcroForm` PDF 域及回传解析表单键值** |
| **中文防乱码、自动缩字与 TTF 子集化** | ➖ 无 | ✖ **默认西文字体下中文显示为豆腐块**（需配 10MB+ 字体包） | ✔ **免字体包高清混合直出 + CID 零体积矢量中文 + 纯 TS TrueType 字形子集化（体积减 ~99%，支持 `Ctrl+F` 搜索）+ 溢出自动缩字** |
| **工业条码、动态跨页表与红章签批** | ➖ 无 | ⚠ 有表格/条码，无电子红章与自由手写签批 | ✔ **9 类一维/二维工业条码（含 `GS1-128/DataMatrix/PDF417`）+ 原生 `SVG` + 自动跨页明细表 + 电子红章 + 手写 `INK` 签批** |
| **批量合并、静默直打与生态兼容** | ➖ 无 | ⚠ 无前后端分流与本地硬件静默打印桥 | ✔ **与 `pdfme` JSON 双向无损互转 + 百单连续批量合并 + 按次选 `browser/server` + Lodop/QZ-Tray 静默打印桥 + AI 面单生成** |

### 2.2 实机运行对比截图

<table>
  <tr>
    <td width="50%" align="center"><b>社区标杆参考：<code>@pdfme/ui</code> 默认状态实拍</b><br/><sub>毫米坐标排版清晰，但未挂载大体积中文字体包时中文变「豆腐块」，且不含电子红章与手写签批工具</sub></td>
    <td width="50%" align="center"><b>自研全开态：<code>@yudao/univer-pdfs</code> 毫米套打 + 表单 + 签批工作台</b><br/><sub>0.01mm 标尺 + 数据集拖拽 + 动态跨页表 + 9类工业条码 + 电子红章 + 手写 INK 签批 + pdfme 双向互转</sub></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/12-pdfs-pdfme.png" alt="pdfme 默认中文渲染与能力对照" /></td>
    <td><img src="./assets/screenshots/02-pdfs-enhanced.png" alt="yudao-univer PDFs 毫米套打全开态" /></td>
  </tr>
  <tr>
    <td width="50%" align="center"><b>按需极简态：关闭套打特性后的纯阅读签批界面</b><br/><sub>按需渐进增强，普通审阅场景保持清爽的高亮、印章与手写批注工具栏</sub></td>
    <td width="50%" align="center"><b>高阶特写：免大字体包中文零乱码导出 + 针式套打自动剥离底图</b><br/><sub>设计时垫预印红联发票对准毫米位置，导出/打印时自动剥离底图仅输出套打文字层</sub></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/01-pdfs-pure.png" alt="PDFs 纯签批阅读态" /></td>
    <td><img src="./assets/screenshots/03-pdfs-preview-modal.png" alt="PDFs 中文零乱码导出与剥离底图预览" /></td>
  </tr>
</table>

### 2.3 PDF 新增细节一览
- **物理毫米套打与 `pdfme` 双向互转**：`mm / pt` 实时切换标尺、磁吸对齐、8 向缩放与任意角度旋转、左侧多页缩略图蓝色视口联动框、针式连续纸与热敏小票预设、`excludeBasePdfOnExport` 自动剥离底图，以及标准 `pdfme` JSON 双向无损适配器。
- **双层交互表单闭环（网页 `Form` 态 + 原生 `AcroForm`）**：支持文本框、复选框、单选组、下拉框在画布原地勾选填写（`getFormValues / fillFormValues`），并可导出带标准 `PDFTextField / PDFCheckBox / PDFRadioGroup / PDFDropdown` 交互域的 PDF 文件，外部阅读器填写保存后可通过 `extractAcroFormValuesFromPdfBytes` 自动解析提取。
- **纯 TS TrueType 字体子集化、9 类工业码与批量静默打印**：内置纯 TS `sfnt` 字形子集裁剪引擎（零 `fontkit` 依赖，支持复合字形递归解析与 `ToUnicode` CMap 可检索矢量中文）、`autoFitFontSize` 溢出自动缩字、跨页自动切分并重复表头的动态明细表、原生 `SVG` 图元、电子印章、荧光高亮、手写贝塞尔轨迹（`INK`）、9 种工业条码（`CODE128 / EAN13 / EAN8 / UPC / CODE39 / ITF14 / GS1-128 / DataMatrix ECC200 / PDF417`）、`exportBatchPdfBytes` 百单连续合并导出、`createHttpSilentPrintAdapter` 本地静默直打桥接与 `IPdfAiCopilotAdapter` 智能票据模板生成。

---

## ③ 📘 Word 的结构化优化（`@yudao/univer-docs` · 标准 `.docx` 引擎）

> 💡 **关于命名说明**：上游 Univer 将电子表格命名为 `sheets`、将分页文字处理文档命名为 `docs`（`@univerjs/docs`）。为保持插件生态命名一致，本包命名为 `@yudao/univer-docs`，其本质即是 **完整的 Microsoft Word 分页文档（`.docx`）结构化合同与红头公文引擎**；在 `@yudao/univer-runtime-bundle` 统一挂载入口中直接使用更直观的 `type: 'word'`。

### 3.1 能力补齐与横向对比（对比 `@univerjs/docs` 基础底座 / `canvas-editor`）

| 能力维度 | `@univerjs/docs` 通用开源底座 | `@hufe921/canvas-editor` (MIT) | ⭐ `@yudao/univer-docs` (`1.6.202`) |
| :--- | :--- | :--- | :--- |
| **标准 Word `.docx` 双向读写** | ➖ 开源底座未内置 `.docx` 编解码 | ⚠ 采用私有 JSON 契约，三方转换易丢控件锁 | ✔ **按次可选 `browser`（纯 TS 多部件 `.docx` 保留 `<w:sdt>`/修订/脚注/多栏/奇偶页眉，零降级）或 `server`（POI/poi-tl）** |
| **7 类结构化业务控件与画布弹窗** | ➖ 底层预留 `SDT` 接口，未暴露业务 UI | ✔ 核心强项（文本/日期/单多选/数值控件） | ✔ **完整激活原生 `<w:sdt>`：支持文本、日期、下拉、复选、行内平铺单选 `◉/○`、多选、上下限数值域 7 类控件与画布浮层** |
| **4 级防篡改锁、敏感词标红与实时联动** | ➖ 无业务校验与联动配置 | ⚠ 支持局部防删锁与取值，需业务侧自写联动 | ✔ **OOXML 4 级锁 + `highlightRules` 敏感词自动红底预警 + `computedExpr` 跨控件实时计算 + `visibleIf` 条款动态显隐恢复** |
| **法务合同「修订留痕（Track Changes）」** | ➖ 提供线程评论，无行内增删留痕 | ⚠ 无原生 OOXML `<w:ins>/<w:del>` 双向往返 | ✔ **行内绿底插入线 `<w:ins>` / 红底删除线 `<w:del>` + 逐条/全篇接受或拒绝修订 + 微软 Word `.docx` 原生互通** |
| **明细表格/段落循环、TOC 与表内公式** | ➖ 无模板数据循环与表内公式 | ⚠ 有目录树，缺动态表格循环与大写金额公式 | ✔ **`0/1/200+` 行表格克隆（含 `w:tblHeader` 跨页表头）+ 段落循环 + `TOC` 章节目录跳转 + `=SUM(ABOVE)/CNMONEY` 表内公式** |
| **红头公文、跨页切片骑缝章与直出 PDF** | ➖ 无套打与 PDF 导出 | ⚠ Canvas 转位图打印 | ✔ **政务红头双红线版头 + 法务左侧行号 + 手写落款签名板 + 免弹窗纯前端直出 `[i/N]` 精确切片跨页矢量骑缝章 PDF** |

### 3.2 实机运行对比截图

<table>
  <tr>
    <td width="50%" align="center"><b>社区标杆参考：<code>@hufe921/canvas-editor</code> 结构化合同引擎</b><br/><sub>结构化括号域控件与局部防删锁设计优秀，采用独立 Canvas 私有 JSON 体系</sub></td>
    <td width="50%" align="center"><b>自研全开态：<code>@yudao/univer-docs</code> 原生 Word <code>&lt;w:sdt&gt;</code> 合同工作台</b><br/><sub>7类彩色语义控件 + 画布日历/下拉弹窗 + 4级保护锁 + 实时联动公式 + 修订留痕 + 明细表格行循环</sub></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/13-docs-canvaseditor.png" alt="canvas-editor 结构化合同对照" /></td>
    <td><img src="./assets/screenshots/05-docs-enhanced.png" alt="yudao-univer Docs 结构化合同全开态" /></td>
  </tr>
  <tr>
    <td width="50%" align="center"><b>基础底座态：<code>@univerjs/docs</code> 纯净流式文档编辑态</b><br/><sub>通用富文本分页排版，未开启结构化控件面板、局部防删锁与数据集套打</sub></td>
    <td width="50%" align="center"><b>高阶特写：政务/集团红头双红线版头 + 斜向防伪水印 + 真流式套打</b><br/><sub>支持一键导出标准 <code>.docx</code> 或直接合成带跨页切片矢量骑缝章的正式归档 PDF</sub></td>
  </tr>
  <tr>
    <td><img src="./assets/screenshots/04-docs-pure.png" alt="Univer Docs 通用开源纯净态" /></td>
    <td><img src="./assets/screenshots/06-docs-redheader-modal.png" alt="Docs 红头公文与防伪水印套打预览" /></td>
  </tr>
</table>

### 3.3 Word 优化细节一览
- **原生 OOXML `<w:sdt>` 7 类结构化控件与防篡改风控**：激活 `@univerjs/core` 底层 `CustomRangeType.SDT` 并实现完整命令撤销栈，支持 `sdtLocked / sdtContentLocked` 等 4 级锁定、严格 `mode: 'view'` 只读封锁、`validateForm()` 缺失项定位、`getFormValues()` 表单提取，以及命中“无限连带 / 违约 / 危急值”等规则时自动红底加粗预警（`highlightRules`）。
- **填报态实时级联计算与法务修订留痕**：支持 `computedExpr`（修改单价或数量控件时毫秒级级联重算总价与人民币大写控件）和 `liveVisibleIf`（切换选项时动态隐藏与无损恢复条件条款）；支持政企法务审阅刚需的 `Track Changes` 修订留痕（`<w:ins> / <w:del>` 增删对比、逐条接受/拒绝，导出后用微软 Word 打开仍保留原生修订记录）及线程式协同批注。
- **满血 `.docx` 与切片骑缝章 `.pdf` 双引擎直出**：纯 TS 零依赖 `.docx` 完整支持 `<w:sdt>`、表格、图片、分页符、修订留痕、脚注/尾注（`footnotes.xml`）、多栏排版（`<w:cols>`）与首页/奇偶页独立页眉页脚；`exportDocToPdfBytes` 纯前端直接编译输出带红头双红线版头、左侧法务行号与按页等分切片矢量骑缝红章的 `%PDF-1.4` 归档文件，并内置 `IDocAiCopilotAdapter` 法务条款风控审查。

---

## 🚀 快速上手与统一接入指南

### 1. 本地运行六态工作台与自动化测试

```bash
# 安装依赖
pnpm install

# 启动本地六态全功能交互工作台 (http://localhost:5188)
# 支持同屏体验 Excel / PDF / Word 的「纯净通用态」与「企业增强态」
pnpm dev

# 构建全部 7 个 npm 子包 (ESM + CJS + .d.ts + CSS + manifest.json)
pnpm build

# 运行全仓 TypeScript 类型检查 + 36 项 Vitest 单测 + Playwright 真实浏览器 E2E 测试
pnpm typecheck
pnpm test
pnpm test:e2e
```

### 2. 通过 `@yudao/univer-runtime-bundle` 统一挂载三端（Vue 3 / React / Vben 5 通用）

无论是 Element Plus、Ant Design Vue、Naive UI 还是 TDesign 宿主，均只需 ~25 行代码按需动态加载指定引擎，首屏零包体积负担：

```ts
import { mountDesigner } from '@yudao/univer-runtime-bundle';

const handle = await mountDesigner(containerEl, {
  type: 'word',                  // 'excel' | 'word' | 'pdf' 直观统一的三端类型
  mode: 'workbench',             // 'workbench' (带左右设计面板) | 'canvas' (仅画布) | 'form' | 'view'
  placeholderSyntax: 'hash',     // 支持 #{set.field} 或 ${set.field}
  defaultIoTarget: 'auto',       // 支持按操作切换浏览器本地或服务端处理
  snapshot: initialSnapshot,
  datasets: await fetchReportDatasets(),
  dicts: await fetchSystemDicts(),
  onSave: async (nextSnapshot) => {
    await saveTemplateToBackend(nextSnapshot);
  },
});

// 按操作显式选择「浏览器本地处理」或「服务端处理」（若显式选 server 但未注入后端钩子将直接抛错，零静默降级）：
const docxBytes = await handle.exportFile({ format: 'docx', target: 'browser' });
const pdfBytes  = await handle.exportFile({ format: 'pdf',  target: 'browser' });
```

### 3. 按子包独立引入（精细化定制场景）

- **Excel 报表套件**：`@yudao/univer-sheets` + `@yudao/univer-sheets-ui`（含 `@yudao/univer-sheets/facade`）
- **PDF 套打签批套件**：`@yudao/univer-pdfs` + `@yudao/univer-pdfs-ui`（含 `@yudao/univer-pdfs/facade`）
- **Word 合同公文套件**：`@yudao/univer-docs` + `@yudao/univer-docs-ui`（含 `@yudao/univer-docs/facade`）

---

## 🛡️ 自动化质量门禁（Unit + E2E）

| 测试层级 | 目录位置 | 覆盖范围 |
| :--- | :--- | :--- |
| **Vitest 单元与契约测试** | `packages/*/src/__tests__/*.spec.ts` | `.xlsx / .docx / .pdf` 二进制往返保真、父子格与树形展开、填报三态 Diff、修订留痕偏移、`AcroForm` 读写、TTF 字体子集化、9 类工业条码编码、产物纯净度检查 |
| **Playwright 端到端测试** | `e2e/01~04-*.spec.ts` | 真实 Chrome 浏览器驱动验证六态工作台切换、按需 `features` 动态开关、双通道 IO 零静默回退拦截、三端实时导出与 AI 助手链路 |

---

## 🔗 芋道生态完整报表全栈体系

`yudao-univer` 已与芋道前后端仓库深度协同，提供从「SQL/API 数据集管理 → Excel / Word / PDF 在线可视化报表设计 → 参数筛选查询、在线填报与盖章套打导出」的开箱即用闭环：

- **Spring Boot 单体后端（含 `yudao-module-report` 报表引擎）**：[https://github.com/YunaiV/ruoyi-vue-pro](https://github.com/YunaiV/ruoyi-vue-pro)
- **Spring Cloud 微服务后端（含 `yudao-module-report` 报表服务）**：[https://github.com/YunaiV/yudao-cloud](https://github.com/YunaiV/yudao-cloud)
- **Vue 3 + Element Plus 前端后台（内置 Excel / Word / PDF 报表设计器与查看器）**：[https://github.com/yudaocode/yudao-ui-admin-vue3](https://github.com/yudaocode/yudao-ui-admin-vue3)
- **Vben 5 多 UI 矩阵前端后台（Antd / Antdv-Next / Ele / Naive / TDesign 五端集成 Excel / Word / PDF 报表设计器）**：[https://github.com/yudaocode/yudao-ui-admin-vben](https://github.com/yudaocode/yudao-ui-admin-vben)

---

## ⚖️ 开源协议与致谢声明

1. **开源协议**：本仓库全部代码基于 **[Apache License 2.0](./LICENSE)** 开源发布，商业友好，详见 [LICENSE](./LICENSE) 与 [NOTICE](./NOTICE)。
2. **生态致谢与合规声明**：
   - 衷心感谢 [Univer](https://github.com/dream-num/univer) 开源社区提供的高水准微内核与基础办公插件底座（Apache-2.0）；本项目运行时仅包含宽松协议开源库（`pdfjs-dist` Apache-2.0、`pdf-lib` MIT、`qrcode` MIT、`jsbarcode` MIT）。
   - 产品交互体验与标准实现吸收参考了 [pdfme](https://github.com/pdfme/pdfme)（MIT）、[@hufe921/canvas-editor](https://github.com/Hufe921/canvas-editor)（MIT）、[Apache FastExcel](https://github.com/fast-excel/fastexcel)（Apache-2.0）、[UReport2](https://github.com/youseries/ureport)（Apache-2.0）以及帆软 FineReport 等中国式报表公开设计理念。**全仓源码 100% Clean-Room 独立编写，无任何 GPL/AGPL 传染性依赖，可安心用于商业与开源项目**。
   - **Univer** 为上海梦数科技有限公司（DreamNum Co., Ltd.）的项目名称或注册商标，本项目由芋道开源社区（`yudaocode`）独立研发维护。
