<div align="center">

# yudao-univer

**基于开源 [Univer 1.6.2](https://github.com/dream-num/univer) 构建的企业级全栈办公与复杂报表开源增强套件（Excel · Word · Slides · Bases · Boards · PDF）**

*补齐 **Univer 开源生态** 六大办公产品矩阵、纯前端多格式双向读写、工作树可视化审阅与实时多人协同 · 深度拓展 **中国式复杂报表 / 物理毫米套打 / 结构化合同公文 / 多维项目管理 / 自动化汇报演示 / 架构白板** 场景*

[![License](https://img.shields.io/badge/License-Apache%202.0-2563eb.svg)](./LICENSE)
[![Version](https://img.shields.io/badge/Version-1.6.217-059669.svg)](./package.json)
[![Univer](https://img.shields.io/badge/Univer-1.6.2-274fee.svg)](https://github.com/dream-num/univer)
[![E2E](https://img.shields.io/badge/Playwright-E2E%20Verified-16a34a.svg)](./e2e)

</div>

---

## 项目背景与简介：为什么构建 `yudao-univer`？

`yudao-univer` 是 **[ruoyi-vue-pro](https://github.com/YunaiV/ruoyi-vue-pro)**（芋道 Spring Boot 快速开发平台）与 **[yudao-cloud](https://github.com/YunaiV/yudao-cloud)**（芋道 Spring Cloud 微服务平台）中 **`yudao-module-report` 企业报表模块** 的核心前端设计器与渲染引擎底座，在 **[yudao-ui-admin-vue3](https://github.com/yudaocode/yudao-ui-admin-vue3)** 与 **[yudao-ui-admin-vben](https://github.com/yudaocode/yudao-ui-admin-vben)**（覆盖 Element Plus / Ant Design Vue / Antdv-Next / Naive UI / TDesign 全端）中开箱承载 **Excel 复杂报表、Word 结构化合同公文、PDF 物理毫米票据套打** 的在线可视化设计、数据集拖拽绑定、动态预览、在线数据填报、矢量打印与多格式导入导出，同时作为零业务耦合的独立 Apache-2.0 组件包向社区开放，任何前端项目均可独立引入使用。

在企业数字化与报表中心（ERP、财务核算、供应链、政务 OA、电子合同、医疗电子病历、仓储物流面单）建设中，研发团队往往同时需要 **Excel 报表**、**Word 合同公文**、**PDF 票据套打** 三大设计器能力：

- **散装拼凑多套异构开源库的痛点**：若 Excel 用一套表格库、Word 合同用 `canvas-editor`、PDF 套打用 `pdfme`，三套异构 DOM/Canvas 引擎不仅工具栏交互割裂、快捷键与 `Ctrl+Z` 撤销栈互相冲突，在跨 `yudao-ui-admin-vue3` 与 `yudao-ui-admin-vben` 多套 UI 框架接入时，还需要把「数据集字段树、系统字典、属性检查器与前后端导入导出分流」重复开发维护多遍。
- **单一通用开源底座的场景缺口**：[Univer](https://github.com/dream-num/univer) 官方开源版提供了极其优秀的微内核、公式引擎与渲染底座，但开源仓库聚焦通用协同底座，尚未涵盖 **PDF 票据套打模块**、**纯前端 `.xlsx / .docx` 读写与分页打印**、**迷你图 / 浮动图表 / 数据透视表** 以及 **中国式父子格交叉报表、分版子表、行式填报、合同修订留痕、电子病历专科公式与红头骑缝章** 等本土化企业刚需。

为此，`yudao-univer` 站在 Univer 开源微内核肩膀上，严格遵循 `@univerjs/design` 原生极简视觉规范，采用 **100% Clean-Room 独立研发（Apache-2.0 开源协议，纯宽松协议依赖、零 GPL 传染依赖）**，补齐开源生态拼图并贯通三大核心办公引擎：

1. **① Excel 的深度优化（`@yudaocode/univer-sheets` · 标准 `.xlsx / .xls / .docx / .pdf`）**：补齐开源版满血 `.xlsx / .xls / .csv / .pdf` 与工作表转 `.docx` 读写、4 种缩放打印模式、折线/柱形/盈亏迷你图、**45 类全量矢量图表与独立图表工作表**、11 种聚合数据透视表（含计算字段与下钻）与透视图、浮动切片器与日期时间线、`1..8` 级行列分级大纲、公式审计/引用追踪/单变量目标求解、条件格式优先级 `Stop-If-True` 与独立协作筛选视图、工作簿结构锁；同时深度融合中国式复杂报表（左/上父格多级嵌套、自定义分桶重分组、分版并排子表、主子嵌套与平铺循环块、交互式顶部查询筛选栏、`=CNMONEY / =SEQ / =CASE / =DBSUM / =MOM / =YOY / =RATIO / =RANK / =PAGESUM / =PAGENUM / =JSON / =CHN` 全量报表与物理页级统计函数、动态条件新值映射与条件分页、20 类填报控件与唯一性校验）。
2. **② PDF 的从零新增（`@yudaocode/univer-pdfs` · 标准 `.pdf`）**：为 Univer 开源生态新增完整的 `UNIVER_PDF` 单元引擎，支持导入 PDF 原生文字层提取与原位编辑替换、五类审阅批注线程、双版本差异比对、`REDACTION` 永久涂黑与元数据脱敏、页面旋转裁切合并拆分、`/OCProperties` 可选内容图层、多级书签 `/Outlines` 与 Bates 编号、已有 `AcroForm` 逆向解析与 `XFDF/FDF` 表单读写、结构化转 Word/Excel 与双模 OCR 注入、PDF/A-1b 归档与 PDF/UA 无障碍合规；全面融合 **[pdfme](https://github.com/pdfme/pdfme)** 物理毫米（`mm`）套打与模板双向互转（含圈选椭圆标记 `circleMark`、安全多变量替换、动态增高自动跨页、格式化日期时间、JPEG EXIF 方向自动校正、**13 类一维/二维工业条码含 `NW7 / JapanPost / GS1-DataMatrix` 等比居中**、免字体包中文高清渲染与纯 TS TTF 子集化、本页小计与尾页总计、电子红章与 SHA-256 验签）。
3. **③ Word 的结构化优化（`@yudaocode/univer-docs` · 标准 `.docx / .doc / .rtf / .odt` 引擎）**：*(注：包名沿用上游 `@univerjs/docs` 命名体系，实质为完整的 **A4 分页 Word 文档与 `.docx` 引擎**)* 补齐开源版多部件 `.docx`（含原生 `<c:chartSpace>` 图表、可计算内嵌迷你表格、斜线表头与 `=SUM(ABOVE)` 位置公式）及旧版 `.doc / RTF / ODT` 双向读写、画布提示块/引用块/10 语言高亮代码块实时装饰与 `/` 快捷插入菜单、通用 LaTeX 数学公式引擎、底端实时脚注尾注栏；深度融合 **[@hufe921/canvas-editor](https://github.com/Hufe921/canvas-editor)** 结构化合同与电子病历体验，底层落地于 **ECMA-376 OOXML `<w:sdt>`**（支持多级级联选择 `cascader`、声明式跨控件 `Cascade` 级联规则、命名局部子区域 `Area` 权限隔离、文档角标签章与行内徽章、修订留痕与切片跨页骑缝章）。
4. **④ Bases 多维关系表格的新增（`@yudaocode/univer-bases` · `.xlsx / .csv`）**：基于原生 `UNIVER_BASE` 构建多表关系型数据库工作台，覆盖 27 种字段类型（含跨表双向关联 `link`、关联查找 `lookup`、多维汇总 `rollup`、计数与递归公式引擎），内置 **表格、看板、日历、画廊、带前置依赖连线的甘特图与时间轴、表单收集及数据仪表盘** 7 大交互视图，支持多表 `.xlsx` 与 `.csv` 双向无损导入导出。
5. **⑤ Slides 演示文稿的新增（`@yudaocode/univer-slides` · 标准 `.pptx / .pdf`）**：基于原生 `UNIVER_SLIDE` 构建 `16:9 / 4:3` 幻灯片设计与放映引擎，支持纯前端 `.pptx` OpenXML 双向读写（保留母版版式、主题色、演讲者备注、切换过渡、时间轴动画、表格与原生 `<c:chart>` 图表）、`${}`/`#{}` 数据集自动化汇报分页克隆、矢量 PDF 与讲义直出，以及带提词器、计时器、激光笔与画笔批注的全屏演讲者视图。
6. **⑥ Boards 无限画布白板的新增（`@yudaocode/univer-boards` · `.svg / .pdf / .pptx / .csv`）**：基于原生 `UNIVER_BOARD` 构建无限缩放平移协作白板，涵盖画框（Frame）、泳道、共创投票便签、正交避障智能连接线、无重叠自动布局思维导图、ER/UML 实体模型卡，内置 **5 类 Mermaid 代码（流程图 / 时序图 / 类图 / ER 图 / 脑图）与原生可编辑图元双向互转引擎**，支持一键导出矢量 SVG、多页画框 PDF、原生可编辑 `.pptx` 与 CSV。

### 四大核心工程设计
- **双模按需开关（`features`）**：默认关闭增强开关时即 **100% 纯净通用 Office 编辑器**；按需开启 `features` 即刻切换为 **企业级报表 / 合同 / 套打设计器工作台**。
- **前后端双通道按次可选导入导出（`target: 'browser' | 'server'`）**：每次导入导出均支持按操作自由选择 **浏览器纯前端处理**（内置零依赖纯 TS `.xlsx / .docx / .pdf` 编解码器，离线可用）或 **服务端处理**（无缝委托后端 Spring Boot Apache POI / FastExcel / PDFBox），内置**导出前快照体积与保真预检、导入降级提示清单及 `*IoTargetError` 零静默降级保护**。
- **首屏零负担动态按需分包与协同审阅底座（`@yudaocode/univer-runtime-bundle`）**：提供直观统一的 `mountDesigner({ type: 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards' })` 入口、12 路自包含 CDN 浏览器入口、无框架 `Vue 3 / Vben 5` 桥接控制器、**智能草稿工作树（Worktree）三路合并与逐项可视化变更审阅抽屉**，以及 **标准 WebSocket / 多标签页实时多人协同与离线重连自动同步状态栏**。
- **单元测试 + Playwright 真实浏览器 E2E 双重保障**：内置全量 Vitest 单测与 5 大套件真实 Chrome E2E 回归测试（`pnpm test:e2e`），持续守护迭代稳定性。

---

## Monorepo 子包矩阵与版本号约定

> **版本号规则**：采用标准三段式 SemVer `Major.Minor.(Patch×100 + 修订号)` 与上游版本对齐。当前 **`1.6.217`** 表示基于 **`@univerjs/*@1.6.2`** 官方开源底座构建的第 `15` 个修订版本（后续迭代依次为 `1.6.218`、`1.6.219`）。

| 对应办公文档形态 | 核心内核包 (Model / Engine / IO SPI) | 可开关工作台 UI 包 (Ribbon / Sidebar / Canvas) | 统一挂载 `type` | 开源增强项 |
| :--- | :--- | :--- | :--- | :--- |
| **Excel 电子表格与复杂报表 (`.xlsx / .xls / .xml`)** | `@yudaocode/univer-sheets` | `@yudaocode/univer-sheets-ui` | `'excel'` | **原生透视表/扩展图表/迷你图/分组/形状往返 + 复杂报表** |
| **PDF 票据套打、书签图层、加密与合规签批 (`.pdf`)** | `@yudaocode/univer-pdfs` | `@yudaocode/univer-pdfs-ui` | `'pdf'` | **书签大纲/图层树/跨页查找替换/标准口令加密 + 套打** |
| **Word 分页合同、画布富块、内嵌表与公文 (`.docx / .md`)** | `@yudaocode/univer-docs` | `@yudaocode/univer-docs-ui` | `'word'` | **画布提示/代码块 + `/` 菜单 + 原生图表/计算表 + `<w:sdt>`** |
| **Bases 多维关系表与项目协同库 (`.xlsx / .csv`)** | `@yudaocode/univer-bases` | `@yudaocode/univer-bases-ui` | `'bases'` | **27 种字段 + 关联查找汇总公式 + 6 大视图与数据仪表盘** |
| **Slides 幻灯片演示文稿与动态汇报 (`.pptx / .pdf`)** | `@yudaocode/univer-slides` | `@yudaocode/univer-slides-ui` | `'slides'` | **纯 TS `.pptx` 双向读写 + 模板跨页克隆 + 演讲者放映** |
| **Boards 无限画布白板与架构建模 (`.svg / .pdf / .pptx`)** | `@yudaocode/univer-boards` | `@yudaocode/univer-boards-ui` | `'boards'` | **无限画布 + 脑图自动布局 + 5 类 Mermaid 双向互转** |
| **跨单元协同、工作树审阅、动态分包与多端宿主桥接包** | `@yudaocode/univer-runtime-bundle` | 输出 6 大按需分包 + 12 路 CDN 自包含包 + Worktree 审阅抽屉 + 实时协同状态栏 | `mountDesigner` | **首屏零负担 + 六端统一生命周期与协同底座** |

---

## ① Excel 的深度优化（`@yudaocode/univer-sheets`）

### 1.1 能力补齐与横向对比（对比 `@univerjs/sheets` 基础底座 / 帆软 FineReport / UReport2）

| 能力维度 | `@univerjs/sheets` 通用开源底座 | 帆软 FineReport / UReport2 等报表方案 | `@yudaocode/univer-sheets` (`1.6.217`) |
| :--- | :--- | :--- | :--- |
| **现代电子表格基础体验** | ✔ 提供公式、验证、条件格式、筛选、超级表等独立包 | ⚠ 偏传统报表设计，现代协同交互较重 | ✔ **一站式预装配官方插件 + 条件格式优先级 `Stop-If-True` + 独立协作筛选视图 + 按色排序 + `1..8` 级行列大纲 + 区域去重分列** |
| **`.xlsx / .xls / .docx / .pdf / .json` 读写** | ➖ 开源底座未内置文件编解码 | ⚠ 强依赖后端导出，前端无法离线独立运行 | ✔ **按次可选 `browser`（纯 TS 满血 `.xlsx`、旧版 `.xls` 双向读写、工作表转 `.docx`、直出矢量 `.pdf` 与迁移包）或 `server`** |
| **父子格嵌套、分桶重分组、并排子表与树形折叠** | ➖ 无报表模板展开机制 | ✔ 核心强项（左/上父格与分版报表） | ✔ **双语法（`${}`/`#{}`）纵横交叉扩展 + 左/上父格嵌套 + 自定义区间分桶重分组 + 分版并排子表（`zoneId`）+ 树形缩进折叠** |
| **分组小计、循环块、查询筛选栏与条件分页** | ➖ 无 | ✔ 经典财务/工资条/动态条件属性能力 | ✔ **交互式顶部 7 类查询筛选栏 + 主子嵌套 `LoopBlock` + 横向平铺分栏 + 动态条件改写新值/样式/超链接/前后强制换页** |
| **报表、同比环比与物理页级统计函数库** | ➖ 仅通用 Excel 函数 | ✔ 内置 `SEQ / DBSUM` 与页级汇总 | ✔ **原生支持 `=CNMONEY / =SEQ / =CASE / =DBSUM / =MOM / =YOY / =RATIO / =RANK / =PAGESUM / =PAGENUM / =JSON / =CHN` + 公式审计与单变量求解** |
| **迷你图、45 类全量矢量图表、透视与切片器** | ➖ 开源底座未内置 | ⚠ 有图表与透视，缺迷你图与现代切片器 | ✔ **折线/柱形/盈亏迷你图 + 45 类全量图表（含独立图表工作表、趋势线、对数轴）+ 11 种聚合透视表（含计算字段下钻）+ 浮动切片器与时间线** |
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

## ② PDF 的从零新增（`@yudaocode/univer-pdfs`）

### 2.1 能力补齐与横向对比（对比 Univer 开源底座 / `pdfme`）

| 能力维度 | Univer 官方开源底座 | `pdfme` (`@pdfme/ui` / `@pdfme/schemas`, MIT) | `@yudaocode/univer-pdfs` (`1.6.217`) |
| :--- | :--- | :--- | :--- |
| **微内核统一性与原生文字编辑** | ➖ 开源仓暂未包含 PDF 模块 | ⚠ 仅叠加图层，无法编辑底图既有文字与页面 | ✔ **原生构建 `UNIVER_PDF` + 底图原生文字层提取与原位替换 + 页面旋转裁切合并拆分 + `/OCProperties` 图层 + 多级书签与 Bates 编号** |
| **物理毫米标尺、硬件偏移补偿与剥离底图** | ➖ 无 | ⚠ 支持 `mm` 与底图，缺硬件进纸补偿与剥离底图 | ✔ **`0.01mm/pt` 标尺、`240×140mm` 三联单预设、导出自动剥离底图、针式硬件 `X/Y (mm)` 偏移补偿与 `1mm/10mm` 校准测试尺 PDF** |
| **动态排版、多变量安全替换与跨页表** | ➖ 无 | ✔ 支持多变量文本与动态增高，缺发票本页小计 | ✔ **多变量安全键值替换 + `overflow: 'expand'` 动态增高跨页 + JPEG EXIF `1..8` 方向自动校正 + 跨页表「本页小计 + 尾页总计」** |
| **全表单图元、圈选标记与 `AcroForm` 双向** | ➖ 无 | ⚠ 支持网页填报与圈选，无已有 PDF 表单逆向解析 | ✔ **完整支持复选/单选/下拉/圈选椭圆标记 (`circleMark`)/格式化日期时间/手写签名 + 已有 `AcroForm` 逆向导入与 `XFDF/FDF` 数据读写** |
| **中文防乱码、转文档提取与合规归档** | ➖ 无 | ✖ **默认西文字体下中文显示为豆腐块** | ✔ **免字体包高清直出 + 纯 TS TTF 子集化 + 结构化转 `.docx/.xlsx` + 双模 OCR 注入 + `REDACTION` 涂黑脱敏 + PDF/A-1b & PDF/UA 合规** |
| **13 类工业条码、红章签批与批处理管线** | ➖ 无 | ⚠ 有条码，无红章签批、双版本比对与批处理 | ✔ **13 类一维/二维条码（含 `NW7/JapanPost/GS1-DataMatrix` 二维等比居中）+ 双 PDF 差异比对 + 动作批处理管线 + 电子红章与 SHA-256 验签** |

### 2.2 实机超清运行截图（2880×1800 Retina 采样，点击图片可查看原图）

**自研全开态：`@yudaocode/univer-pdfs` 物理毫米套打、交互表单与电子签批工作台**（左侧视口联动缩略图与数据集拖拽树 + 顶部 `0~210mm` 标尺 + 动态跨页表 / 工业条码 / 电子红章 / 手写签批 + 右侧单色线性 SVG 图标检查器）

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

## ③ Word 的结构化优化（`@yudaocode/univer-docs` · 标准 `.docx` 引擎）

> **关于命名说明**：上游 Univer 将电子表格命名为 `sheets`、将分页文字处理文档命名为 `docs`（`@univerjs/docs`）。为保持插件生态命名一致，本包命名为 `@yudaocode/univer-docs`，其本质即是 **完整的 Microsoft Word 分页文档（`.docx`）结构化合同、电子病历与红头公文引擎**；在 `@yudaocode/univer-runtime-bundle` 统一挂载入口中直接使用更直观的 `type: 'word'`。

### 3.1 能力补齐与横向对比（对比 `@univerjs/docs` 基础底座 / `canvas-editor`）

| 能力维度 | `@univerjs/docs` 通用开源底座 | `@hufe921/canvas-editor` (MIT) | `@yudaocode/univer-docs` (`1.6.217`) |
| :--- | :--- | :--- | :--- |
| **`.docx` 与旧版 `.doc / RTF / ODT` 双向读写** | ➖ 开源底座未内置文档编解码 | ⚠ 采用私有 JSON 契约，三方转换易丢控件锁 | ✔ **按次可选 `browser`（纯 TS 多部件 `.docx` 及旧版 `.doc / RTF / ODT` 双向无损读写，完整保留 `<w:sdt>`/区域/徽章/公式）或 `server`** |
| **全量 `<w:sdt>` 控件、多级级联与 LaTeX 公式** | ➖ 底层预留 `SDT` 接口，未暴露业务 UI | ✔ 核心强项（控件、级联与医疗病历公式） | ✔ **17 类结构化控件（含多级级联 `cascader`、图片 `picture`、组合锁区 `group`、重复节 `repeatingSection`）+ 通用 LaTeX 数学公式 + 牙位/月经史专科公式 + 内嵌图表图示** |
| **局部子区域隔离 (`Area`)、徽章与声明式级联** | ➖ 无局部区域与控件级联引擎 | ✔ 支持局部 `Area`、角标徽章与 `conceptId` 级联 | ✔ **命名子区域 `edit / form / readonly` 隔离与原子替换 + 角标签章与五色行内徽章 + 声明式 `Cascade` 跨控件/概念组联动与无损基线还原** |
| **法务合同「修订留痕（Track Changes）」** | ➖ 提供线程评论，无行内增删留痕 | ⚠ 无原生 OOXML `<w:ins>/<w:del>` 双向往返 | ✔ **行内绿底插入线 `<w:ins>` / 红底删除线 `<w:del>` + 逐条/全篇接受或拒绝修订 + 微软 Word `.docx` 原生互通 + 快照结构化差异对比** |
| **增强表格、分栏排版、动态域与构建块库** | ➖ 无模板数据循环与表内公式 | ⚠ 有目录树，缺动态表格排序、分栏与动态域 | ✔ **表格增删合并拆分与按列排序 + 比例分栏组 + 防孤行分页 + `PAGE/NUMPAGES/SEQ/REF` 动态域题注引文 + 构建块片段库与宏替换** |
| **红头公文、8 类分隔线、批注笔迹与骑缝章** | ➖ 无套打与 PDF 导出 | ⚠ Canvas 转位图打印 | ✔ **红头双红线版头 + 8 类线型矢量分隔线 + 自由批注笔迹 + 证照「仅套打填空值」+ 多记录批量邮件合并 + 切片跨页矢量骑缝章 PDF** |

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

## 快速上手与统一接入指南

### 1. 本地运行六态工作台与自动化测试

```bash
# 安装依赖
pnpm install

# 启动本地六态全功能交互工作台 (http://localhost:5188)
# 支持同屏体验 Excel / PDF / Word 的「纯净通用态」与「企业增强态」
pnpm dev

# 构建全部 13 个 npm 子包 (ESM + CJS + .d.ts + CSS + 自包含 browser/ CDN 包)
pnpm build

# 运行全仓 TypeScript 类型检查 + 全量 Vitest 单测 + Playwright 真实浏览器 E2E 测试
pnpm typecheck
pnpm test
pnpm test:e2e
```

### 2. 通过 `@yudaocode/univer-runtime-bundle` 统一挂载三端（Vue 3 / React / Vben 5 通用）

无论是 Element Plus、Ant Design Vue、Naive UI 还是 TDesign 宿主，均只需 ~25 行代码按需动态加载指定引擎，首屏零包体积负担：

```ts
import { mountDesigner } from '@yudaocode/univer-runtime-bundle';

const handle = await mountDesigner(containerEl, {
  type: 'word',                  // 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards' 六端统一类型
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

- **Excel 报表套件**：`@yudaocode/univer-sheets` + `@yudaocode/univer-sheets-ui`（含 `@yudaocode/univer-sheets/facade`）
- **PDF 套打签批套件**：`@yudaocode/univer-pdfs` + `@yudaocode/univer-pdfs-ui`（含 `@yudaocode/univer-pdfs/facade`）
- **Word 合同公文套件**：`@yudaocode/univer-docs` + `@yudaocode/univer-docs-ui`（含 `@yudaocode/univer-docs/facade`）
- **Bases 多维表格套件**：`@yudaocode/univer-bases` + `@yudaocode/univer-bases-ui`（含 `@yudaocode/univer-bases/facade`）
- **Slides 幻灯片套件**：`@yudaocode/univer-slides` + `@yudaocode/univer-slides-ui`（含 `@yudaocode/univer-slides/facade`）
- **Boards 无限画布套件**：`@yudaocode/univer-boards` + `@yudaocode/univer-boards-ui`（含 `@yudaocode/univer-boards/facade`）

---

## 自动化质量门禁（Unit + E2E）

| 测试层级 | 目录位置 | 覆盖范围 |
| :--- | :--- | :--- |
| **Vitest 单元与契约测试** | `packages/*/src/__tests__/*.spec.ts` | `.xlsx / .docx / .pdf` 二进制往返保真、父子格/分版子表/树形展开、`=SEQ/CASE/DBSUM`、填报三态 Diff 与身份校验、修订留痕、专科公式、发票本页小计、SHA-256 防伪核验、UI 纯净无 Emoji 约束 |
| **Playwright 端到端测试** | `e2e/01~04-*.spec.ts` | 真实 Chrome 浏览器驱动验证六态工作台切换、按需 `features` 动态开关、双通道 IO 零静默回退拦截、三端深度优化能力与实时导出链路 |

---

## 芋道生态完整报表全栈体系

`yudao-univer` 已与芋道前后端仓库深度协同，提供从「SQL/API 数据集管理 → Excel / Word / PDF 在线可视化报表设计 → 参数筛选查询、在线填报与盖章套打导出」的开箱即用闭环：

- **Spring Boot 单体后端（含 `yudao-module-report` 报表引擎）**：[https://github.com/YunaiV/ruoyi-vue-pro](https://github.com/YunaiV/ruoyi-vue-pro)
- **Spring Cloud 微服务后端（含 `yudao-module-report` 报表服务）**：[https://github.com/YunaiV/yudao-cloud](https://github.com/YunaiV/yudao-cloud)
- **Vue 3 + Element Plus 前端后台（内置 Excel / Word / PDF 报表设计器与查看器）**：[https://github.com/yudaocode/yudao-ui-admin-vue3](https://github.com/yudaocode/yudao-ui-admin-vue3)
- **Vben 5 多 UI 矩阵前端后台（Antd / Antdv-Next / Ele / Naive / TDesign 五端集成 Excel / Word / PDF 报表设计器）**：[https://github.com/yudaocode/yudao-ui-admin-vben](https://github.com/yudaocode/yudao-ui-admin-vben)

---

## 开源协议与致谢声明

1. **开源协议**：本仓库全部代码基于 **[Apache License 2.0](./LICENSE)** 开源发布，商业友好，详见 [LICENSE](./LICENSE) 与 [NOTICE](./NOTICE)。
2. **生态致谢与合规声明**：
   - 衷心感谢 [Univer](https://github.com/dream-num/univer) 开源社区提供的高水准微内核与基础办公插件底座（Apache-2.0）；本项目运行时仅包含宽松协议开源库（`pdfjs-dist` Apache-2.0、`pdf-lib` MIT、`qrcode` MIT、`jsbarcode` MIT）。
   - 产品交互体验与标准实现吸收参考了 [pdfme](https://github.com/pdfme/pdfme)（MIT）、[@hufe921/canvas-editor](https://github.com/Hufe921/canvas-editor)（MIT）、[Apache FastExcel](https://github.com/fast-excel/fastexcel)（Apache-2.0）、[UReport2](https://github.com/youseries/ureport)（Apache-2.0）以及帆软 FineReport 等中国式报表公开设计理念。**全仓源码 100% Clean-Room 独立编写，无任何 GPL/AGPL 传染性依赖，可安心用于商业与开源项目**。
   - **Univer** 为上海梦数科技有限公司（DreamNum Co., Ltd.）的项目名称或注册商标，本项目由芋道开源社区（`yudaocode`）独立研发维护。
