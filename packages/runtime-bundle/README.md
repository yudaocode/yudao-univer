# @yudaocode/univer-runtime-bundle

`yudao-univer` 跨框架统一按需动态分包入口、公共 CDN 外置自包含产物（`browser/`）与宿主桥接包（Apache-2.0），面向 **Vue 3 / Vben Admin 5 / React / 独立 HTML** 提供一行接入、首屏零负担的 **Excel / Word / PDF / Bases（多维关系表） / Slides（幻灯片演示） / Boards（无限画布白板）** 六端在线设计、协同与查看能力。

## 方式一：通过公共 CDN 或自托管按需加载（`browser/` 外置自包含产物）

无需在宿主工程安装 `@univerjs/*`、`react`、`pdfjs-dist` 等依赖，所有 JS、CSS、共享分片、PDF Worker（`.js`）、CMap 与标准字体均随 `browser/` 目录自包含分发，并内置 `sha384` SRI 完整性清单：

- **jsDelivr 根地址**：`https://cdn.jsdelivr.net/npm/@yudaocode/univer-runtime-bundle@1.6.302/browser/`
- **JSDMirror 国内镜像根地址**：`https://cdn.jsdmirror.com/npm/@yudaocode/univer-runtime-bundle@1.6.302/browser/`
- **unpkg 根地址**：`https://unpkg.com/@yudaocode/univer-runtime-bundle@1.6.302/browser/`

### 1. 使用内置轻量加载器（`browser/index.js`，首屏仅 ~12 KB，严格 `< 15 KB`）

`createBrowserLoader` 与 `mountBrowserDesigner` 原生内置：
- **可选复用宿主已读取清单（零二次请求）**：支持通过 `manifest?: IBrowserManifest | Promise<IBrowserManifest>` 直接传入宿主在预检 `index.js` 时已读取的清单对象（不传时仍由加载器自动拉取缓存），并继续按同一份清单严格校验 `expectedVersion` / 加载器 `RUNTIME.version`、入口 `api` 版本以及样式与入口脚本的 `sha384` 完整性摘要。
- **入口 JS、CSS 与同步依赖分块全链路 `sha384` SRI 校验**：`browser/index.js` 为零静态分块依赖的单文件引导器；`createBrowserLoader` 支持可选固定 `expectedName` 与 `expectedManifestIntegrity`（对应随包发布的 `browser/manifest.integrity.json`），在 `import()` 前对入口脚本及 `entries[name].syncFiles` 中的全部同步共享分块执行 `<link rel="modulepreload" integrity>` 预检（动态分块按带哈希文件名按需加载，不在默认预检范围内），并在加载后二次核对模块 `RUNTIME.{version, entry, api}`。
- **公共 TypeScript 类型声明与演进承诺**：发布零运行时开销的 `@yudaocode/univer-runtime-bundle/browser-types` 子路径及 `browser/*.d.ts` 同目录声明（覆盖 `IBrowserManifest`、`IBrowserTypedLoader`、六大入口句柄 `BrowserSheetsHandle` / `BrowserSheetsWorkbenchHandle` / `BrowserDocsHandle` / `BrowserDocsWorkbenchHandle` / `BrowserPdfViewHandle` / `BrowserPdfWorkbenchHandle` 与各入口 `io` 工具）；入口 `api` 版本不变时类型只增不改。
- **失败清理与可重试恢复**：清单、样式或入口脚本因网络抖动或完整性不匹配加载失败时，自动移除异常 DOM 节点并清理内存缓存，再次调用会自动规避浏览器 `ModuleMap` 失败缓存重新拉取。
- **按实例引用计数释放工作台样式**：同一入口被多个实例（如多页签 / 弹窗）共用时，关闭其中一个实例保留样式；当最后一个实例调用 `dispose()` 销毁时，自动移除工作台 `<link rel="stylesheet">`（默认 `styleReleasePolicy: 'workbench'`，可选 `'all' | 'never'`）。
- **异步挂载取消保护**：支持传入标准 `signal?: AbortSignal`，组件在异步分片加载期间卸载并 `abort()` 时，晚到实例会自动销毁并归还样式引用计数。

```ts
import { createBrowserLoader } from 'https://cdn.jsdmirror.com/npm/@yudaocode/univer-runtime-bundle@1.6.302/browser/index.js';

const loader = createBrowserLoader(
  'https://cdn.jsdmirror.com/npm/@yudaocode/univer-runtime-bundle@1.6.302/browser/',
  {
    manifest: preVerifiedManifest, // 可选：宿主已读取并用于校验 index.js 的清单，传入后不再重复请求 manifest.json
    expectedVersion: '1.6.302',    // 可选：显式断言清单版本（默认也会核对与 index.js RUNTIME.version 一致）
    verifyIntegrity: true,
    styleReleasePolicy: 'workbench', // 'workbench' (默认) | 'all' | 'never'
    expectedApis: {
      sheets: 3,
      'sheets-workbench': 2,
      docs: 1,
      'docs-workbench': 1,
      pdf: 1,
      'pdf-workbench': 1,
      bases: 1,
      'bases-workbench': 1,
      slides: 1,
      'slides-workbench': 1,
      boards: 1,
      'boards-workbench': 1,
    },
  }
);

const abortController = new AbortController();
const handle = await loader.mountDesigner(containerEl, {
  type: 'excel',               // 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards'
  mode: 'workbench',           // 'workbench' (设计器工作台) | 'edit' (经典编辑器) | 'view' (严格只读查看)
  signal: abortController.signal,
  cellMetaLayout: 'nested',    // 'nested' (默认) | 'flat' (仅顶层 expand/group/hideIf/auto，不写 yudaoMeta)
  placeholderSyntax: 'dollar', // 'dollar' (默认 ${...}) | 'hash' (#{...})
  implicitExpand: 'none',      // 'none' (默认) | 'v' (未显式设置 expand 的占位符默认按纵向列表处理)
  snapshot: initialSnapshot,
  datasets: hostDatasets,
});

// 页面卸载时：中断未完成挂载并销毁已挂载实例（最后一个工作台实例销毁后自动移除工作台 CSS）
// abortController.abort();
// await handle.dispose();
```

若宿主需要直接按入口名挂载（例如回退经典设计器 `sheets` / `docs`），也可直接调用 `await loader.mountEntry('sheets-workbench', containerEl, options)`；若宿主自行调用 `await loader.loadEntry(entryName, { loadStyle: false })`，可配合 `const releaseStyle = await loader.acquireEntryStyle(entryName)` 手动管理样式引用计数。

### 2. `browser/manifest.json` 十二大入口清单

| 入口键名 | 脚本 / 样式 | `api` | 用途 |
| :--- | :--- | :---: | :--- |
| `sheets` | `sheets.js` / `sheets.css` | `3` | Excel 严格只读查看（`view`）与经典编辑器（`edit`） |
| `sheets-workbench` | `sheets-workbench.js` / `sheets-workbench.css` | `2` | Excel 报表设计器工作台（字段树、单元格属性面板） |
| `docs` | `docs.js` / `docs.css` | `1` | Word 分页只读查看（`view`）与经典编辑器（`edit`） |
| `docs-workbench` | `docs-workbench.js` / `docs-workbench.css` | `1` | Word 结构化控件与模板设计器工作台 |
| `pdf` | `pdf.js` / `pdf.css` | `1` | PDF 严格只读查看器（懒加载渲染 PDF 字节或快照，零编辑 UI） |
| `pdf-workbench` | `pdf-workbench.js` / `pdf-workbench.css` | `1` | PDF 套打与签批工作台（支持切换 `view` 预览模式） |
| `bases` | `bases.js` / `bases.css` | `1` | Bases 多维关系表轻量查看与编辑入口（含 XLSX / CSV 编解码、多步自动化引擎、跨库同步与行级读范围脱敏） |
| `bases-workbench` | `bases-workbench.js` / `bases-workbench.css` | `1` | Bases 多维关系表全功能工作台（9 大视图含交叉透视视图与层级列表树、结构化公式、双栏详情抽屉、自动化构建器与 12 列联动仪表盘） |
| `slides` | `slides.js` / `slides.css` | `1` | Slides 幻灯片演示查看与编辑入口（含流式表格构建器、URN 智能图示、PPTX / PDF / 高分 PNG·JPEG 导出与模板编译） |
| `slides-workbench` | `slides-workbench.js` / `slides-workbench.css` | `1` | Slides 幻灯片设计工作台（可视化母版版式编辑、SmartArt 大纲树、5 种布尔合并、平滑变形与演讲者提词放映） |
| `boards` | `boards.js` / `boards.css` | `1` | Boards 无限画布白板查看与编辑入口（含多泳道嵌套容器、128+ 项 `FBoard` 门面、Mermaid 互转与 SVG / PDF / PPTX / CSV 导出） |
| `boards-workbench` | `boards-workbench.js` / `boards-workbench.css` | `1` | Boards 无限画布白板协同工作台（多泳道拖拽调宽/折叠、私密风暴揭晓、视角聚光灯、配额投票排行榜与脑图排布） |

---

## 方式二：通过 npm 工程化按需分片引入（保留原有方式）

```bash
pnpm add @yudaocode/univer-runtime-bundle
```

```ts
import { mountDesigner } from '@yudaocode/univer-runtime-bundle';

const handle = await mountDesigner(containerEl, {
  type: 'excel',                 // 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards'
  mode: 'workbench',             // 'workbench' | 'canvas' | 'form' | 'view'
  cellMetaLayout: 'nested',      // 'nested' | 'flat'（三项配置彼此独立、互不推导）
  placeholderSyntax: 'dollar',   // 'dollar' (${ds.field}) | 'hash' (#{ds.field})
  implicitExpand: 'none',        // 'none' | 'v'
  defaultIoTarget: 'auto',       // 'browser' | 'server' | 'auto'
  enableWorktreeReview: true,    // 可选：启用右下角「分支审阅」与可视化差异审阅抽屉
  collab: {                      // 可选：启用右上角多人在线协同头像与光标状态栏
    wsUrl: 'wss://collab.example.com/rooms/unit-1',
    user: { userId: 'u_1', userName: '张工' },
  },
  snapshot: initialSnapshot,
  datasets: reportDatasets,
  onSave: async (snap) => {
    await saveTemplateApi(snap);
  },
});
```

Vue 3 / Vben 宿主也可导入 `@yudaocode/univer-runtime-bundle/vue` 的 `createVueDesignerController`（内置重入与组件卸载时的晚到句柄自动销毁保护）。

---

## CDN 与 npm 挂载句柄（Handle）行为约定对照

不同接入方式与入口返回的挂载句柄在读取快照、保存回调、更新数据集与销毁上的现有行为约定如下（推荐宿主跨入口复用时优先调用右侧统一写法）：

| 操作场景 | CDN `sheets` / `sheets-workbench` | CDN `docs` / `docs-workbench` | CDN `pdf` / `pdf-workbench` | npm `mountDesigner`（三端统一） | 宿主跨入口推荐写法 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **读取当前快照** | `getSnapshot()` 与 `save()` 同步返回克隆后的 `IWorkbookData`；`getSnapshotWithSaveToken()` 同步返回 `{ snapshot, saveToken }`（编辑态建议先 `await handle.endEditing()`） | `getSnapshot()` / `save()` 返回含模板元数据的 `IDocumentData`；`getSnapshotWithSaveToken()` 返回 `{ snapshot, saveToken }` | `getSnapshot()` 返回 `IPdfUnitData \| null`；`getSnapshotWithSaveToken()` 返回 `{ snapshot, saveToken }` | `getSnapshot()` 返回完整快照；`getSnapshotWithSaveToken()` 返回 `{ snapshot, saveToken }` | 异步保存场景统一使用 **`const { snapshot, saveToken } = handle.getSnapshotWithSaveToken()`** |
| **执行保存 / `onSave` 回调** | `save()` **仅返回快照**，不触发网络或宿主回调；由宿主拿到快照后调后端保存接口 | `save()` **仅返回快照**，不触发宿主回调 | `pdf-workbench` 的 `await save()` 会依次执行 `await options.onSave?.(snapshot)` 并返回快照；只读 `pdf` 调 `save()` 抛 `READONLY` | `await save()` 触发挂载时传入的 `options.onSave(snapshot)` 回调，返回 `Promise<void>` | 宿主顶部保存按钮统一用 `getSnapshotWithSaveToken()` 提交，落库确认后传回 `markSaved(saveToken)` |
| **动态更新数据集** | `sheets-workbench` 提供同步 `setDatasets(datasets)`（仅更新内存字段树，不进撤销栈）；经典 `sheets` 无侧栏故无此方法 | `docs-workbench` 提供同步 `setDatasets(datasets)`；经典 `docs` 无侧栏故无此方法 | `pdf-workbench` 提供同步 `setDatasets(datasets)`（处于 `view` 模式时暂存，切回 `workbench` 自动生效）；只读 `pdf` 无此方法 | 三端句柄均提供同步 `setDatasets?(datasets)` | 统一调用 **`handle.setDatasets?.(datasets)`** |
| **统一能力查询、可中止暂存导入与原子应用** | `getIoCapabilities()`（含细粒度 `xlsxFidelity`）、`stageImport(file, { target, signal })`、`loadSnapshot(snap)`（失败抛 `INVALID_SNAPSHOT`/`LOAD_FAILED` 并完整回滚工作表与图表）、`exportFile({ format, target, data, signal })` | `getIoCapabilities()`、`stageImport(file, { target, signal })`、`loadSnapshot(snap)`（失败抛错并回滚正文与模板元数据）、`exportFile({ format, target, data, signal })` | `getIoCapabilities()`、`stageImport(file, { target, signal })`、`loadSnapshot(snap)`（失败抛错并回滚元数据）、`exportFile({ target, data, render, signal })` | 三端句柄统一提供上述接口并透传 `signal?: AbortSignal` 至服务端适配器 | 统一传 `signal` 支持用户取消；`loadSnapshot` 保证原子替换不留半改状态 |
| **未保存脏状态与基线令牌** | `isDirty()`、`captureSaveToken()`、`markSaved(token?, options?)`、`onDirtyChange(cb)`（保存期间继续编辑保持 `true`、撤销回 `token` 恢复 `false`、晚到的旧回包不覆盖已确认的新基线、跨实例令牌抛 `FOREIGN_SAVE_TOKEN`；保留无参 `markSaved()` 兼容） | 同左 | 同左（`pdf-workbench` 切换 `view` / `workbench` 保持同一基线作用域；只读 `pdf` 恒为 `false`） | 三端句柄均提供相同签名 | 宿主确认某版本落库后调 **`handle.markSaved(saveToken, { persistedVersion })`** |
| **销毁实例与样式释放** | `dispose(): void \| Promise<void>`（直接调用或经加载器调用均幂等） | 同左 | `dispose()` 异步释放 `pdfjs` 任务与观察器（幂等） | `dispose(): void \| Promise<void>`（幂等） | 统一使用 **`await handle.dispose()`**（末个工作台实例销毁自动移除工作台 CSS） |

---

## Word 模板协议与跨语言（TypeScript / Java）对照样本

- 协议规范文档：`@yudaocode/univer-docs/WORD_TEMPLATE_PROTOCOL.md`（公开 `IDocumentData` 流控制符、`${...}` / `#{...}` 与 `<w:sdt>` 字段绑定、单层 `tableRowLoops` 明细行循环约定，以及固定／自动表宽、最小／精确行高、中西文字体分离、行不跨页、行距、页眉页脚边距、文档图片资源同步与 `PAGE` / `NUMPAGES` 动态域往返映射）。
- 跨语言黄金样本：`@yudaocode/univer-docs/fixtures/word-template-protocol-v1.json`（覆盖显式 `listKey`、`0 / 1 / 多行`、`repeatHeaderRow` 开关及 `keep-blank` / `placeholder` / `remove` 三种空数据策略的 `inputSnapshot`、`data` 与 `expectedSnapshot`）。
- 后端查询并填充生成 `filledSnapshot` 后：
  - **只读查看器**：直接传入 `mountDocument(el, filledSnapshot, { mode: 'view' })`（或 `mountDesigner(el, { type: 'word', mode: 'view', snapshot: filledSnapshot })`），自动同步正文与页眉页脚图片资源、清理设计态占位底色并只读分页渲染。
  - **浏览器直出 DOCX**：直接调用 `await io.encodeDocx(filledSnapshot)`（或 `encodeDocx(filledSnapshot)`），无需二次传入数据集即可编码导出与预览完全一致的 `.docx`（且 `filledSnapshot` 已移除消费完的 `tableRowLoops`，重复调用幂等安全）。

---

## Excel 原生图表（`.xlsx` DrawingML）映射与平滑折线往返约定

`decodeXlsx` / `encodeXlsx` / `inspectXlsx` 与表格设计器工作台支持原生 OOXML 图表（`xl/charts/chart*.xml`）与快照 `ISheetFloatingChart`（存储于 `YUDAO_SHEETS_TEMPLATE_RESOURCE.charts` 及浮动图表图层）双向无损往返：

- **平滑折线（Smooth Line）**：
  - `chartType: 'lineSmooth' | 'lineStackedSmooth' | 'linePercentStackedSmooth'` 或在折线图上设置 `smooth: true`（也可按序列设置 `series[i].smooth`），对应 OOXML `<c:lineChart>` 内 `<c:smooth val="1"/>`（普通折线显式写出 `<c:smooth val="0"/>`，并兼容读取 `<c:smooth/>` 简写）。
- **图例显隐与位置（Legend）**：
  - `showLegend?: boolean` 控制是否输出 `<c:legend>`；`legendPosition?: 'right' | 'left' | 'top' | 'bottom' | 'topRight'` 对应 `<c:legendPos val="r|l|t|b|tr"/>`（`legendOverlay?: boolean` 对应 `<c:overlay val="1|0"/>`）。
- **分类轴与多序列引用表达（Category & Series References）**：
  - **连续矩形区（紧凑表达）**：当所有序列共享同一分类轴且数值区为连续列／行、标题紧邻首行／首列时，解码后归一为 `categoryRange` + `valueRange`（如 `categoryRange: "'月度趋势'!$A$2:$A$13"`, `valueRange: "'月度趋势'!$B$2:$D$13"`，配合 `seriesOrientation?: 'columns' | 'rows'`、`hasSeriesHeader?: boolean` 与 `palette?: string[]`）；编码时亦可直接传入 `dataRange`（如 `'月度趋势!A1:D13'`）。
  - **非连续／跨表／自定义标题序列（显式 `series?: ISheetChartSeries[]`）**：当存在非相邻列（如 `B` 列与 `D` 列）、跨工作表引用、自定义标题单元格 `nameRef`、纯文本序列名 `name`、混合 `smooth` 或自定义 `showMarker` 时，解码自动保留 `series` 数组（编码时若同时提供 `series`，优先按 `series` 逐条写出）：
    ```ts
    interface ISheetChartSeries {
      name?: string;          // 纯文本序列名（无 nameRef 时写入 <c:tx><c:v>）
      nameRef?: string;       // 标题单元格公式引用，如 "'月度趋势'!$B$1"（<c:tx><c:strRef><c:f>）
      categoryRange?: string; // 分类轴引用，如 "'月度趋势'!$A$2:$A$13"（<c:cat><c:strRef|numRef><c:f>）
      valueRange: string;     // 数值序列引用，如 "'月度趋势'!$B$2:$B$13"（<c:val><c:numRef><c:f>）
      color?: string;         // 序列配色，如 "#2563eb"（<c:spPr><a:solidFill>）
      smooth?: boolean;       // 序列级平滑曲线开关（<c:smooth val="1|0"/>）
      showMarker?: boolean;   // 数据点标记显隐（<c:marker><c:symbol val="circle|none"/></c:marker>）
    }
    ```
  - 导出 `.xlsx` 时自动同步写入公式引用 `<c:f>` 与当前单元格缓存值（`<c:strCache>` / `<c:numCache>`），Excel / LibreOffice 打开无需重算即可立即可编辑展示。

### XLSX 打印设置按工作表隔离与多源优先级约定

- **规范化存储**：多工作表工作簿统一按 `bySheetId[sheetId]` 与 `sheets[sheetId].custom.printConfig` 隔离存储，不会将首表配置浅合并至其他工作表；历史仅含根级工作簿 `printConfig`（无 `bySheetId` 且无 `sheets[*].custom.printConfig`）的快照在读取时自动规范化为按表配置（`io.normalizePrintConfig` / `normalizeWorkbookPrintConfig`）。
- **显式全局默认与显式留空**：仅当显式传入 `workbookDefaults` 时，工作表中为 `undefined`（未设置）的字段才继承 `workbookDefaults`；工作表中显式设为 `null`、`''`、`0`（重复标题行/列）或 `[]`（分页符）时视为「显式留空」，覆盖 `workbookDefaults` 并清除对应 OOXML 输出。
- **确定性取值优先级（由高到低）**：`options.printConfig`（导出调用时入参）> `sheets[sid].custom.printConfig` > `__templateMetadata.printConfig.bySheetId[sid]` > `resources[YUDAO_SHEETS_PRINT_CONFIG].bySheetId[sid]` > `workbookDefaults`。多处快照存储对同一工作表同一字段给出不同值时，按上述优先级取值并在 `warnings` 中返回 `PRINT_CONFIG_CONFLICT`。

---

## PDF 浏览器统一渲染、表格排版与中文字体保真契约

- 完整契约规范：`@yudaocode/univer-pdfs/PDF_BROWSER_RENDERING_CONTRACT.md`。
- **同一条生成链路与预览字节直出**：
  - `mountPdf(el, { mode: 'view', snapshot, render })` 与 `io.encodePdf(snapshot, { validator, data, render })` 接收同一组可选 `IPdfBrowserRenderOptions`（不传时保持原有 `cjkTextMode: 'raster-hd'`，入口 `api: 1` 不变），且宿主传入的字体与回调**绝不写入或污染** `snapshot`。
  - 从快照渲染只读预览后，调用 `await handle.exportFile({ target: 'browser' })`（不传 `data` / `render` 覆盖）直接返回屏幕正在显示的同一份 PDF 字节（SHA-256 完全相同）。
- **宿主字体加载、严格报错与独立可选字库辅助函数**：
  - 宿主通过 `render.fonts: [{ family, weight, bytes, url, integrity }]` 按顺序提供 TrueType（`.ttf`）字体（运行时不捆绑任何中文字体），启用 `subset-ttf` 输出 `Type0` + `CIDFontType2` + `FontFile2` + `ToUnicode` 可选中可搜索矢量文本。
  - 显式传入 `render.fonts` 时：按字重依次尝试候选，任一可用即采用；全部失败立即抛 `PdfRenderError('FONT_UNAVAILABLE')` 并列出每个候选的失败原因（不再尝试 `customFontBytes` 或快照内嵌字体，也不静默切换其他输出方式）；缺字默认抛 `PdfRenderError('MISSING_GLYPH')`（含 `pageId`、`elementId`、缺失字符与码位）。未显式传入 `render.fonts` 时保持原有行为不变。
  - 独立开放许可字库包 `@yudaocode/univer-pdf-fonts@1.0.0`（`OFL-1.1` 静态 `NotoSansSC-Regular.ttf` / `NotoSansSC-Bold.ttf`，不进入运行时依赖）：可通过纯函数 `createPdfCjkFontSources({ version, baseUrl, weights, family, integrity })`（外置入口同步暴露为 `io.createCjkFontSources`）生成标准 `render.fonts` 条目，并仅按文档实际用到的字重发起请求。
- **免字库 `cid-vector` 与 PDF.js CMap 诊断**：
  - 显式设置 `cjkTextMode: 'cid-vector'`（非默认）时，内容流不写入 `FEFF` 字节序标记并附带标准 `/ToUnicode` 映射流，PDFBox 与内置 PDF.js 均可正常提取中文；只读查看器与设计器底图在 `.bcmap` 加载失败时明确上报 `CMAP_LOAD_FAILED`。
- **三模式统一断行与单元格框内裁切承诺**：
  - `subset-ttf`、`cid-vector`、`raster-hd` 共用 `wrapMixedCjkAndLatinLines`（中文与全角标点按字断行、西文按词断行、超长单词按字符切分）。
  - 全部模式对文本框与表格单元格执行垂直行基线截断 + PDF 矩形裁切（`re W n`），绝不溢出到邻格或下一行；可选开启表格／列级 `autoFitFontSize` + `minFontSize`、跨页重复表头 `repeatHeader`、跨页连续斑马纹 `zebraParity: 'continuous'`，以及关闭分页 `tablePagination: 'none'`（触发 `TABLE_OVERFLOW` 诊断，并公开 `io.calculateTableRowCapacity` 容量计算函数）。

---

## 智能草稿工作树（Worktree）与六端可视化变更审阅抽屉

`compareUnitSnapshots`、`createWorktreeManager`、`applySelectedDiffEntries` 与 `mountWorktreeReviewDrawer` 原生支持全部六大引擎（`excel`、`word`、`pdf`、`bases`、`slides`、`boards`）：

- **结构化细粒度差异对比**：自动忽略缩放、滚动、视口（`viewport`）等瞬态视图属性，精准输出单元格、段落、PDF 元素、多维表字段／记录（`base-field` / `base-record`）、幻灯片页面／元素（`slide-page` / `slide-element`）及白板画框／图形（`board-frame` / `board-element`）的新增、修改、删除条目。
- **逐项勾选采纳与三路合并**：支持通过 `applySelectedDiffEntries(baseSnapshot, draftSnapshot, acceptedKeys, unitType)` 仅采纳选定变更项，配合 `WorktreeManager` 三路合并策略（`fail` / `ours` / `theirs`）安全合入最新主干。
- **即插即用审阅抽屉 UI**：传入 `enableWorktreeReview: true` 或调用 `mountWorktreeReviewDrawer(containerEl, handle, options)`，即可挂载右下角非侵入式「分支审阅」胶囊与右侧滑出抽屉（支持新建草稿分支、主干／草稿切换预览、逐条采纳／退回、冲突策略选择与一键合入主干）。

## 标准 WebSocket 多人实时协同与在线状态栏

`createRealtimeCollabClient`、`createInMemoryCollabHub` 与 `mountCollabPresenceBar` 提供传输层解耦的多人实时协同能力：

- **多传输通道适配**：支持标准 WebSocket（`wsUrl` 或自定义 `webSocketFactory`）、同源多标签页 `BroadcastChannel`（`channelName`）以及内存确定性测试中枢 `createInMemoryCollabHub()`。
- **断网离线缓存与重连自动合并**：调用 `setOffline(true)` 或网络断开期间，本地编辑自动进入离线队列缓存；恢复连接（`setOffline(false)`）后自动拉取远端最新修订号并按 `three-way-merge` 或 `last-write-wins` 策略冲刷本地队列、广播最新快照。
- **顶部在线头像与远端光标徽章**：传入 `collab` 挂载配置或调用 `mountCollabPresenceBar(containerEl, handle, options)`，在右上角展示协作者彩色头像、远端光标位置徽章（如 `张工 · Sheet1!B4`）以及实时连接／离线缓存项数状态提示。

---

## 双向 HTML 数据绑定、六端版本历史抽屉、交互式跨文档嵌入与智能视觉巡检 2.0

- **声明式多单元双向 HTML 数据绑定与 `window.univerBinding` 桥（`renderHtmlView` / `createHtmlDataBindingEngine` / `mountBoundHtmlView`）**：支持通过 `renderHtmlView`（自动注入初始值并暴露 `window.univerBinding`）、`data-univer-cell-text`、`data-univer-cell-model`（`<input> / <select> / <textarea> / checkbox / range` 双向同步并自动重算工作表公式）、`data-univer-cell-subscribe` 与 `data-univer-range-subscribe` 同时绑定多个工作簿与多维表记录，提供 `insertRowsWithValues`、`prepareToLeave`、`resume` 与 `inspect`。
- **六端通用版本历史抽屉、`FUnitComparison` 与多单元原子 `Worktree`（`createVersionHistoryController` / `mountVersionHistoryDrawer` / `prepareUnitComparison` / `Worktree`）**：覆盖 `excel / word / pdf / bases / slides / boards` 全部六大引擎，支持时间窗口版本聚合、里程碑命名、三色语义差异导航、`univerAPI.prepareUnitComparison / compareUnitData` 免重算分页查询，以及跨多单元原子冻结与三路合并的 `Worktree` 工作树。
- **跨六端七宿主面联动嵌入与共享静态资源目录（`FEmbedHostSurface` / `parseResourceRef` / `UniverChartEmbedPlugin` / `mountEmbedBlockView`）**：支持 `#unit=...` 与 `#resource=...` 标准引用解析、七类嵌入宿主面（`doc-block / sheet-float / sheet-tab / pdf-page / slide-element / board-card / base-dashboard`）、跨文档实时图表数据源与静态矢量资源模具目录。
- **`FCollaboration` 协同门面、FIFO 独占租约池、六端 MCP 巡检与编译器（`univerAPI.getCollaboration()` / `acquireLease` / `prepareContentExecutionProgram`）**：内置 `FCollaboration` 标准状态与事件门面、并发实例池 FIFO 独占租约 `acquireLease`、7 套官方主题与 19 种 BCP-47 语言映射、六端确定性 SVG 截图、幻灯片墨迹越界/白板连线穿模巡检，以及 SVG 转可编辑幻灯片与 Typst 转分页文档编译器。

---

## 子路径导出

- `@yudaocode/univer-runtime-bundle`：标准 npm 入口（`mountDesigner`、多实例池、Worktree 与审阅抽屉、差异对比、实时协同与状态栏、权限、MCP 工具集）
- `@yudaocode/univer-runtime-bundle/browser-types`：零运行时负担的 `browser/` 公共 TypeScript 类型与生命周期声明入口
- `@yudaocode/univer-runtime-bundle/excel` · `/word` · `/pdf` · `/bases` · `/slides` · `/boards` · `/vue` · `/manifest.json`：标准 npm 六端分片入口
- `@yudaocode/univer-runtime-bundle/browser/*` · `/browser/manifest.json` · `/browser/manifest.integrity.json`：十二入口浏览器自包含外置 CDN 产物（含同目录 `.d.ts` 与清单摘要）

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
