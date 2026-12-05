# PDF 浏览器统一预览与导出契约（字段模型、表格排版与中文字体保真）

本文档定义 `@yudaocode/univer-pdfs`（`exportPdfBytes`、`calculatePdfTableRowCapacity`、`resolveTemplateString`）以及 `@yudaocode/univer-runtime-bundle` 浏览器入口（`browser/pdf.js`、`browser/pdf-workbench.js` 的 `mountPdf` 与 `io.encodePdf`）在浏览器端从已填数据的 `IPdfUnitData` 快照生成只读预览与导出 PDF 二进制时的权威公开契约。

---

## 1. 同一条浏览器生成链路与快照不变性（A1–A4）

1. **统一入口与渲染选项（A1）**：
   - `mountPdf(container, { mode: 'view', snapshot, data, render })` 与 `io.encodePdf(snapshot, { validator, data, render })` 接收完全一致的 `IPdfBrowserRenderOptions`（`render`），底层调用同一个 `encodePdfFromSnapshot -> exportPdfBytes` 生成 PDF 字节。
   - 所有新增选项均为可选。不传 `render`（也不传顶层 `cjkTextMode`）时，保持原有默认行为（`cjkTextMode: 'raster-hd'`，`tablePagination: 'auto'`），`browser/manifest.json` 入口 `api` 版本保持 `1`。
2. **屏幕显示与下载字节一致（A2）**：
   - 当只读查看器从快照挂载（`mountPdf(el, { mode: 'view', snapshot, render })`）完成后，调用 `await handle.exportFile({ target: 'browser' })`（不传新的 `data` 或 `render` 覆盖项）直接返回预览阶段生成的同一份字节副本（SHA-256 完全一致）。
   - 独立调用 `io.encodePdf(snapshot, { render })` 时，若未显式固定 `render.creationDate`，仅 PDF 元数据时间戳（`/CreationDate`、`/ModDate`）随当前时钟变化，页数、版式、字体字典、内容流与可提取文本完全一致；传入相同 `render.creationDate`（`Date` 或 ISO 字符串）时，多次独立调用输出字节级（SHA-256）完全一致。
3. **离线生成与通用元数据（A3）**：
   - 快照与宿主显式提供的资源（如字体 `bytes` 或预先可访问的同源／CDN `url`）就绪后，全程纯浏览器本地生成，不发起任何隐式外网请求。
   - 生成的 PDF 元数据保持中立通用：`/Producer` 与 `/Creator` 固定为 `Univer PDF Engine (@yudaocode/univer-pdfs)`（经 `sanitizePdfUnit` 脱敏且 `metadata.sanitized === true` 时清空为空字符串）。
4. **快照零污染（A4）**：
   - 预览与导出前内部深拷贝快照；`render.fonts`、硬件偏移补偿、告警回调等宿主运行期参数**绝不写入或修改**传入的 `IPdfUnitData`（`resourceBindings`、`metadata` 等保持原状，字体文件不会进入模板）。

---

## 2. 接口形态（`IPdfBrowserRenderOptions` 与字体拉取配置）

```ts
export type PdfCjkTextMode = 'raster-hd' | 'cid-vector' | 'subset-ttf';
export type PdfFontFallbackPolicy = 'error' | 'raster-hd' | 'cid-vector';
export type PdfMissingGlyphPolicy = 'error' | 'warn';
export type PdfTablePaginationMode = 'auto' | 'none';
export type PdfZebraParityMode = 'continuous' | 'chunk';
export type PdfFontFailureKind = 'network' | 'http' | 'integrity' | 'format' | 'empty';

export interface IPdfFontSource {
  /** 可选字体族标识（用于诊断信息展示） */
  family?: string;
  /** 字重：'normal'（默认常规体）或 'bold'（专用粗体字库） */
  weight?: 'normal' | 'bold';
  /** 宿主直接传入的 TrueType (.ttf) 字节 */
  bytes?: Uint8Array | ArrayBuffer;
  /** 宿主在同源或 CDN 托管的 TrueType (.ttf) 地址（内部按 `${url}|${integrity ?? ''}` 内存缓存） */
  url?: string;
  /** 可选子资源完整性摘要（支持 sha256- / sha384- / sha512-），不匹配时按 integrity 失败处理 */
  integrity?: string;
  /** 可选 fetch 凭据策略（'omit' | 'same-origin' | 'include'），拉取鉴权托管字体时透传给 fetch */
  credentials?: RequestCredentials;
  /** 可选自定义 fetch 请求初始化项（如自定义鉴权请求头 headers、mode、cache 等） */
  fetchInit?: RequestInit;
}

export interface IPdfFailedFontEntry {
  index: number;
  family?: string;
  weight?: 'normal' | 'bold';
  url?: string;
  kind: PdfFontFailureKind;
  status?: number;
  reason: string;
}

export interface IPdfRenderWarning {
  code: 'FONT_FALLBACK_ACTIVATED' | 'MISSING_GLYPH' | 'TABLE_OVERFLOW';
  message: string;
  pageId?: string;
  elementId?: string;
  details?: Record<string, unknown>;
}

export interface IPdfBrowserRenderOptions {
  /**
   * 非 ASCII / 中文渲染模式：
   * - 未传且未提供 `fonts` 时默认 `'raster-hd'`（兼容存量调用）
   * - 传入非空 `fonts` 时自动默认 `'subset-ttf'`
   */
  cjkTextMode?: PdfCjkTextMode;
  /** 宿主提供的候选 TrueType (.ttf) 字体列表；按数组顺序依次尝试 */
  fonts?: IPdfFontSource[];
  /** 候选字体全部不可用时的策略：默认 `'error'`（抛 PdfRenderError('FONT_UNAVAILABLE')）；仅显式指定 `'raster-hd' | 'cid-vector'` 时降级并触发 FONT_FALLBACK_ACTIVATED 警告 */
  fallback?: PdfFontFallbackPolicy;
  /** 子集字体缺字策略：显式传 `fonts` 时默认 `'error'`（抛 PdfRenderError('MISSING_GLYPH')）；未显式传 `fonts` 时默认 `'warn'`（通过 onWarning 报告 MISSING_GLYPH） */
  missingGlyph?: PdfMissingGlyphPolicy;
  /** 结构化渲染警告回调 */
  onWarning?: (warning: IPdfRenderWarning) => void;
  /** 表格超页策略：默认 `'auto'` 自动分页；设为 `'none'` 时不新增页面并触发 TABLE_OVERFLOW 诊断 */
  tablePagination?: PdfTablePaginationMode;
  /** 多页表格是否跨页重复表头：默认 `true`（当 `showHead !== false` 时） */
  repeatHeader?: boolean;
  /** 多页表格斑马纹奇偶策略：默认 `'continuous'`（跨页按全局数据行号连续交替），可选 `'chunk'`（每页重新起算） */
  zebraParity?: PdfZebraParityMode;
  /** 可选固定文档创建时间（用于测试或确定性哈希比对） */
  creationDate?: Date | string;
}
```

---

## 3. 中文字体加载、回退顺序、缺字诊断与粗斜体约定（F1–F6、U9）

1. **宿主提供字体与可选字库包辅助函数（F1、F2、U9）**：
   - 运行时包内不捆绑任何中文字体文件，也不在 `dependencies` 中引入字库依赖；常规安装与非 PDF 功能零字库下载。
   - 宿主可直接传入自托管 `render.fonts`，或调用纯辅助函数 `createPdfCjkFontSources({ version, baseUrl, weights, family, integrity, credentials, fetchInit })`（浏览器入口亦挂载为 `io.createCjkFontSources`）生成指向独立开放许可字库包 `@yudaocode/univer-pdf-fonts`（默认固定版本 `1.0.0`，`SIL Open Font License 1.1` 静态 TrueType `NotoSansSC-Regular.ttf` / `NotoSansSC-Bold.ttf`，自带 `sha384` SRI）或宿主自定义受鉴权 `baseUrl` 的标准 `IPdfFontSource[]` 条目，并仅请求所需字重（默认 `weights: 'normal'`，仅请求常规体；同时传入常规与粗体时，仅当文档存在粗体文本才请求粗体文件）。
   - **请求参数合并与缓存键（U9）**：
     - 当通过 `url` 拉取字体时，按 `mergedInit = { ...(fetchInit ?? {}), ...(credentials !== undefined ? { credentials } : {}) }` 合并请求配置（仅当 `mergedInit` 存在键时作为第二参数传给 `fetch(url, mergedInit)`）。
     - 字体字节内存缓存键固定为 `computeFontUrlCacheKey(url, integrity) === "${url}|${integrity ?? ''}"`。
   - 启用 `subset-ttf` 时，按文档实际用到的 Unicode 码位提取子集并写入 `Type0` + `CIDFontType2` + 内嵌 `FontFile2` + `ToUnicode` 映射表；中文、西文、数字与全角标点统一走同一套矢量字形度量，文字可选中、可搜索、可复制，不产生文本 PNG 位图。
2. **显式 `render.fonts` 严格隔离与失败错误码（F3、F4、U9）**：
   - 当宿主显式传入 `render.fonts` 时：
     - 候选字体按数组顺序依次尝试加载与解析，任一候选成功即使用该字体；
     - **绝不回退读取** `customFontBytes` 或快照内嵌的 `resourceBindings` 字体资源；
     - 所需字重的候选全部失败时，默认 `fallback: 'error'` **立即抛出 `PdfRenderError`**（`err.code === 'FONT_UNAVAILABLE'`，`err.failedFonts` 列出每个候选的 `index`、`family`、`weight`、`url`、结构化分类 `kind`、HTTP `status` 与 `reason`），不静默改用其他输出方式。
   - 未显式传入 `render.fonts` 时，保持 `customFontBytes -> snapshot.resourceBindings` 原有行为不变。
3. **缺字诊断（F5）**：
   - 在 `subset-ttf` 下，生成前扫描全部页面可见文本与表格单元格（含数值／货币／百分比格式化后的符号），对比所选字体 `cmap`，按 `(pageId, elementId)` 聚合缺失字符数组 `chars` 与码位列表 `codePoints`（如 `'U+9F98'`、`'U+1F680'`）：
     - **显式传入 `render.fonts` 时默认 `missingGlyph: 'error'`**（未显式传入 `render.fonts` 时默认 `'warn'`）：抛出 `PdfRenderError`（`err.code === 'MISSING_GLYPH'`，`err.message` 与 `err.missingGlyphs` 均定位到具体页面、元素与码位）。
     - 显式传 `missingGlyph: 'warn'` 时：逐元素调用 `onWarning({ code: 'MISSING_GLYPH', pageId, elementId, details })` 明确告警。
4. **免字库 `cid-vector` 与 CMap 失败诊断**：
   - `cid-vector` 默认不启用，仅在显式指定 `cjkTextMode: 'cid-vector'` 时输出未嵌入轮廓的 `STSong-Light` + `/UniGB-UTF16-H` + `/ToUnicode` CMap 流，内容流 `Tj` 不写入前导 UTF-16BE BOM（`FEFF`），确保 PDFBox 与 PDF.js 提取文本无替代字符。
   - 浏览器查看器与底图渲染器通过受控 `CMapReaderFactory` 监控 `.bcmap` 加载；一旦 CMap 拉取失败立即抛出 `BrowserPdfRuntimeError('CMAP_LOAD_FAILED')`，避免静默渲染空白。
5. **粗体与斜体实现方式（F6）**：
   - **粗体（`fontWeight: 'bold'`）**：若 `render.fonts` 中同时提供了可用的 `weight: 'bold'` TrueType 字体文件，则单独子集嵌入第二套粗体 `Type0` 字体并使用真实粗体字形；若未提供独立粗体字库，则采用 PDF 内容流描边加粗模拟（`2 Tr` 填充并描边，线宽 `Math.max(0.25, fontSize * 0.032)`）。
   - **斜体（`italic: true`）**：矢量路径统一采用 PDF 文本仿射倾斜矩阵（`[1, 0, 0.2126, 1, x, y] Tm`，约 `12°` 斜切）模拟。

---

## 4. 三模式统一断行规则与单元格裁切／分页承诺（T1–T11）

1. **三种 `cjkTextMode` 统一断行契约（T4，对外承诺）**：
   - `subset-ttf`、`cid-vector` 与 `raster-hd` 三条文本与单元格绘制路径共用同一套分词断行函数 `wrapMixedCjkAndLatinLines(text, maxWidthPt, measureFn)`：
     - 显式换行符 `\n`（兼容 `\r\n` / `\r`）强制分段；
     - 汉字、假名、韩文及全角标点符号按**单字**粒度参与换行；
     - 连续西文／数字／ASCII 符号构成单词词元（Word Token），优先在空格边界整词换行，行首不保留前导折行空格；
     - 当单个超长西文单词自身宽度超过可用行宽时，自动退化为**按字符**逐字切分折行，确保绝不水平越界。
     - 注：三种模式断行算法完全一致；因底层字形实际字宽表不同（`subset-ttf` 用内嵌字体 `hmtx` 精确字宽，`cid-vector` 用 CJK 全角 `1.0 * fontSize`／ASCII `0.55 * fontSize` 字宽估算，`raster-hd` 用浏览器 Canvas `measureText` 字宽），极端临界宽度下折行点仅受字库自身字宽差异影响。
2. **固定行高与严格框内裁切承诺（T3、T5、可选 T6）**：
   - 表格使用固定 `headerHeight`（默认 `26pt`）与 `rowHeight`（默认 `24pt`），行高不随单元格文本内容膨胀。
   - **裁切承诺（T5）**：在全部三种模式（含 `subset-ttf`、`cid-vector`、`raster-hd` 及纯西文路径）下，每个文本框与表格单元格均同时执行双重边界保护：
     1. **垂直行基线截断**：逐行排版时，若下一行文本底部超出单元格内边距下沿，立即停止绘制后续行；
     2. **PDF 图形状态矩形裁切（`q x y w h re W n ... Q`）**：矢量路径在单元格／文本框矩形内压入硬件裁切路径（`raster-hd` 画布本身亦按固定像素框裁切），保证任何字形绝不溢出到相邻列或下一行。
   - **可选缩小字号（T6）**：支持在 `IPdfTableElement`（整表）或 `IPdfTableColumn`（单列）上设置 `autoFitFontSize: true` 与 `minFontSize?: number`（默认 `6pt`），内容超出单元格时自动按 `0.5pt` 步进缩小字号至不低于 `minFontSize`，仍超出部分继续按 `T5` 在格内裁切。
3. **多页表格流转、重复表头、连续斑马纹与关闭分页诊断（T8–T11）**：
   - **上下元素流转（T8）**：自动分页时，位于主分页表格上方的普通元素仅在第 1 页绘制（含 `{{page}}` / `{{totalPages}}` 页码占位符的页眉／页脚条除外）；续页表格从页面上边距（`Math.max(24, margins[0] || 36)`）起绘；位于表格下方的尾部元素自动移至**最后一个表格分块所在页**的表尾下方绘制（若当页剩余空间不足则自动顺延新页），不与表格重叠，也不在中间页重复。
   - **关闭分页与容量计算（T9）**：
     - 传入 `render.tablePagination: 'none'`（或表格元素 `pagination: 'none'`）时，不新增续页，仅绘制首页可容纳行数，并通过 `onWarning` 发出 `code: 'TABLE_OVERFLOW'`（`details: { pageId, elementId, capacityRows, actualRows, overflowRows }`）。
     - 公开纯函数 `calculatePdfTableRowCapacity(tableEl, pageHeight, marginsPt)`（浏览器入口亦挂载为 `io.calculateTableRowCapacity`），供宿主在保存或导出前静态计算单页可容纳行数 `capacityRows`。
   - **跨页重复表头（T10）**：默认 `repeatHeader: true`（`showHead !== false` 时每页重绘表头），可通过 `render.repeatHeader: false` 或表格元素 `repeatHeader: false` 单独关闭续页表头。
   - **跨页连续斑马纹（T11）**：默认 `zebraParity: 'continuous'`，按**全局数据行索引**（`chunk.startRowIndex + localRowIdx`）计算奇偶底色（`(globalRowIdx % 2) === 1` 填充斑马纹），跨页衔接不断裂；如需每页重新从第 0 行计算奇偶，可传 `zebraParity: 'chunk'`。同时自定义 `bodyStyle`（字号、字色等）未显式设置 `backgroundColor` 时，不会覆盖斑马纹底色。

---

## 5. 顶层 `IPdfUnitData` 快照结构与坐标系统契约（D9.1）

### 5.1 物理坐标与单位换算约定

| 维度 | 契约规则 | 精确公式 / 常量 |
| --- | --- | --- |
| 持久化坐标单位 | PostScript Points（`pt`，`72 dpi`，`1 pt = 1/72 inch`） | `PT_PER_MM = 72 / 25.4`（`≈ 2.83464567`） |
| 坐标原点与方向 | 页面**左上角**为 `(0, 0)`，`left` 向右递增，`top` 向下递增 | PDF 内容流左下角 Y 轴换算：`pdfY = pageHeight - top - height` |
| 毫米转点（`mm -> pt`） | 保留两位小数四舍五入 | `mmToPt(mm) = Math.round(mm * (72 / 25.4) * 100) / 100` |
| 点转毫米（`pt -> mm`） | 保留两位小数四舍五入 | `ptToMm(pt) = Math.round((pt / (72 / 25.4)) * 100) / 100` |
| 中心旋转与镜像变换 | 绕元素中心 `(cx, cy) = (x + width / 2, pdfY + height / 2)` 顺时针旋转 `angle` 度并支持 `flipX` / `flipY` | `computeElementCenterTransformMatrix({ x, y, width, height }, angle, flipX, flipY)` |

### 5.2 顶层 `IPdfUnitData` 字段表

| 字段名 | 类型 | 必填 | 默认值 | 说明 |
| --- | --- | --- | --- | --- |
| `schema` | `'univer-pdf-unit'` | 是 | `'univer-pdf-unit'` | 快照协议固定标识（`UNIVER_PDF_SCHEMA`） |
| `schemaVersion` | `1` | 是 | `1` | 快照协议固定版本号（`UNIVER_PDF_SCHEMA_VERSION`） |
| `id` | `string` | 是 | `'pdf-' + randomId` | 文档实例唯一 ID |
| `rev` | `number` | 是 | `1` | 单调递增修订版本号（每次变更命令自动 `+1`） |
| `name` | `string` | 是 | `'Untitled PDF'` | 文档标题／导出默认文件名基名 |
| `locale` | `LocaleType` | 否 | `undefined` | 语言环境（启用 PDF/UA 时写入 `/Lang`，默认 `'zh-CN'`） |
| `sourceDocumentRef` | `IPdfSourceDocumentRef` | 否 | `undefined` | 底图 PDF 引用：`{ id, fileName?, mimeType: 'application/pdf', dataUri?, pageCount? }` |
| `document` | `IPdfDocument` | 是 | 单页 A4 | 页面尺寸、边距、页面字典 `pages` 与页面顺序 `pageOrder` |
| `editState` | `IPdfDurableEditState` | 是 | 空元素映射 | 按页持久化的元素表 `elementsByPage` 与绘制层级 `elementOrderByPage` |
| `resourceBindings` | `Record<string, IPdfResourceBinding>` | 否 | `{}` | 内联命名资源字典：`{ id, type: 'image' \| 'pdf' \| 'font', name?, mimeType, dataUri }` |
| `metadata` | `IPdfUnitMetadata` | 否 | `{}` | 数据集定义、样例数据、水印、页眉页脚、Bates 编码、起始页码等扩展元数据 |
| `layers` | `IPdfLayer[]` | 否 | `undefined` | PDF 可选内容组图层（`/OCProperties`）：`{ id, name, visible, locked?, printable? }` |
| `attachments` | `IPdfAttachment[]` | 否 | `undefined` | PDF 内嵌附件（`/Names /EmbeddedFiles`）：`{ id, fileName, mimeType, dataBase64, description? }` |
| `securityPermissions` | `IPdfSecurityPermissions` | 否 | `undefined` | 文档权限元数据声明（打印／复制／修改／批注标记及口令摘要） |
| `signatureEnvelope` | `IPdfSignatureEnvelope` | 否 | `undefined` | 确定性 SHA-256 电子签章信封摘要 |
| `pdfACompliant` | `boolean` | 否 | `false` | 启用后写入 PDF/A-1b XMP Dublin Core `/Metadata` 与 sRGB `/OutputIntents` |
| `accessibilityTagged` | `boolean` | 否 | `false` | 启用后写入 PDF/UA `/MarkInfo` 与 `/StructTreeRoot` 无障碍结构树 |

### 5.3 `document`（`IPdfDocument` / `IPdfPage`）与 `editState`（`IPdfDurableEditState`）字段表

| 路径 | 类型 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `document.pageSize` | `IPdfPageSize` | `{ width: 595.28, height: 841.89, preset: 'A4' }` | 默认页面尺寸（单位 `pt`）。内置预设：`A4`（`595.28×841.89`）、`A4_LANDSCAPE`（`841.89×595.28`）、`A5`（`419.53×595.28`）、`LETTER`（`612×792`）、`RECEIPT_80MM`（`226.77×566.93`）、`INVOICE_240_140`（`680.31×396.85`）、`INVOICE_240_93`（`680.31×263.62`）、`CUSTOM` |
| `document.margins` | `[number, number, number, number]` | `undefined` | 页边距辅助线与自动分页上下安全区 `[top, right, bottom, left]`（单位 `pt`） |
| `document.pages` | `Record<string, IPdfPage>` | — | 页面元数据映射：`{ id, title?, pageSize?, sourcePageNumber?, backgroundColor?: '#ffffff', rotation?: 0 \| 90 \| 180 \| 270, cropBox?: { left, top, width, height } }` |
| `document.pageOrder` | `string[]` | `[defaultPageId]` | 逻辑页面渲染顺序数组 |
| `document.metadata.staticSchemaElements` | `IPdfPageElement[]` | `[]` | 跨所有物理输出页固定叠加的静态母版元素列表（同 `metadata.staticSchemaElements`） |
| `editState.elementsByPage` | `Record<string, Record<string, IPdfPageElement>>` | `{}` | `pageId -> elementId -> IPdfPageElement` |
| `editState.elementOrderByPage` | `Record<string, string[]>` | `{}` | `pageId -> elementId[]`（按底到顶 Z-Order 顺序绘制） |
| `editState.suppressedSourceIds` | `string[]` | `undefined` | 原生底图文本替换时已抑制的源文本 Span ID 列表 |
| `editState.nativeTextSpansByPage` | `Record<string, IPdfNativeTextSpan[]>` | `undefined` | 从导入底图提取或 OCR 注入的原生文本块（`ocrSearchable: true` 时以 `3 Tr` 隐藏可检索层写入） |

### 5.4 所有页面元素共用的基础属性（`IPdfPageElementBase`）

| 字段名 | 类型 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `id` | `string` | 必填 | 页面内唯一元素标识 |
| `type` | `PdfElementType` | 必填 | 元素类型枚举值（见第 6 节） |
| `name` | `string` | 按类型生成 | 元素名称（亦可用作页内锚点目标名） |
| `transform` | `IPdfElementTransform` | `{ left: 72, top: 72, width: 180, height: 32, angle: 0 }` | 边界框与旋转镜像：`{ left, top, width, height, angle?, flipX?, flipY? }`（单位 `pt`） |
| `opacity` | `number` | `1` | 元素不透明度（`0..1`） |
| `hidden` | `boolean` | `false` | 为 `true` 时在预览、导出与缺字扫描中完全跳过 |
| `locked` | `boolean` | `false` | 设计态锁定；`interactiveForm: true` 时映射为 AcroForm 只读标记（`ReadOnly`） |
| `layerId` | `string` | `undefined` | 归属的 `IPdfLayer.id`（导出包裹 `/OC` 标记内容段；图层同时 `visible: false` 且 `printable: false` 时跳过绘制） |
| `bindingField` | `string` | `undefined` | 数据集路径绑定键（如 `'order.orderNo'` 或表格数组键 `'items'`） |
| `fieldKey` / `formFieldName` | `string` | `undefined` | 表单字段键／显式 AcroForm 域名（`/T`）；文本取值优先级 `formFieldName \|\| fieldKey \|\| bindingField` |
| `required` | `boolean` | `false` | 必填校验标记（由 `validatePdfTemplateVariables` 与 AcroForm `Required` 位共同消费） |
| `linkUrl` / `linkDest` / `linkPageIndex` | `string` / `string` / `number` | `undefined` | 超链接动作：外部 URI（`/S /URI`）、内部元素或书签锚点（`#name` -> `/S /GoTo`）或 0 基页码跳转 |
| `colorType` | `'rgb' \| 'cmyk'` | `'rgb'` | 元素级色彩空间输出模式 |
| `altText` | `string` | `undefined` | PDF/UA 结构元素替代文本（`/Alt`） |

---

## 6. 页面元素 Schema 详表（`IPdfPageElement` 全变体，D9.2）

### 6.1 `TEXT` 文本元素（`type: 'text'`，`IPdfTextElement`）

| 字段名 | 类型 | 默认值 | 渲染行为说明 |
| --- | --- | --- | --- |
| `content` | `string` | `''` | 原始文本或含占位符模板文本 |
| `bindingField` / `fieldKey` / `formFieldName` | `string` | `undefined` | 动态字段绑定路径；在 `interactiveForm: true` 且存在 `formFieldName \|\| fieldKey` 时生成交互式 `PDFTextField` |
| `textFormat` | `'plain' \| 'inline-markdown'` | `'plain'` | `'inline-markdown'` 解析 `**粗体**`、`*斜体*`、`~~删除线~~`、`` `代码` `` 与 `[文本](链接)` |
| `richSpans` | `IPdfRichTextSpan[]` | `undefined` | 混合样式富文本片段数组：`{ text, bold?, italic?, color?, fontSize?, underline?, strikethrough?, code?, backgroundColor?, linkUrl?, linkDest?, linkPageIndex? }` |
| `overflow` | `'clip' \| 'shrink' \| 'expand'` | `'clip'` | `'clip'` 固定框内双重裁切；`'shrink'` 自动缩小字号适应框高；`'expand'` 自动纵向撑高并推挤下方元素／跨页拆分 |
| `autoFitFontSize` | `boolean` | `false` | 开启后当文本超出固定框且 `overflow !== 'expand'` 时按 `0.5pt` 递减字号 |
| `minFontSize` | `number` | `6` | `autoFitFontSize` / `overflow: 'shrink'` 缩字下限（单位 `pt`） |
| `dynamicFontSize` | `{ min: number; max: number; fit?: 'horizontal' \| 'vertical' }` | `undefined` | `0.25pt` 二分精度双向动态字号（优先于 `autoFitFontSize`） |
| `columns` / `columnGapPt` | `number` / `number` | `1` / `12` | 文本框内多栏流式排版（`1..3` 栏，栏间距默认 `12pt`） |
| `requiredVariables` | `string[]` | `undefined` | 显式声明必填变量路径列表 |
| `style` | `IPdfTextStyle` | 见下 | `fontSize: 12`、`fontWeight: 'normal'`、`italic: false`、`underline: false`、`strikethrough: false`、`characterSpacing: 0`、`color: '#1f2329'`（导出缺省 RGB `0.12, 0.14, 0.16`）、`backgroundColor`、`borderColor`、`borderWidth`、`textAlign: 'left'`（支持 `'left' \| 'center' \| 'right' \| 'justify'`）、`verticalAlign: 'top'`（创建器默认 `'middle'`，支持 `'top' \| 'middle' \| 'bottom'`）、`lineHeight: 1.38`（富文本／缩字 `1.4`）、`padding: 4` |

### 6.2 `TABLE` 动态与静态表格元素（`type: 'table'`，`IPdfTableElement`）

| 字段名 | 类型 | 默认值 | 渲染与分页说明 |
| --- | --- | --- | --- |
| `columns` | `IPdfTableColumn[]` | 必填 | 列定义：`{ id, header, field, widthRatio, align?: 'left' \| 'center' \| 'right', verticalAlign?: 'top' \| 'middle' \| 'bottom', format?: 'text' \| 'number' \| 'currency' \| 'percent', decimals?, currencySymbol?: '¥', summaryType?: 'none' \| 'sum' \| 'avg' \| 'count', autoFitFontSize?, minFontSize?: 6 }`。列宽按 `(widthRatio / sum(widthRatio)) * tableWidth` 分配 |
| `rows` | `string[][]` | `[]` | 静态／兜底二维行数据（当未绑定动态数组或运行期未提供对应数组时使用） |
| `bindingField` | `string` | `undefined`（设计器新建默认 `'items'`） | 绑定运行期 `data[bindingField]`（支持对象数组 `Array<Record<string, unknown>>` 按 `col.field` 取值，或二维数组 `unknown[][]`） |
| `showHead` | `boolean` | `true` | 是否显示并预留表头行高度 |
| `headerHeight` / `rowHeight` | `number` / `number` | `26` / `24` | 固定表头行高与固定数据／汇总行高（单位 `pt`） |
| `repeatHeader` | `boolean` | `true` | 跨页续表时是否在后续页重复绘制表头（可被 `render.repeatHeader` 覆盖） |
| `pagination` | `'auto' \| 'none'` | `'auto'` | 超出单页容量时自动新增续页或单页截断并发出 `TABLE_OVERFLOW`（可被 `render.tablePagination` 覆盖） |
| `zebraStripeColor` / `stripedColor` | `string` | `undefined` | 奇数索引数据行（0 基第 1、3、5…行）交替底色 |
| `zebraParity` | `'continuous' \| 'chunk'` | `'continuous'` | `'continuous'` 按全局数据行索引奇偶连续交替；`'chunk'` 每页从本页第 0 行重新起算 |
| `avoidOrphanHeader` | `boolean` | `true` | 当起始位置不足以容纳“表头 + 至少 1 行数据（含小计行预算）”时整体顺延至下一页顶部 |
| `autoFitFontSize` / `minFontSize` | `boolean` / `number` | `false` / `6` | 整表默认溢出缩字开关与最小字号（单列 `col.autoFitFontSize` / `col.minFontSize` 可覆盖） |
| `showPageSubtotal` / `pageSubtotalLabel` | `boolean` / `string` | `false` / `'本页小计'` | 每页末尾追加仅聚合当页行的本页小计行（占用 1 个固定 `rowHeight` 槽位） |
| `showGrandTotal` / `grandTotalLabel` | `boolean` / `string` | `false` / `'总计'` | 最后一个分块末尾追加聚合全表所有行的总计行（占用 1 个固定 `rowHeight` 槽位） |
| `merges` | `IPdfTableMerge[]` | `undefined` | 单元格合并：`{ row, col, rowSpan, colSpan }`（0 基全局数据行／列索引） |
| `cellStyles` | `Record<string, IPdfTableCellStyle>` | `undefined` | 按 `'rowIndex:colIndex'` 覆盖单元格字号、颜色、对齐、背景色与独立四周边框 |
| `borderColor` / `borderWidth` / `borderStyle` / `borderWidths` | `string` / `number` / `'solid' \| 'dashed' \| 'dotted'` / `IPdfTableBorderWidths` | `'#cbd5e1'` / `0.75` / `'solid'` / `undefined` | 表格网格线颜色、粗细、实虚线样式与 `{ top, right, bottom, left }` 分边线宽 |
| `headerStyle` / `bodyStyle` | `IPdfTextStyle` | 表头 `10pt bold #f1f5f9 padding:5`；表体 `9.5pt padding:5` | 表头与表体默认文本样式 |

**单元格数值格式化规则（`formatPdfTableCell`）**：
- `'text'`（默认）：`String(rawValue)`（`null` / `undefined` 输出 `""`）。
- `'number'`：千分位逗号分组，小数位由 `col.decimals`（`0..8`）控制。
- `'currency'`：`${负号}${currencySymbol ?? '¥'}${千分位数值}`，默认 `decimals: 2`（如 `'358.5'` -> `'¥358.50'`）。
- `'percent'`：若输入字符串已以 `'%'` 结尾则保留原百分数数值，否则乘以 `100` 后按 `decimals ?? 2` 格式化并附加 `'%'`（如 `'0.985'` 且 `decimals: 1` -> `'98.5%'`）。

### 6.3 `IMAGE` 图片元素（`type: 'image'`，`IPdfImageElement`）

| 字段名 | 类型 | 默认值 | 缩放对齐数学公式与裁切规则 |
| --- | --- | --- | --- |
| `src` / `resourceId` / `bindingField` | `string` | `''` | 图片源优先级：运行期 `data[bindingField]`（非空字符串） -> `resourceBindings[resourceId].dataUri` -> `src`（支持 PNG/JPEG Data URI 或可拉取 URL；自动解析 JPEG EXIF Orientation `1..8`） |
| `fit` | `'contain' \| 'cover' \| 'fill'` | `'contain'` | `'fill'` 拉伸铺满目标框 `(width, height)`；`'contain'` 按 `scale = min(W / iw, H / ih)` 等比完整容纳；`'cover'` 按 `scale = max(W / iw, H / ih)` 等比铺满并启用 PDF 矩形裁切（`needsClip = true`） |
| `objectPosition` | `string` | `'center'` | 九宫格与百分比对齐（`'top-left'`、`'top'`、`'top-right'`、`'left'`、`'center'`、`'right'`、`'bottom-left'`、`'bottom'`、`'bottom-right'` 或 `'25% 75%'`）：解析水平系数 `ax ∈ [0, 1]`（左 `0`、中 `0.5`、右 `1`）与顶距系数 `ayTop ∈ [0, 1]`（上 `0`、中 `0.5`、下 `1`），计算绘制起点 `drawX = box.x + (box.width - drawWidth) * ax`、`drawY = box.y + (box.height - drawHeight) * (1 - ayTop)`（`computeImageFitPlacement`） |
| `crop` | `IPdfImageCrop` | `undefined` | 非破坏性内缩裁切比例 `{ left, top, right, bottom }`（单边范围 `0..0.9`，对边之和上限 `0.95`），导出时压入 `q clipX clipY clipW clipH re W n ... Q` 硬件裁切路径 |

### 6.4 `BARCODE` 与 `QRCODE` 条码／二维码元素（`type: 'barcode' | 'qrcode'`）

| 字段名 | 类型 | 默认值 | 支持码制与几何规则 |
| --- | --- | --- | --- |
| `barcodeFormat` | `PdfBarcodeFormat` | `'CODE128'`（`QRCODE` 元素固定为 `'qrcode'`） | 全矢量编码与绘制，支持全部一维／二维／四态邮政码制：<br>• **锁定纵横比二维矩阵与堆叠码**（`ASPECT_RATIO_LOCKED_BARCODE_TYPES`）：`qrcode`（静区 `quietZone = 1` 模块）、`datamatrix`（ECC200，静区 `1` 模块）、`gs1datamatrix`（FNC1 + GS1 AI 解析，静区 `1` 模块）、`pdf417`（紧凑堆叠二维条码）。通过 `computeBarcodeLayoutBox` 按 `scale = min(W / intrinsicW, H / intrinsicH)` 在元素框内**等比居中信箱化（Letterbox）**，绝不拉伸变形。<br>• **一维线性条码**（水平铺满元素宽度）：`code128`、`gs1-128`（`gs1_128`）、`code39`、`ean13`、`ean8`、`upca`（`upc`）、`upce`、`itf14`、`nw7`（`codabar`，自动补齐起止符 `A..A`）。<br>• **四态邮政码**：`japanpost`（日本邮政客户条码，Modulo-19 校验与四态长／升／降／轨高度比 `1`、`2/3`、`2/3`、`1/3`） |
| `content` / `bindingField` | `string` | 条码 `'12345678'`；二维码 `'https://univer.ai'` | 支持模板占位符与 `bindingField` 动态取值；空值或数字位数不足时按 `normalizeBarcodePayloadForFormat` 规范化校验位 |
| `displayValue` | `boolean` | 一维码 `true`；`QRCODE` 与 `japanpost` 默认 `false` | 控制是否在条码下方预留文本高度（一维码 `min(12, max(8, height * 0.24))`、`japanpost` `min(10, max(7, height * 0.22))`）并居中绘制可读字符（等价 `showText` 语义） |
| `foregroundColor` / `barColor` / `textColor` / `backgroundColor` | `string` | 条色 `'#111827'`；底色 `'#ffffff'` | 条块颜色（`barColor ?? foregroundColor`）、可读文本颜色（`textColor ?? barColor ?? foregroundColor`）与背景底色 |

### 6.5 几何图形、签章、列表、表单与批注元素汇总表

| 元素类型（`PdfElementType`） | 核心专有字段与默认值 | 导出渲染行为 |
| --- | --- | --- |
| `SHAPE`（`'shape'`） | `shapeType: 'rect' \| 'line' \| 'ellipse' \| 'highlight'`、`fillColor`、`strokeColor`、`strokeWidth: 1`、`dashArray`、`startArrow`、`endArrow` | 矢量绘制矩形、椭圆、带箭头直线或半透明荧光色块（`highlight` 默认 `opacity: 0.38`、`strokeWidth: 0`） |
| `LINE`（`'line'`） | `strokeColor: '#2663eb'`、`strokeWidth: 1.5`、`startArrow`、`endArrow`、`dashArray` | 沿边界框垂直中线绘制矢量线段及可选起止三角箭头 |
| `ELLIPSE`（`'ellipse'`） | `fillColor`、`strokeColor`、`strokeWidth: 1.5`、`dashArray` | 框内居中矢量椭圆 |
| `POLYGON`（`'polygon'`） | `points?: Array<{ x, y }>`（`0..1` 归一化顶点）、`sides: 6`（`3..24`）、`innerRadiusRatio`（星形内径比）、`fillColor`、`strokeColor`、`strokeWidth: 1.5`、`dashArray` | 通过 `resolvePolygonNormalizedPoints` 生成闭合矢量多边形／星形路径 |
| `SVG`（`'svg'`） | `svgContent: string` | 解析 `<path>`、`<rect>`、`<circle>`、`<ellipse>`、`<line>`、`<polyline>`、`<polygon>` 与 `<g transform>` 矩阵直接输出原生 PDF 矢量路径 |
| `STAMP`（`'stamp'`） | `stampShape: 'oval' \| 'circle' \| 'rect'`（默认 `'oval'`）、`primaryText`、`secondaryText`、`color: '#dc2626'`、`opacity: 0.85` | 绘制双圈椭圆／圆形或矩形印章边框，并在内部居中绘制粗体主副章文（副文前自动冠 `★ `） |
| `LIST`（`'list'`） | `listType: 'bullet' \| 'ordered' \| 'check'`、`presetId`、`overflow: 'clip' \| 'expand'`、`startNumber: 1`、`itemLevels`（`0..8` 缩进层级）、`items: string[]`、`style` | 支持圆点（`•` / `◦`）、有序编号与勾选列表项，每项独立解析模板变量；`overflow !== 'clip'` 时支持跨页续排 |
| `CHECKBOX`（`'checkbox'`） | `label: string`、`checked: boolean`、`style` | 默认平面模式绘制勾选框与 `[X] ` / `[ ] ` 标签；`interactiveForm: true` 时生成标准 `PDFCheckBox` 交互控件 |
| `CIRCLE_MARK`（`'circleMark'`） | `checked?: boolean`、`content?: 'true' \| 'false' \| string`、`strokeColor: '#1B1C1F'`、`strokeWidthMm: 0.6` | 预印单据套打画圈标记：仅当选中（`true` / `'true'` / `'1'` / `1`）时按 `CIRCLE_MARK_BEZIER_KAPPA = 0.5522847498` 绘制四段三次贝塞尔精确椭圆圈 |
| `RADIO_GROUP`（`'radioGroup'`） | `options: string[]`、`value: string`、`direction: 'horizontal' \| 'vertical'`、`style` | 平面模式输出 `(*) ` / `( ) ` 选项组；`interactiveForm: true` 时生成 `PDFRadioGroup` |
| `SELECT`（`'select'`） | `options: string[]`、`value: string`、`placeholder`、`style` | 平面模式绘制带边框选中文本（空值回退 `placeholder`）；`interactiveForm: true` 时生成 `PDFDropdown`（含中文自定义 `/AP` 外观流） |
| `DATE_TIME`（`'dateTime'`） | `dateKind: 'date' \| 'time' \| 'dateTime'`、`format: string`、`value: string`、`locale`、`align`、`fontSize`、`color`、`backgroundColor` | 按 `formatPdfDateTimeValue` 格式化日期时间并支持动态绑定与交互式文本域导出 |
| `SIGNATURE`（`'signature'`） | `label`、`signerName`、`signedAt`、`reason`、`signatureDataUri`、`style` | 平面模式绘制签字基线与手写签名图片／签署人信息；`interactiveForm: true` 时生成 `/FT /Sig` 签名域 Widget |
| `INK`（`'ink'`） | `paths: IPdfInkPoint[][]`、`strokeColor`、`strokeWidth: 2` | 按元素内相对点集绘制自由手写批注折线轨迹 |
| `ANNOTATION`（`'annotation'`） | `annotationType: 'highlight' \| 'underline' \| 'strikeout' \| 'squiggly' \| 'stickyNote'`、`color`、`opacity`、`author`、`comment`、`status`、`replies` | 同时绘制平面可见批注标记并写入标准 PDF `/Annot` 字典（含 `/QuadPoints` 与回复串 `/Contents`） |
| `REDACTION`（`'redaction'`） | `fillColor: '#000000'`、`overlayLabel` | 遮盖密文区域并从底图原生内容流与相交文本元素中物理剥离被覆盖字符，不可通过复制恢复 |

---

## 7. `IPdfUnitMetadata` 元数据与打印硬件补偿字段契约（D9.3）

| 字段路径 | 类型 | 默认值 | 精确行为说明 |
| --- | --- | --- | --- |
| `metadata.startPageNumber` | `number` | `1` | 1 基起始页码偏移量：`startPageOffset = Math.max(1, Number(startPageNumber ?? 1) \| 1)`，作用于全文 `{{page}}` 与 `{{totalPages}}` 计算；批量合并套打（`exportBatchPdfBytes`）时跨记录自动累加页数 |
| `metadata.watermarkText` | `string` | `''` | 斜向半透明防伪水印文本（当 `watermarkConfig.enabled !== false` 时生效；若同时设置 `watermarkConfig.text` 则优先取 `watermarkConfig.text`） |
| `metadata.watermarkConfig` | `IPdfWatermarkConfig` | `{ enabled: true, fontSize: 16, opacity: 0.14, angle: 28, tiled: true }` | 结构化水印样式：`enabled`、`text`、`fontSize`（钳制 `8..72pt`）、`color`、`opacity`（钳制 `0.03..0.95`）、`angle`（旋转角度）、`tiled`（默认平铺，设为 `false` 时单条居中放大 `1.5x`） |
| `metadata.headerFooterConfig` | `IPdfHeaderFooterConfig` | `undefined` | 结构化页眉页脚：`{ enabled?, headerLeft?, headerCenter?, headerRight?, footerLeft?, footerCenter?, footerRight?, fontSize?: 9, color?: '#4E5565', marginPt?: 20, skipFirstPage?: false }` |
| `metadata.batesConfig` | `IPdfBatesConfig` | `undefined` | 档案／法务 Bates 连续编号：`{ enabled?, prefix?: '', suffix?: '', startNumber?: 1, digits?: 6, position?: 'topRight' \| 'topLeft' \| 'bottomRight' \| 'bottomLeft' }`，按 `formatBatesNumber(batesConfig, pIndex)` 生成（如 `DOC-000001`） |
| `metadata.excludeBasePdfOnExport` | `boolean` | `false` | **套打剥离底图开关**：设为 `true` 时导出／打印跳过复制 `sourceDocumentRef` 底图 PDF 页面与非白背景填充（仅保留底图页面物理尺寸并在空白页上精准输出叠加数据元素）；静默打印亦可通过 `ISilentPrintOptions.excludeBasePdf` 按次覆盖 |
| `options.printerOffsetXMm` / `options.printerOffsetYMm` | `number` | `0` / `0` | **针式／热敏走纸硬件偏移补偿（运行期导出与静默打印选项，单位 `mm`）**：在 `IPdfExportOptions` 或 `ISilentPrintOptions` 中传入，按 `offsetXPt = mmToPt(printerOffsetXMm)`、`offsetYPt = mmToPt(printerOffsetYMm)` 平移所有页面元素输出位置，**绝不污染设计快照坐标** |
| `metadata.datasets` | `IPdfDatasetSchema[]` | `undefined` | 设计器可选数据集字段字典声明：`{ code, name, fields: Array<{ key, label, type, sampleValue?, columns? }> }` |
| `metadata.sampleData` | `Record<string, unknown>` | `undefined` | 模板自带预览样例数据；当 `exportPdfBytes(snapshot, runtimeData)` 的 `runtimeData` 为 `undefined` 时自动作为 `effectiveData` 使用 |
| `metadata.staticSchemaElements` | `IPdfPageElement[]` | `[]` | 在每个物理输出页叠加渲染的静态母版元素数组 |
| `metadata.colorType` | `'rgb' \| 'cmyk'` | `'rgb'` | 文档默认色彩空间模式（可被单元素 `el.colorType` 或 `options.colorType` 覆盖） |
| `metadata.bookmarks` | `IPdfBookmarkItem[]` | `undefined` | 导出为 PDF 目录书签树（`/Outlines`）：`{ id, title, pageIndex, topOffsetPt?, children? }` |
| `metadata.attachments` | `IPdfAttachment[]` | `undefined` | 同顶层 `attachments`，导出写入 `/Names /EmbeddedFiles` |
| `metadata.pdfACompliant` / `metadata.accessibilityTagged` | `boolean` | `false` | 同顶层同名开关，可被 `IPdfExportOptions` 按次覆盖 |
| `metadata.sanitized` | `boolean` | `false` | 经 `sanitizePdfUnit` 清理后置为 `true`，导出时清空 `/Title`、`/Author`、`/Creator`、`/Producer` 等文档信息字典 |

---

## 8. 占位符、页码令牌与数据绑定解析语义（D9.4）

`resolveTemplateString(raw, bindingField, data, pageMeta)` 按以下确定性顺序解析文本：

### 8.1 系统页码与日期令牌表（大小写不敏感）

设 `startPageOffset = Math.max(1, Number(snapshot.metadata?.startPageNumber ?? 1) || 1)`，`pIndex` 为当前物理输出页的 `0` 基索引（`0 <= pIndex < totalPhysicalPages`），`totalPhysicalPages` 为分页展开后的总物理页数：

| 占位符令牌 | 精确计算公式 | 示例（`startPageNumber = 1`，共 `3` 页，第 `1` 页 `pIndex = 0`） | 示例（`startPageNumber = 5`，共 `3` 页，第 `3` 页 `pIndex = 2`） |
| --- | --- | --- | --- |
| `{{page}}` / `{{currentPage}}` / `{page}` / `{currentPage}` | `String(startPageOffset + pIndex)` | `'1'` | `'7'` |
| `{{totalPages}}` / `{totalPages}` | `String(startPageOffset + totalPhysicalPages - 1)` | `'3'` | `'7'` |
| `{{date}}` / `{date}` | `data?.date != null ? String(data.date) : nowIso.slice(0, 10)` | `'2026-01-31'` | `'2026-01-31'` |
| `{{dateTime}}` / `{dateTime}` | `data?.dateTime != null ? String(data.dateTime) : YYYY-MM-DD HH:mm` | `'2026-01-31 08:00'` | `'2026-01-31 08:00'` |
| `{{title}}`（仅 `headerFooterConfig`） | `snapshot.name \|\| 'Untitled PDF'` | `'月度经营简报'` | `'月度经营简报'` |

### 8.2 动态数据绑定与内联变量／表达式解析规则

1. **原型链污染防护**：所有运行期对象与 JSON 字符串统一通过 `parseSafeKeyValueRecord` 与 `safeLookupVariablePath` 解析，在任意嵌套深度拒绝并剥离 `__proto__`、`constructor`、`prototype` 键。
2. **元素级 `fieldKey || bindingField` 绑定**：
   - 若 `data` 中对应路径值 `bound` 存在且非 `null` / `undefined`：
     - 若 `bound` 为普通对象或 JSON 对象字符串（如 `'{"name":"华东仓"}'`），以其键值字典解析 `content` 中的多变量占位符（回退读取外层 `data`）；
     - 若 `content` 不含内联表达式令牌，则整段文本直接替换为 `String(bound)`；
     - 若 `content` 含内联表达式令牌，则以 `data` 解析所有内联令牌。
3. **内联变量与安全表达式语法（线性 `O(n)` 无回溯扫描器 `scanTemplateExpressionTokens`）**：
   - 支持三种内联占位语法：`{field}`、`${field}`、`#{field}`（支持点分路径如 `${order.customer.name}`，以及无 `eval` 安全算术／比较／三元表达式如 `{qty * price}`、`${amount >= 1000 ? '大额' : '常规'}`）。
   - 双花括号 `{{...}}` 专用于系统页码／日期令牌，不作为业务字段名扫描。
4. **缺失值回退语义（Missing Value Fallback）**：
   - 当传入了非空 `data` 对象且字段路径在 `data` 中不存在、值为 `undefined` 或 `null` 时，`{field}`、`${field}`、`#{field}` 统一回退替换为空字符串 `""`（不残留原始占位符文本）。
   - 当未传入任何 `data`（或传入空对象 `{}` 且使用单花括号 `{field}` 设计态预览）时：`{field}` 保留原占位文本以便设计态识别，而 `${field}` 与 `#{field}` 始终替换为空字符串 `""`。
   - 语法非法表达式（如未闭合引号或未知函数调用）原样保留 `rawToken`，不抛出运行期异常。

---

## 9. 结构化失败诊断与告警契约（D9.5、U9）

### 9.1 `PdfRenderError` 异常结构

当字体加载不可用（默认 `fallback: 'error'`）或子集字体缺字（默认显式传 `render.fonts` 时 `missingGlyph: 'error'`）时，抛出 `PdfRenderError extends Error`：

| 属性 | 类型 | 触发场景与契约保证 |
| --- | --- | --- |
| `name` | `'PdfRenderError'` | 固定错误名 |
| `code` | `'FONT_UNAVAILABLE' \| 'MISSING_GLYPH'` | 机器可判读主错误码 |
| `failedFonts` | `IPdfFailedFontEntry[] \| undefined` | `code === 'FONT_UNAVAILABLE'` 时携带，按尝试顺序记录每个失败候选字体 |
| `missingGlyphs` | `IPdfMissingGlyphItem[] \| undefined` | `code === 'MISSING_GLYPH'` 时携带，按 `(pageId, elementId)` 列出缺失字符与 `U+XXXX` 码位 |

### 9.2 `IPdfFailedFontEntry.kind`（`PdfFontFailureKind`）五类细分语义

| `kind` 值 | `status` 字段 | 精确触发条件 |
| --- | --- | --- |
| `'network'` | `undefined` | `fetch(url)` 抛出网络／跨域／连接中断异常，或读取响应流 `arrayBuffer()` 失败 |
| `'http'` | HTTP 状态码（如 `404`、`403`、`500`） | `fetch(url)` 返回 `!resp.ok`（非 2xx 响应） |
| `'integrity'` | `undefined` | 子资源完整性校验失败（`sha256-` / `sha384-` / `sha512-` 摘要不匹配、不支持的 SRI 算法前缀或运行环境缺少 Web Crypto） |
| `'empty'` | `undefined` | 字体字节长度为 `0`（空 `Uint8Array` 或 HTTP 200 空响应体），或字体条目既未提供 `bytes` 也未提供非空 `url` |
| `'format'` | `undefined` | 字节非空但非合法静态 TrueType `glyf` 字体（SFNT 头签名错误、缺少必需表 `cmap`/`glyf`/`head`/`hhea`/`hmtx`/`loca`/`maxp` 或表结构损坏） |

### 9.3 `IPdfRenderWarning`（`onWarning`）非阻断诊断码

| `warning.code` | 触发条件 | `details` 结构化载荷 |
| --- | --- | --- |
| `'FONT_FALLBACK_ACTIVATED'` | 候选字体全部失败且显式配置了 `fallback: 'raster-hd' \| 'cid-vector'` | `{ fallback: PdfFontFallbackPolicy, failedFonts: IPdfFailedFontEntry[] }` |
| `'MISSING_GLYPH'` | 子集字体缺少文档字符且配置为 `missingGlyph: 'warn'` | `{ chars: string[], codePoints: string[] }`（顶层含 `pageId`、`elementId`） |
| `'TABLE_OVERFLOW'` | 表格数据行数超出单页容量且配置了 `tablePagination: 'none'` | `{ pageId, elementId, capacityRows, actualRows, overflowRows }` |

---

## 10. 通用保真验收样例与黄金期望基线（S1–S7、U4）

仓库内置不依赖任何宿主业务字段的 7 组已填数据快照生成器 `createPdfBrowserFidelitySamples()`（亦可通过浏览器入口 `io.createFidelitySamples()` 获取）及配套结构化黄金期望基线：
- **编程式契约期望导出**：`createPdfBrowserFidelityExpectations()` / `PDF_S1_S7_FIDELITY_EXPECTATIONS`（自 `@yudaocode/univer-pdfs` 导出）。
- **静态 JSON 黄金夹具**：`@yudaocode/univer-pdfs/fixtures/pdf-s1-s7-fidelity-v1.json`（包含 `S1`–`S7` 的 `id`、`sampleKey`、`title`、`inputSnapshot`、`renderScenario` 及 `expected.{ pageCount, tableRowsPerPage, extractableTextSnippetsByPage, embedsType0SubsetFont, usesRasterTextImages, expectedErrorWhenStrict }`）。
- 由单测 `packages/pdfs/src/__tests__/pdf-s1-s7-browser-fidelity.spec.ts` 与真实 Chrome 端到端测试 `e2e/07-pdf-s1-s7-browser-view-and-export.spec.ts` 持续回归守护，确保 JSON 夹具与实时 `exportPdfBytes` 二进制输出 100% 一致。
