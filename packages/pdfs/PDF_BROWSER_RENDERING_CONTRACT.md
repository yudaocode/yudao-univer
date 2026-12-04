# PDF 浏览器统一预览与导出契约（表格排版与中文字体保真）

本文档定义 `@yudaocode/univer-pdfs`（`exportPdfBytes`、`calculatePdfTableRowCapacity`）以及 `@yudaocode/univer-runtime-bundle` 浏览器入口（`browser/pdf.js`、`browser/pdf-workbench.js` 的 `mountPdf` 与 `io.encodePdf`）在浏览器端从已填数据的 `IPdfUnitData` 快照生成只读预览与导出 PDF 二进制时的公开契约。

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
   - 生成的 PDF 元数据保持中立通用：`/Producer` 与 `/Creator` 固定为 `Univer PDF Engine (@yudaocode/univer-pdfs)`。
4. **快照零污染（A4）**：
   - 预览与导出前内部深拷贝快照；`render.fonts`、告警回调等宿主运行期参数**绝不写入或修改**传入的 `IPdfUnitData`（`resourceBindings`、`metadata` 等保持原状，字体文件不会进入模板）。

---

## 2. 接口形态（`IPdfBrowserRenderOptions`）

```ts
export type PdfCjkTextMode = 'raster-hd' | 'cid-vector' | 'subset-ttf';
export type PdfFontFallbackPolicy = 'error' | 'raster-hd' | 'cid-vector';
export type PdfMissingGlyphPolicy = 'error' | 'warn';
export type PdfTablePaginationMode = 'auto' | 'none';
export type PdfZebraParityMode = 'continuous' | 'chunk';

export interface IPdfFontSource {
  /** 可选字体族标识（用于诊断信息展示） */
  family?: string;
  /** 字重：'normal'（默认常规体）或 'bold'（专用粗体字库） */
  weight?: 'normal' | 'bold';
  /** 宿主直接传入的 TrueType (.ttf) 字节 */
  bytes?: Uint8Array | ArrayBuffer;
  /** 宿主在同源或 CDN 托管的 TrueType (.ttf) 地址（内部按 url+integrity 内存缓存） */
  url?: string;
  /** 可选子资源完整性摘要（支持 sha256- / sha384- / sha512-），不匹配时按加载失败处理 */
  integrity?: string;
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
  /** 子集字体缺字策略：默认 `'warn'`（通过 onWarning 报告 MISSING_GLYPH）；设为 `'error'` 时抛 PdfRenderError('MISSING_GLYPH') */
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

## 3. 中文字体加载、回退顺序、缺字诊断与粗斜体约定（F1–F6）

1. **宿主提供字体与可选字库包辅助函数（F1、F2）**：
   - 运行时包内不捆绑任何中文字体文件，也不在 `dependencies` 中引入字库依赖；常规安装与非 PDF 功能零字库下载。
   - 宿主可直接传入自托管 `render.fonts`，或调用纯辅助函数 `createPdfCjkFontSources({ version, baseUrl, weights, family, integrity })`（浏览器入口亦挂载为 `io.createCjkFontSources`）生成指向独立开放许可字库包 `@yudaocode/univer-pdf-fonts`（默认固定版本 `1.0.0`，`SIL Open Font License 1.1` 静态 TrueType `NotoSansSC-Regular.ttf` / `NotoSansSC-Bold.ttf`，自带 `sha384` SRI）或宿主自定义 `baseUrl` 的标准 `IPdfFontSource[]` 条目，并仅请求所需字重（默认 `weights: 'normal'`，仅请求常规体；同时传入常规与粗体时，仅当文档存在粗体文本才请求粗体文件）。
   - 启用 `subset-ttf` 时，按文档实际用到的 Unicode 码位提取子集并写入 `Type0` + `CIDFontType2` + 内嵌 `FontFile2` + `ToUnicode` 映射表；中文、西文、数字与全角标点统一走同一套矢量字形度量，文字可选中、可搜索、可复制，不产生文本 PNG 位图。
2. **显式 `render.fonts` 严格隔离与失败错误码（F3、F4）**：
   - 当宿主显式传入 `render.fonts` 时：
     - 候选字体按数组顺序依次尝试加载与解析，任一候选成功即使用该字体；
     - **绝不回退读取** `customFontBytes` 或快照内嵌的 `resourceBindings` 字体资源；
     - 所需字重的候选全部失败（网络异常、HTTP 非 2xx、`integrity` 校验不匹配、空字节、损坏文件或非 TrueType `glyf` 格式）时，默认 `fallback: 'error'` **立即抛出 `PdfRenderError`**（`err.code === 'FONT_UNAVAILABLE'`，`err.failedFonts` 列出每个候选的索引、`family`、`weight`、`url` 与具体原因），不静默改用其他输出方式。
   - 未显式传入 `render.fonts` 时，保持原有行为不变。
3. **缺字诊断（F5）**：
   - 在 `subset-ttf` 下，生成前扫描全部页面可见文本与表格单元格（含数值／货币／百分比格式化后的符号），对比所选字体 `cmap`，按 `(pageId, elementId)` 聚合缺失字符数组 `chars` 与码位列表 `codePoints`（如 `'U+9F98'`、`'U+1F680'`）：
     - **显式传入 `render.fonts` 时默认 `missingGlyph: 'error'`**（未显式传入 `render.fonts` 时默认 `'warn'`）：抛出 `PdfRenderError`（`err.code === 'MISSING_GLYPH'`，`err.message` 与 `err.missingGlyphs` 均定位到具体页面、元素与码位）。
     - 显式传 `missingGlyph: 'warn'` 时：逐元素调用 `onWarning({ code: 'MISSING_GLYPH', pageId, elementId, details })` 明确告警。
4. **免字库 `cid-vector` 与 CMap 失败诊断**：
   - `cid-vector` 默认不启用，仅在显式指定 `cjkTextMode: 'cid-vector'` 时输出未嵌入轮廓的 `STSong-Light` + `/UniGB-UTF16-H` + `/ToUnicode` CMap 流，内容流 `Tj` 不写入前导 UTF-16BE BOM（`FEFF`），确保 PDFBox 与 PDF.js 提取文本无替代字符。
   - 浏览器查看器与底图渲染器通过受控 `CMapReaderFactory` 监控 `.bcmap` 加载；一旦 CMap 拉取失败立即抛出 `BrowserPdfRuntimeError('CMAP_LOAD_FAILED')`，避免静默渲染空白。
5. **粗体与斜体实现方式（F6）**：
   - **粗体（`fontWeight: 'bold'`）**：若 `render.fonts` 中同时提供了可用的 `weight: 'bold'` TrueType 字体文件，则单独子集嵌入第二套粗体 `Type0` 字体并使用真实粗体字形；若未提供独立粗体字库，则采用 PDF 内容流描边加粗模拟（`2 Tr` 填充并描边，线宽 `fontSize * 0.032`）。
   - **斜体（`italic: true`）**：矢量路径统一采用 PDF 文本仿射倾斜矩阵（`[1, 0, 0.2126, 1, x, y] Tm`，约 `12°` 斜切）模拟。

---

## 4. 三模式统一断行规则与单元格裁切／分页承诺（T1–T11）

1. **三种 `cjkTextMode` 统一断行契约（T4，对外承诺）**：
   - `subset-ttf`、`cid-vector` 与 `raster-hd` 三条文本与单元格绘制路径共用同一套分词断行函数 `wrapMixedCjkAndLatinLines(text, maxWidthPt, measureFn)`：
     - 显式换行符 `\n`（兼容 `\r\n`）强制分段；
     - 汉字、假名、韩文及全角标点符号按**单字**粒度参与换行；
     - 连续西文／数字／ASCII 符号构成单词词元（Word Token），优先在空格边界整词换行，行首不保留前导折行空格；
     - 当单个超长西文单词自身宽度超过可用行宽时，自动退化为**按字符**逐字切分折行，确保绝不水平越界。
     - 注：三种模式断行算法完全一致；因底层字形实际字宽表不同（`subset-ttf` 用内嵌字体 `hmtx` 精确字宽，`cid-vector` 用 CJK 全角／ASCII 字宽估算，`raster-hd` 用浏览器 Canvas `measureText` 字宽），极端临界宽度下折行点仅受字库自身字宽差异影响。
2. **固定行高与严格框内裁切承诺（T3、T5、可选 T6）**：
   - 表格使用固定 `headerHeight`（默认 `26pt`）与 `rowHeight`（默认 `24pt`），行高不随单元格文本内容膨胀。
   - **裁切承诺（T5）**：在全部三种模式（含 `subset-ttf`、`cid-vector`、`raster-hd` 及纯西文路径）下，每个文本框与表格单元格均同时执行双重边界保护：
     1. **垂直行基线截断**：逐行排版时，若下一行文本底部超出单元格内边距下沿，立即停止绘制后续行；
     2. **PDF 图形状态矩形裁切（`q x y w h re W n ... Q`）**：矢量路径在单元格／文本框矩形内压入硬件裁切路径（`raster-hd` 画布本身亦按固定像素框裁切），保证任何字形绝不溢出到相邻列或下一行。
   - **可选缩小字号（T6）**：支持在 `IPdfTableElement`（整表）或 `IPdfTableColumn`（单列）上设置 `autoFitFontSize: true` 与 `minFontSize?: number`（默认 `6pt`），内容超出单元格时自动按比例缩小字号至不低于 `minFontSize`，仍超出部分继续按 `T5` 在格内裁切。
3. **多页表格流转、重复表头、连续斑马纹与关闭分页诊断（T8–T11）**：
   - **上下元素流转（T8）**：自动分页时，位于主分页表格上方的普通元素仅在第 1 页绘制（含 `{{page}}` / `{{totalPages}}` 页码占位符的页眉／页脚条除外）；续页表格从页面上边距（`margins[0]`，默认不小于 `24pt`）起绘；位于表格下方的尾部元素自动移至**最后一个表格分块所在页**的表尾下方绘制（若当页剩余空间不足则自动顺延新页），不与表格重叠，也不在中间页重复。
   - **关闭分页与容量计算（T9）**：
     - 传入 `render.tablePagination: 'none'`（或表格元素 `pagination: 'none'`）时，不新增续页，仅绘制首页可容纳行数，并通过 `onWarning` 发出 `code: 'TABLE_OVERFLOW'`（`details: { pageId, elementId, capacityRows, actualRows, overflowRows }`）。
     - 公开纯函数 `calculatePdfTableRowCapacity(tableEl, pageHeight, marginsPt)`（浏览器入口亦挂载为 `io.calculateTableRowCapacity`），供宿主在保存或导出前静态计算单页可容纳行数 `capacityRows`。
   - **跨页重复表头（T10）**：默认 `repeatHeader: true`（`showHead !== false` 时每页重绘表头），可通过 `render.repeatHeader: false` 或表格元素 `repeatHeader: false` 单独关闭续页表头。
   - **跨页连续斑马纹（T11）**：默认 `zebraParity: 'continuous'`，按**全局数据行索引**（`chunk.startRowIndex + localRowIdx`）计算奇偶底色，跨页衔接不断裂；如需每页重新从第 0 行计算奇偶，可传 `zebraParity: 'chunk'`。同时自定义 `bodyStyle`（字号、字色等）未显式设置 `backgroundColor` 时，不会覆盖斑马纹底色。

---

## 5. 通用保真验收样例（S1–S7）

仓库内置不依赖任何宿主业务字段的 7 组已填数据快照生成器 `createPdfBrowserFidelitySamples()`（亦可通过浏览器入口 `io.createFidelitySamples()` 获取），由单测 `packages/pdfs/src/__tests__/pdf-s1-s7-browser-fidelity.spec.ts` 与真实 Chrome 端到端测试 `e2e/07-pdf-s1-s7-browser-view-and-export.spec.ts` 持续回归守护。
