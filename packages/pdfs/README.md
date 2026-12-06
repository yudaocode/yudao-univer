# @yudaocode/univer-pdfs

为 [Univer 1.6.2](https://github.com/dream-num/univer) 开源生态从零构建的 `UNIVER_PDF` 单元内核、物理毫米套打、标准口令加密、交互式 `AcroForm` 表单、声明式 JSX 排版与电子签批引擎（Apache-2.0）。

## 核心特性

- **标准口令加密与权限控制（`/Standard`）**：纯前端零 Node 依赖支持 128-bit / 40-bit PDF 标准安全处理器（用户打开密码、所有者权限密码、打印/复制/修改/批注权限位掩码控制，以及加密 PDF 自动验密解密导入）。
- **物理毫米（`mm`）套打与动态跨页表**：支持 `0.01mm` 坐标精度、针式进纸偏移补偿、底图自动剥离、动态字号自适应、多变量与算术表达式替换、跨页表「表头重复 + 连续斑马纹 + 本页小计 + 尾页总计」。
- **13 类工业条码、SVG 矢量与电子签章**：支持 `QRCode`（含 CMYK 矢量输出）、`Code128`、`EAN13`、`NW7`、`JapanPost`、`GS1-DataMatrix` 等 13 类条码，原生 `<svg>` 路径矢量解析，电子红章与 SHA-256 防篡改验签。
- **原生 PDF 编辑、拆分裁切、审阅签章与多格式转换**：支持底图文字提取与跨页查找替换、页码区间与每 N 页独立拆分提取（`parsePdfPageRangeSpec` / `splitPdfUnitByRanges` / `splitPdfBytesByRanges`）、页面 `CropBox` 裁切框、`PDF_STANDARD_STAMP_PRESETS` 8 类标准审阅图章与动态矢量签章（`buildPdfApprovalStampSvg`）、批注回复线程与审阅状态流转（`open / accepted / rejected / completed / cancelled`）、纯前端零依赖导出可编辑 `.pptx` 演示文稿（`convertPdfUnitToPptxBytes` / `convertPdfBytesToPptxBytes`）与 `.docx`、`AcroForm` 显式外观流双向往返、`XFDF/FDF` 数据读写、`REDACTION` 涂黑脱敏、`/OCProperties` 可选内容图层、多级 `/Outlines` 书签树、Bates 编号、PDF/A-1b 与 PDF/UA 合规导出。
- **浏览器统一预览与严格字体诊断契约**：支持注入 TrueType（`.ttf`）字节或 URL（含 SRI 校验）生成可选中可搜索的 `Type0 + CIDFontType2 + ToUnicode` 矢量中文 PDF，显式字体失败或缺字时严格抛出 `FONT_UNAVAILABLE` / `MISSING_GLYPH`；详见 [`PDF_BROWSER_RENDERING_CONTRACT.md`](./PDF_BROWSER_RENDERING_CONTRACT.md)。

## 安装

```bash
pnpm add @yudaocode/univer-pdfs @yudaocode/univer-pdfs-ui
```

## 子路径导出

- `@yudaocode/univer-pdfs`：核心插件、单元模型、PDF 导出/导入器、标准加密解密器、模板诊断器与转换工具
- `@yudaocode/univer-pdfs/facade`：`FPdf` / `FPdfPage` / `FPdfPageElement` 等面向对象 Facade API 与事件总线
- `@yudaocode/univer-pdfs/jsx` & `@yudaocode/univer-pdfs/jsx-runtime`：零 React 依赖声明式 JSX 流式排版引擎

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
