# @yudaocode/univer-pdfs

为 [Univer 1.6.2](https://github.com/dream-num/univer) 开源生态从零构建的 `UNIVER_PDF` 单元内核、物理毫米套打、交互式 `AcroForm` 表单、声明式 JSX 排版与电子签批引擎（Apache-2.0）。

## 核心特性

- **物理毫米（`mm`）套打与动态跨页表**：支持 `0.01mm` 坐标精度、针式进纸偏移补偿、底图自动剥离、动态字号自适应、多变量与算术表达式替换、跨页表「本页小计 + 尾页总计」。
- **13 类工业条码、SVG 矢量与电子签章**：支持 `QRCode`（含 CMYK 矢量输出）、`Code128`、`EAN13`、`NW7`、`JapanPost`、`GS1-DataMatrix` 等 13 类条码，原生 `<svg>` 路径矢量解析，电子红章与 SHA-256 防篡改验签。
- **原生 PDF 编辑、表单与合规归档**：支持底图文字提取与原位替换、`AcroForm` 显式外观流双向往返、`XFDF/FDF` 数据读写、`REDACTION` 涂黑脱敏、图层/书签/Bates 编号、PDF/A-1b 与 PDF/UA 合规导出。
- **零 React 依赖声明式 JSX 排版 DSL**：内置 Flexbox 风格 `<Document>` / `<Page>` / `<Row>` / `<Stack>` / `<Text>` 跨页流式布局编译器。
- **浏览器统一预览与导出契约（中文字体子集与表格保真）**：支持宿主注入 TrueType（`.ttf`）字节或 URL（含 `sha256`/`sha384`/`sha512` SRI 校验）生成可选中可搜索的 `Type0` + `CIDFontType2` + `FontFile2` + `ToUnicode` 矢量中文 PDF，内置明确回退顺序、`FONT_UNAVAILABLE` / `MISSING_GLYPH` / `TABLE_OVERFLOW` 诊断、三模式统一断行规则（`wrapMixedCjkAndLatinLines`）、框内硬件裁切（`re W n`）与多页表头重复／连续斑马纹；详见 [`PDF_BROWSER_RENDERING_CONTRACT.md`](./PDF_BROWSER_RENDERING_CONTRACT.md)。

## 安装

```bash
pnpm add @yudaocode/univer-pdfs @yudaocode/univer-pdfs-ui
```

## 子路径导出

- `@yudaocode/univer-pdfs`：核心插件、单元模型、PDF 导出器、模板诊断器与转换工具
- `@yudaocode/univer-pdfs/facade`：`FPdfDocument` / `FPdfPage` / `FPdfAnnotation` 等面向对象 Facade API 与事件总线
- `@yudaocode/univer-pdfs/jsx` & `@yudaocode/univer-pdfs/jsx-runtime`：声明式 JSX 流式排版引擎

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
