# @yudaocode/univer-pdf-fonts

独立、可选、固定版本的开放许可（`SIL Open Font License 1.1`）简体中文静态 TrueType（`.ttf`）字库资源包，供 `@yudaocode/univer-pdfs` 与 `@yudaocode/univer-runtime-bundle` 在浏览器端按需执行 PDF 子集内嵌导出（`cjkTextMode: 'subset-ttf'`）。

- 本包**不作为** `@yudaocode/univer-pdfs` 或 `@yudaocode/univer-runtime-bundle` 的运行时依赖；常规安装与非 PDF 功能无需下载字库。
- 包含静态轮廓字库（含 `glyf`、`loca`、`cmap`、`hmtx` 表）及 `sha384` 子资源完整性摘要：
  - `fonts/NotoSansSC-Regular.ttf`（`weight: 'normal'`）
  - `fonts/NotoSansSC-Bold.ttf`（`weight: 'bold'`）
- 推荐通过 `@yudaocode/univer-pdfs` 或 `browser/pdf*.js` 的辅助函数 `createPdfCjkFontSources({ version, baseUrl, weights })` 生成 `render.fonts` 条目，按需请求所需字重。

## 许可证

字体文件采用 [SIL Open Font License 1.1](./OFL.txt)。
