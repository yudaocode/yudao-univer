# @yudaocode/univer-docs

基于 [Univer 1.6.3](https://github.com/dream-num/univer) 构建的企业级分页 Word 文档、现代富块笔记、结构化合同、电子病历与红头公文核心增强插件（Apache-2.0）。

## 核心特性

- **标准多部件 `.docx`（含敏捷口令加密）与 `.odt` 高保真双向读写**：纯前端无损读写 `.docx` 与 OpenDocument `.odt`（支持 MS-OFFCRYPTO 敏捷口令加密与验密解密、`<w:pgBorders>` 页面边框与装订线、小数点/竖线制表位与 SHA-512 内容摘要数字印鉴、`w:tcMar / w:tblCellMar` 表格边距、`<w:tl2br>` 斜线表头、26 种原生 `word/charts/chart*.xml` `<c:chartSpace>` 嵌入图表、`<b:Sources>` 12 类国际与国标引文样式（`GB/T 7714 / APA / IEEE / MLA / Chicago / Harvard / Vancouver / AMA / Turabian / ISO 690 / CSE / Bluebook`）与法规判例引证表（`Table of Authorities`）、`XE / INDEX` 拼音分组术语页码索引、跨表格与跨工作簿实时行内数据公式（`FDocumentFormula`）、SmartArt 层级矢量图示、`<w:lnNumType>` 正文页边行号、题注与 `SEQ / REF` 交叉引用、可计算内嵌迷你表格、页眉页脚、图片、脚注尾注与批注线程）、GFM `.md` 及矢量 `.pdf`（含跨页切片骑缝章与红头版头）。
- **富块模型与快捷语法引擎**：支持提示块（Callout）、引用块（Blockquote）、多语言代码块（CodeBlock）、可计算内嵌电子表格（Mini-Sheet）、5 种布局的 SmartArt 智能结构图示（`process / hierarchy / cycle / list / matrix`）与 Markdown 行首自动转换解析。
- **ECMA-376 `<w:sdt>` 结构化控件、区域隔离与多方修订合并**：支持 17 类结构化内容控件（含多级级联 `cascader`、重复节 `repeatingSection`）、声明式跨控件 `Cascade` 联动规则、命名局部 `Area` 权限隔离、`<w:ins>` / `<w:del>` 修订留痕双向互通与多审阅副本合并（`combineReviewedDocuments` / `combineReviewedDocxBytes`）、LaTeX 数学公式与医疗专科公式、动态域及批量邮件合并。

## 安装

```bash
pnpm add @yudaocode/univer-docs @yudaocode/univer-docs-ui
```

> 如需在 Vue 3 / Vben 5 / React 中统一按需挂载六端办公套件（`excel | word | pdf | bases | slides | boards`），推荐直接使用 [`@yudaocode/univer-runtime-bundle`](https://www.npmjs.com/package/@yudaocode/univer-runtime-bundle)。

## 子路径导出

- `@yudaocode/univer-docs`：核心插件、`<w:sdt>` 模型、富块与内嵌计算表引擎、模板填充与多格式 IO 编解码器
- `@yudaocode/univer-docs/facade`：原型混入扩展 `FUniver` / `FDocument` / `FDocumentParagraph` / `FDocumentTextRange` / `FEnum`（涵盖 `FDocumentCallout` / `FDocumentQuote` / `FDocumentCode` / `FDocumentColumnGroup` / `FDocumentList` / `FDocumentTable` / `FDocumentFormula` / `FDocumentLatex` / `FDocumentChart` / `FDocumentPermission` 及 12 类 `CitationStyle` 引文标准）

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
