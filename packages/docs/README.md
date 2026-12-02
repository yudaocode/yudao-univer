# @yudaocode/univer-docs

基于 [Univer 1.6.2](https://github.com/dream-num/univer) 构建的企业级分页 Word 文档、结构化合同、电子病历与红头公文核心增强插件（Apache-2.0）。

## 核心特性

- **标准多部件 `.docx` 与多格式双向读写**：纯前端无损读写 `.docx`（含页眉页脚、浮动/内嵌图片、脚注尾注、多级编号、批注线程、超链接、合并表格）、GFM `.md`、`.html` 及矢量 `.pdf`（含跨页切片骑缝章与红头版头）。
- **ECMA-376 `<w:sdt>` 结构化控件与区域隔离**：支持 17 类结构化内容控件（文本、日期、单选、复选、下拉、级联 `cascader`、图片、富文本、重复节等）、声明式跨控件 `Cascade` 联动规则与命名局部 `Area` 权限隔离。
- **修订留痕、专科公式与动态域**：原生 `<w:ins>` / `<w:del>` 修订留痕双向互通、LaTeX 数学公式与医疗专科公式、动态域（`PAGE / NUMPAGES / SEQ / REF / TOC`）及批量邮件合并。

## 安装

```bash
pnpm add @yudaocode/univer-docs @yudaocode/univer-docs-ui
```

## 子路径导出

- `@yudaocode/univer-docs`：核心插件、`<w:sdt>` 模型、模板填充与多格式 IO 引擎
- `@yudaocode/univer-docs/facade`：`FUniver` / `FDocumentData` 面向对象增强 API

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
