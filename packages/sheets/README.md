# @yudaocode/univer-sheets

基于 [Univer 1.6.2](https://github.com/dream-num/univer) 构建的企业级电子表格与复杂报表核心增强插件（Apache-2.0）。

## 核心特性

- **多格式双向 IO 编解码**：纯前端零依赖 `.xlsx`、`.xls`、`.csv`、`.html`、`.xml` 报表模板、矢量 `.pdf` 与 `.docx` 表格导出，支持按操作切换 `browser | server` 双通道处理。
- **二维交叉扩展与分组聚合**：支持 `${set.field}` / `#{set.field}` 双语法、左父格/上父格多级嵌套交叉表、自定义分桶重分组、分版并排子表（`zoneId`）与主子循环块（`LoopBlock`）。
- **高阶分析与报表函数库**：内置迷你图、45 类矢量图表、11 种聚合数据透视表、切片器、公式审计/单变量求解，以及 `=CNMONEY`、`=SEQ`、`=CASE`、`=DBSUM`、`=MOM`、`=YOY`、`=PAGESUM` 等 50+ 报表与页级统计函数。
- **行式填报与套打引擎**：支持 20 类填报控件、身份证/统一社会信用代码/车牌校验、三态提交 Diff、13 类工业条码与二维码、分栏与固定行数分页打印。

## 安装

```bash
pnpm add @yudaocode/univer-sheets @yudaocode/univer-sheets-ui
```

> 如需在 Vue 3 / Vben 5 / React 中一行代码按需挂载三端设计器，推荐直接使用 [`@yudaocode/univer-runtime-bundle`](https://www.npmjs.com/package/@yudaocode/univer-runtime-bundle)。

## 子路径导出

- `@yudaocode/univer-sheets`：核心插件、报表展开引擎、多格式编解码器与服务令牌
- `@yudaocode/univer-sheets/facade`：`FUniver` / `FWorkbook` / `FWorksheet` 面向对象增强 API

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
