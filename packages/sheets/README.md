# @yudaocode/univer-sheets

基于 [Univer 1.6.3](https://github.com/dream-num/univer) 构建的企业级电子表格与复杂报表核心增强插件（Apache-2.0）。

## 核心特性

- **标准 `.xlsx / .xlsb / .ods`（含密码加密、独立图表页与切片器/时间轴）原生双向往返**：纯前端零依赖读写 `.xlsx`（支持 PBKDF2-HMAC-SHA256 + AES-256-CTR + HMAC-SHA256 密码加密保护、`xl/chartsheets` 独立图表工作表、交互式切片器与日期时间轴状态持久化、按工作表严格隔离的页面打印配置、`xl/pivotTables` 原生数据透视表与 8 类值显示方式及计算项、48 类二维/三维图表与 28 类类型化 `*ChartBuilder` 构建器、对数轴 `<c:logBase>` 及多级分类轴、`<x14:sparklineGroups>` 迷你图、`<row>/<col>` `outlineLevel` 大纲分级折叠、`<xdr:sp>` 公式驱动浮动形状与连接线）、纯 TS BIFF12 `.xlsb` 二进制工作簿、OpenDocument `.ods` 双向读写、`.xls`、`.csv`、`.html`、矢量 `.pdf` 与 `.docx` 表格导出。
- **模拟运算表、方案管理器与操作宏录制回放**：支持单变量/双变量敏感度模拟运算表（`evaluateOneVariableDataTable` / `evaluateTwoVariableDataTable`）、多方案保存/切换与一键生成「方案摘要」对比表（`YUDAO_SHEETS_SCENARIOS`），以及操作宏录制、Univer Facade 自动化脚本编译（`compileMacroToFacadeScript`）与跨表一键回放（`YUDAO_SHEETS_MACROS`）。
- **二维交叉扩展与分组聚合**：支持 `${set.field}` / `#{set.field}` 双语法、左父格/上父格多级嵌套交叉表、自定义分桶重分组、分版并排子表（`zoneId`）与主子循环块（`LoopBlock`）。
- **类 SQL `=QUERY`、高阶分析与报表函数库**：内置类 SQL `=QUERY(range, sql, [headers])` 函数、公式分步求值与监视窗口、单变量求解、48 类矢量图表、11 种聚合数据透视表与联动透视图、切片器，以及 `=CNMONEY`、`=SEQ`、`=CASE`、`=DBSUM`、`=MOM`、`=YOY`、`=PAGESUM` 等 50+ 报表与页级统计函数。
- **行式填报与套打引擎**：支持 20 类填报控件、身份证/统一社会信用代码/车牌校验、三态提交 Diff、13 类工业条码与二维码、分栏与固定行数分页打印。

## 安装

```bash
pnpm add @yudaocode/univer-sheets @yudaocode/univer-sheets-ui
```

> 如需在 Vue 3 / Vben 5 / React 中一行代码按需挂载六端办公套件（`excel | word | pdf | bases | slides | boards`）或使用免构建 CDN 分发包，推荐直接使用 [`@yudaocode/univer-runtime-bundle`](https://www.npmjs.com/package/@yudaocode/univer-runtime-bundle)。

## 子路径导出

- `@yudaocode/univer-sheets`：核心插件、报表展开引擎、原生 `.xlsx` 透视/图表/迷你图/形状编解码器、`=QUERY` 函数与服务令牌
- `@yudaocode/univer-sheets/facade`：原型混入扩展 `FUniver` / `FWorkbook` / `FWorksheet` / `FRange` / `FFormula` / `FEnum`（含 28 类类型化图表构建器 `*ChartBuilder`、`FSheetShape` / `FConnectorShape` / `FShapeText`、51 方法 `FPivotTable` / `FGenericPivotTable` / `FSheetPivotChart`、`FSheetSlicer` / `FSheetTimeline`、`FSparklineGroup` 及区域矢量截图 `getScreenshot`）

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
