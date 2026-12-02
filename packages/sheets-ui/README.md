# @yudaocode/univer-sheets-ui

[`@yudaocode/univer-sheets`](https://www.npmjs.com/package/@yudaocode/univer-sheets) 配套的可开关工作台 UI 插件（Apache-2.0），遵循 `@univerjs/design` 原生极简视觉规范。

## 核心特性

- **双模按需特性开关（`features`）**：默认纯净通用表格体验；开启增强特性后按需挂载左侧数据集字段拖拽树、右侧单元格模板与父子格属性检查器、顶部交互式查询筛选栏。
- **可视化分析与打印工作台**：内置数据透视表与 45 类矢量图表向导、浮动切片器、冻结窗格吸顶吸左报表预览、A4/针式三联套打实时预览及一键多格式导出栏。
- **完整中英双语词典**：内置 `@yudaocode/univer-sheets-ui/locale/zh-CN` 与 `@yudaocode/univer-sheets-ui/locale/en-US`。

## 安装与样式引入

```bash
pnpm add @yudaocode/univer-sheets @yudaocode/univer-sheets-ui
```

```ts
import { UniverSheetsEnhancementPlugin } from '@yudaocode/univer-sheets';
import { UniverSheetsEnhancementUIPlugin } from '@yudaocode/univer-sheets-ui';
import SheetsEnhancementZhCN from '@yudaocode/univer-sheets-ui/locale/zh-CN';
import '@yudaocode/univer-sheets-ui/styles.css';
```

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
