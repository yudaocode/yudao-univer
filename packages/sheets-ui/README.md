# @yudaocode/univer-sheets-ui

[`@yudaocode/univer-sheets`](https://www.npmjs.com/package/@yudaocode/univer-sheets) 配套的可开关工作台 UI 插件（Apache-2.0），遵循 `@univerjs/design` 原生极简视觉规范。

## 核心特性

- **双模按需特性开关（`features`）**：默认纯净通用表格体验；开启增强特性后按需挂载左侧数据集字段拖拽树、右侧单元格模板与父子格属性检查器、顶部交互式查询筛选栏。
- **四象限透视表、模拟方案管理、操作宏录制与画布增强层**：内置四象限数据透视表与联动透视图面板、交互式图表配置器（雷达/气泡/双轴组合/趋势线/误差线）、单/双变量模拟运算表与方案管理器（支持一键生成「方案摘要」对比表）、操作宏录制回放与 Facade 脚本预览、外置行列大纲分级折叠条、浮动形状 8 向缩放旋转与连接点吸附、可拖拽蓝虚线分页预览，以及公式分步求值与监视窗口。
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
