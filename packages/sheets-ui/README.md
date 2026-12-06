# @yudaocode/univer-sheets-ui

[`@yudaocode/univer-sheets`](https://www.npmjs.com/package/@yudaocode/univer-sheets) 配套的可开关工作台 UI 插件（Apache-2.0），遵循 `@univerjs/design` 原生极简视觉规范。

## 核心特性

- **双模按需特性开关（`features`）**：默认纯净通用表格体验；开启增强特性后按需挂载左侧数据集字段拖拽树、右侧单元格模板与父子格属性检查器、顶部交互式查询筛选栏。
- **四象限透视表、交互式切片器/时间轴、独立图表页、模拟方案与宏录制**：内置四象限数据透视表（含 8 类值显示方式）与联动透视图面板、画布悬浮交互式切片器卡片与日期粒度时间轴卡片、独立图表工作表创建器、48 类二维/三维与对数轴图表配置器、单/双变量模拟运算表与方案管理器、操作宏录制回放与脚本预览、外置行列大纲分级折叠条、浮动形状 8 向缩放旋转与可拖拽分页预览。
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
