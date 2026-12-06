# @yudaocode/univer-docs-ui

[`@yudaocode/univer-docs`](https://www.npmjs.com/package/@yudaocode/univer-docs) 配套的可开关工作台 UI 插件（Apache-2.0），提供现代富块文档、结构化合同、电子病历与红头公文可视化设计体验。

## 核心特性

- **画布富块实时装饰与 `/` 快捷插入菜单**：实时渲染四色提示块卡片、引用块、10 语言语法高亮代码块（带行号、语言切换下拉与一键复制）、左侧页边行号标尺条、`SmartArt` 智能结构图示卡片、`/` 斜杠快捷命令浮层与 Markdown 自动快捷转换。
- **26 类内嵌图表、SmartArt 与迷你表格弹窗及底端脚注栏**：支持双击嵌入式图表打开 26 类图表数据与类型编辑器（含漏斗/瀑布/矩形树/旭日/桑基/箱线/热力/仪表盘等）、双击 SmartArt 打开层级节点树编辑器、内嵌可计算迷你表格弹窗与底端实时脚注/尾注编辑栏。
- **跨单元实时公式、12 类引文标准、引证表、术语索引与多方留痕合并面板**：支持右侧插入跨表格/跨工作簿实时行内数据公式、切换 `GB/T 7714 / APA / IEEE / MLA / Chicago / Harvard / Vancouver / AMA / Turabian / ISO 690 / CSE / Bluebook` 12 类引文参考文献标准与法规判例引证表（`Table of Authorities`）、`XE / INDEX` 术语索引生成、`.docx` 密码保护、`<w:pgBorders>` 页面边框与数字印鉴、页边行号、题注与交叉引用及多审阅人副本修订合并，内置完整中英双语词典（`zh-CN` / `en-US`）。

## 安装与样式引入

```bash
pnpm add @yudaocode/univer-docs @yudaocode/univer-docs-ui
```

```ts
import { UniverDocsEnhancementPlugin } from '@yudaocode/univer-docs';
import { UniverDocsEnhancementUIPlugin } from '@yudaocode/univer-docs-ui';
import DocsEnhancementZhCN from '@yudaocode/univer-docs-ui/locale/zh-CN';
import '@yudaocode/univer-docs-ui/styles.css';
```

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
