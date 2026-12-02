# @yudaocode/univer-docs-ui

[`@yudaocode/univer-docs`](https://www.npmjs.com/package/@yudaocode/univer-docs) 配套的可开关工作台 UI 插件（Apache-2.0），提供结构化合同、电子病历与红头公文可视化设计体验。

## 核心特性

- **按需增强面板**：支持左侧结构化控件库、数据集字段绑定、专科公式插入器与文档大纲目录树，右侧 4 级锁定、分角色读写权限与修订留痕审阅检查器。
- **画布原位交互**：支持控件行内单选/复选点击切换、日历/级联浮层、自由手写签批画板、红头双红线版头与骑缝章套打实时预览。
- **完整中英双语词典**：内置 `@yudaocode/univer-docs-ui/locale/zh-CN` 与 `@yudaocode/univer-docs-ui/locale/en-US`。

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
