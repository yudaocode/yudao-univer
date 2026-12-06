# @yudaocode/univer-docs-ui

[`@yudaocode/univer-docs`](https://www.npmjs.com/package/@yudaocode/univer-docs) 配套的可开关工作台 UI 插件（Apache-2.0），提供现代富块文档、结构化合同、电子病历与红头公文可视化设计体验。

## 核心特性

- **画布富块实时装饰与 `/` 快捷插入菜单**：实时渲染四色提示块卡片、引用块、10 语言语法高亮代码块（带行号、语言切换下拉与一键复制）、左侧页边行号标尺条、`SmartArt` 智能结构图示卡片、`/` 斜杠快捷命令浮层与 Markdown 自动快捷转换。
- **内嵌图表/SmartArt/迷你表格弹窗与底端脚注栏**：支持双击嵌入式图表打开数据与类型编辑器、双击 SmartArt 打开层级节点树与布局编辑器（`process / hierarchy / cycle / list / matrix`）、内嵌可计算迷你表格弹窗、底端实时可折叠脚注/尾注编辑栏，以及文本与表格分隔符互转面板。
- **合同控件、题注目录与多方留痕合并面板**：支持左侧结构化控件库、数据集字段绑定、专科公式插入器与文档大纲目录树，右侧 4 级锁定、分角色读写权限、正文页边行号配置、题注编号与图表目录/交叉引用管理、修订留痕审阅及多方审阅副本合并（`Combine Revisions`），以及完整中英双语词典（`zh-CN` / `en-US`）。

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
