# @yudaocode/univer-pdfs-ui

[`@yudaocode/univer-pdfs`](https://www.npmjs.com/package/@yudaocode/univer-pdfs) 配套的可视化套打设计器与阅读签批 UI 插件（Apache-2.0）。

## 核心特性

- **双模界面形态**：既可开启完整毫米标尺、视口懒加载缩略图、数据集拖拽树、等间距智能吸附参考线与右侧属性检查器作为套打设计器，也可通过 `editor: { enabled: false }` 或细粒度 `features` 切换为轻量阅读签批模式。
- **原位交互体验**：内置双击图片上传、手写签名画板弹窗、5 类审阅批注交互、套打校准尺与 `Ctrl+P` 原生打印预览。
- **完整中英双语词典**：内置 `@yudaocode/univer-pdfs-ui/locale/zh-CN` 与 `@yudaocode/univer-pdfs-ui/locale/en-US`。

## 安装与样式引入

```bash
pnpm add @yudaocode/univer-pdfs @yudaocode/univer-pdfs-ui
```

```ts
import { UniverPdfsPlugin } from '@yudaocode/univer-pdfs';
import { UniverPdfsUIPlugin } from '@yudaocode/univer-pdfs-ui';
import PdfsUIZhCN from '@yudaocode/univer-pdfs-ui/locale/zh-CN';
import '@yudaocode/univer-pdfs-ui/styles.css';
```

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
