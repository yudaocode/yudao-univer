# @yudaocode/univer-pdfs-ui

[`@yudaocode/univer-pdfs`](https://www.npmjs.com/package/@yudaocode/univer-pdfs) 配套的可视化套打设计器、书签图层导航与阅读签批 UI 插件（Apache-2.0）。

## 核心特性

- **左侧四维导航与页面拆分裁切（页面 / 书签 / 图层 / 数据集）**：支持视口懒加载缩略图、可视化页面拆分与提取弹窗（按页码区间、奇偶页或每 N 页拆分下载/提取至工作区）、画布四角与四边拖拽裁切框（`CropBox`）、多级 `/Outlines` 书签大纲树增删改查与跳转、`/OCProperties` 图层显隐/打印/锁定切换，以及数据集拖拽绑定树。
- **跨页查找替换、标准审阅图章库与批注回复流转**：支持 `Ctrl+F / Cmd+F` 悬浮查找替换栏、右侧 8 类标准审阅图章库与动态签章生成器（含签署人与日期一键盖章）、批注多线程回复与五态审阅流转（待处理 / 已接受 / 已拒绝 / 已完成 / 已取消）、一键导出可编辑 `.pptx`，以及文档加密与权限控制检查器。
- **双模套打与签批交互**：既可开启 `0.01mm` 物理标尺、吸附参考线作为套打设计器，也可通过 `editor: { enabled: false }` 切换为纯净阅读签批模式，内置完整中英双语词典（`zh-CN` / `en-US`）。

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
