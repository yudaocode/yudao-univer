# @yudaocode/univer-runtime-bundle

`yudao-univer` 跨框架统一按需动态分包入口与宿主桥接包（Apache-2.0），面向 **Vue 3 / Vben Admin 5 / React**（Element Plus、Ant Design Vue、Naive UI、TDesign 等）提供一行安装、首屏零负担的 Excel / Word / PDF 三端在线设计与预览能力。

## 安装

只需安装一个包即可自动就绪三端所需的全部核心与 UI 依赖：

```bash
pnpm add @yudaocode/univer-runtime-bundle
```

## 快速上手

```ts
import { mountDesigner } from '@yudaocode/univer-runtime-bundle';

const handle = await mountDesigner(containerEl, {
  type: 'excel',                 // 'excel' | 'word' | 'pdf' 按需动态加载对应分片
  mode: 'workbench',             // 'workbench' | 'canvas' | 'form' | 'view'
  placeholderSyntax: 'hash',     // 'hash' (#{ds.field}) | 'dollar' (${ds.field})
  defaultIoTarget: 'auto',       // 'browser' | 'server' | 'auto'
  snapshot: initialSnapshot,
  datasets: reportDatasets,
  dicts: systemDicts,
  onSave: async (snapshot) => {
    await saveReportTemplate(snapshot);
  },
});

// 导出文件（支持 browser 纯前端编解码或 server 后端委托）
const pdfBytes = await handle.exportFile({ format: 'pdf', target: 'browser' });
```

## 子路径导出

- `@yudaocode/univer-runtime-bundle`：`mountDesigner`、多实例池、三向合并 Worktree、分页差异对比、分享鉴权、`FEmbed` 嵌入与 MCP/Agent 协同工具集
- `@yudaocode/univer-runtime-bundle/excel`：Excel 独立分片入口（`mountWorkbook`）
- `@yudaocode/univer-runtime-bundle/word`：Word 独立分片入口（`mountDocument`）
- `@yudaocode/univer-runtime-bundle/pdf`：PDF 独立分片入口（`mountPdf`）
- `@yudaocode/univer-runtime-bundle/vue`：无框架依赖的 Vue 3 / Vben 5 响应式控制器桥接器
- `@yudaocode/univer-runtime-bundle/manifest.json`：三端 ESM 分片与按需 CSS 清单

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
