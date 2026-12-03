# @yudaocode/univer-runtime-bundle

`yudao-univer` 跨框架统一按需动态分包入口、公共 CDN 外置自包含产物（`browser/`）与宿主桥接包（Apache-2.0），面向 **Vue 3 / Vben Admin 5 / React / 独立 HTML** 提供一行接入、首屏零负担的 Excel / Word / PDF 三端在线编辑与查看能力。

## 方式一：通过公共 CDN 直接按需加载（`browser/` 外置自包含产物）

无需在宿主工程安装 `@univerjs/*`、`react`、`pdfjs-dist` 等依赖，所有 JS、CSS、共享分片、PDF Worker（`.js`）、CMap 与标准字体均随 `browser/` 目录自包含分发，并内置 `sha384` SRI 完整性清单：

- **jsDelivr 根地址**：`https://cdn.jsdelivr.net/npm/@yudaocode/univer-runtime-bundle@1.6.208/browser/`
- **unpkg 根地址**：`https://unpkg.com/@yudaocode/univer-runtime-bundle@1.6.208/browser/`

### 1. 使用内置轻量引导器（`browser/index.js`，首屏仅 ~3 KB）

```html
<div id="app" style="width: 100%; height: 100vh;"></div>
<script type="module">
  import { mountBrowserDesigner } from 'https://cdn.jsdelivr.net/npm/@yudaocode/univer-runtime-bundle@1.6.208/browser/index.js';

  const handle = await mountBrowserDesigner(document.getElementById('app'), {
    type: 'excel',              // 'excel' | 'word' | 'pdf'
    mode: 'workbench',          // 'workbench' (完整工作台) | 'edit' (经典编辑器) | 'view' (严格只读查看)
    cellMetaLayout: 'nested',   // 'nested' (默认) | 'flat' (仅顶层 expand/group/hideIf/auto，不写 yudaoMeta)
    placeholderSyntax: 'dollar',// 'dollar' (默认 ${...}) | 'hash' (#{...})
    implicitExpand: 'none',     // 'none' (默认) | 'v' (未显式设置 expand 的占位符默认按纵向列表处理)
  });
</script>
```

### 2. 按 `browser/manifest.json` 独立加载六大入口

`browser/manifest.json` 提供 6 个共享底层分片的独立入口（均导出 `RUNTIME = { univer, version, api, entry }` 与纯编解码 `io`）：

| 入口键名 | 脚本 / 样式 | `api` | 用途 |
| :--- | :--- | :---: | :--- |
| `sheets` | `sheets.js` / `sheets.css` | `3` | Excel 严格只读查看（`view`）与经典编辑器（`edit`） |
| `sheets-workbench` | `sheets-workbench.js` / `sheets-workbench.css` | `2` | Excel 报表设计器工作台（字段树、单元格属性面板） |
| `docs` | `docs.js` / `docs.css` | `1` | Word 分页只读查看（`view`）与经典编辑器（`edit`） |
| `docs-workbench` | `docs-workbench.js` / `docs-workbench.css` | `1` | Word 结构化控件与模板设计器工作台 |
| `pdf` | `pdf.js` / `pdf.css` | `1` | PDF 严格只读查看器（懒加载渲染 PDF 字节或快照，零编辑 UI） |
| `pdf-workbench` | `pdf-workbench.js` / `pdf-workbench.css` | `1` | PDF 套打与签批工作台（支持切换 `view` 预览模式） |

---

## 方式二：通过 npm 工程化按需分片引入（保留原有方式）

```bash
pnpm add @yudaocode/univer-runtime-bundle
```

```ts
import { mountDesigner } from '@yudaocode/univer-runtime-bundle';

const handle = await mountDesigner(containerEl, {
  type: 'excel',                 // 'excel' | 'word' | 'pdf'
  mode: 'workbench',             // 'workbench' | 'canvas' | 'form' | 'view'
  cellMetaLayout: 'nested',      // 'nested' | 'flat'（三项配置彼此独立、互不推导）
  placeholderSyntax: 'dollar',   // 'dollar' (${ds.field}) | 'hash' (#{ds.field})
  implicitExpand: 'none',        // 'none' | 'v'
  defaultIoTarget: 'auto',       // 'browser' | 'server' | 'auto'
  snapshot: initialSnapshot,
  datasets: reportDatasets,
});
```

## 子路径导出

- `@yudaocode/univer-runtime-bundle`：标准 npm 入口（`mountDesigner`、多实例池、Worktree、差异对比、权限、MCP 工具集）
- `@yudaocode/univer-runtime-bundle/excel` · `/word` · `/pdf` · `/vue` · `/manifest.json`：标准 npm 分片入口
- `@yudaocode/univer-runtime-bundle/browser/*` · `/browser/manifest.json`：浏览器自包含外置 CDN 产物

## 文档与源码

- 主仓库文档：[https://github.com/yudaocode/yudao-univer](https://github.com/yudaocode/yudao-univer)
- 开源协议：[Apache-2.0](https://github.com/yudaocode/yudao-univer/blob/main/LICENSE)
