# `yudao-univer` End-to-End (E2E) 自动化回归测试套件

本目录基于 **Playwright (`@playwright/test`) + 真实 Chromium 浏览器** 对 `yudao-univer` 六大核心办公引擎（**Sheets · Docs · Slides · Bases · Boards · PDFs**）、**十态演练场工作台**、**自包含 CDN `browser/` 十二路分发入口**及**前后端双通道 IO (`browser` / `server`)** 进行 **21 套共 53 项** 端到端真实渲染与交互回归保障。

## 快速运行

```bash
# 1. 运行全量无头 Chromium E2E 回归测试（自动复用或拉起 5188 端口 Playground）
pnpm test:e2e

# 2. 零重试严格模式校验（验证单次零抖动通过率；若本地 5188 端口被占用可通过 PLAYGROUND_PORT=5198 指定独立端口）
pnpm exec playwright test --retries=0

# 3. 运行指定套件的 E2E 用例
pnpm exec playwright test e2e/13-workbench-rapid-switching-and-io-stability.spec.ts
pnpm exec playwright test e2e/18-runtime-lifecycle-concurrency-and-style-isolation.spec.ts

# 4. 打开可视化调试模式（有头浏览器 / UI Time-Travel）
pnpm exec playwright test --headed
pnpm exec playwright test --ui
```

## 稳定性底座保障机制

1. **跨 `iframe` 生命周期防脱离轮询（`waitForEngineFrame`）**：自动校验当前激活 `iframe` 的 `src` 与文档 URL 标识（`engine=pdfs | docs | sheets | bases | slides | boards` 及预设参数），在切换挂载或重导航瞬间自动跨上下文重试，彻底消除 `Frame was detached` 与执行上下文销毁抖动。
2. **演练场无刷新 IO 热切换**：演练场六大套件切换 `frontend` / `backend` IO 钩子时通过 `postMessage` 实时替换适配器，不触发 `iframe` 重载。
3. **本地回环服务长连接即时回收（`startBrowserBundleServer`）**：自动追踪并主动销毁浏览器 HTTP/1.1 `keep-alive` 套接字，确保 `server.close()` 毫秒级释放，零挂起超时。

## 测试分层覆盖矩阵（21 套 / 53 项）

| 用例文件 | 核心覆盖范围 |
| :--- | :--- |
| `01-workbench-and-docs-html.spec.ts` | 顶栏多态切换（纯净态 vs 增强态）、零未捕获异常监控、架构说明 HTML 报告交互与灯箱校验 |
| `02-pdfs-e2e.spec.ts` | 毫米标尺与画布图元、交互式 `AcroForm` 表单、防伪电子签章核验、校准网格与双通道 IO 零静默降级 |
| `03-docs-e2e.spec.ts` | 原生 `<w:sdt>` 结构化控件、修订留痕、合同风控扫描、满血 `.docx` 与骑缝章红头矢量 PDF 直出 |
| `04-sheets-e2e.spec.ts` | 中国式复杂报表数据集展开、满血 `.xlsx` 与矢量 PDF 直出、动态增删填报行与三态变更集 |
| `05-dual-host-io-and-word-protocol.spec.ts` | Vue3 / Vben5 双宿主统一导入导出弹窗、服务端 503 手动切流重试、暂存取消/确认及 Word 模板协议跨宿主复开 |
| `06-word-images-pagination-and-smooth-charts.spec.ts` | Word 页眉/正文图片绘制、92 行中文长表跨页分页一致性及 Excel 平滑贝塞尔折线图双向往返 |
| `07-pdf-s1-s7-browser-view-and-export.spec.ts` | 浏览器端 PDF `S1–S7` 七类样本预览与导出字节一致性、中文 `ToUnicode` 提取与严格字体错误诊断 |
| `08-v16216-browser-types-dirty-atomic-sri-and-codecs.spec.ts` | 篡改清单与同步分块 `sha384` SRI 阻断、原子快照加载、撤销归零脏状态与 `AbortSignal` 中断 |
| `09-v16217-print-isolation-and-save-token.spec.ts` | `.xlsx` 多工作表页面打印配置严格隔离及跨实例快照绑定 `saveToken` 单调推进保护 |
| `10-full-suite-bases-slides-boards-and-pro-parity.spec.ts` | 六大产品线壳层联动、12 路自包含 CDN 入口加载以及 Bases / Slides / Boards 多格式往返 |
| `11-v16219-advanced-capabilities-parity.spec.ts` | `.ods` 与加密 `.xlsx`、模拟运算表、多审阅人合同合并、PDF 拆页转 PPTX、自动化跨库同步、Morph 插值与白板平铺 |
| `12-v16220-univer-pro-complete-parity.spec.ts` | 切片器/时间轴/独立图表页、跨单元实时文档公式、加密 `.docx/.pptx`、PDF 转 `.xlsx/.docx` 与无障碍、透视视图与白板 LaTeX |
| `13-workbench-rapid-switching-and-io-stability.spec.ts` | 十页签高频连续热切换压测、无刷新前后端 IO 动态切换、按需特性复选框热更新与 Univer `1.6.3` 绘图层兼容验证 |
| `14-sheets-xlsb-analytics-and-ui-overlays.spec.ts` | 纯 TS BIFF12 `.xlsb` 二进制工作簿双向读写、双变量模拟运算/单变量求解/方案管理、切片器/时间轴 DOM 浮层与八格式导出矩阵 |
| `15-docs-odt-seal-citations-and-block-facades.spec.ts` | `.odt` 开放文档双向读写、SHA-512 数字印鉴防篡改校验、块级细粒度门面与敏捷加密口令拦截 |
| `16-pdfs-portfolio-prepress-compare-and-converters.spec.ts` | ISO 32000 PDF Portfolio 文件包封装解包、PDF/X-1a 印前预检与裁切框渲染、跨套件互转解码及主动脚本脱敏 |
| `17-bases-slides-boards-deep-workflows.spec.ts` | 多维表 `evaluateTransform` 派生与受控只读分享包、幻灯片运动路径与拼写术语检查、白板画框遮幕逐步揭晓与聚光灯移交 |
| `18-runtime-lifecycle-concurrency-and-style-isolation.spec.ts` | 六端乱序并发 `saveToken` 保护、异常载荷原子回滚、多实例工作台 CSS 引用计数回收与幂等 `dispose()` |
| `19-multi-tab-retry-and-host-resilience.spec.ts` | 外置加载器 503 瞬断恢复与规避 `ModuleMap` 负缓存重试、双浏览器页签并发隔离及双宿主高频切换韧性 |
| `20-v16302-six-suite-facade-and-workbench-parity.spec.ts` | 六大套件浏览器工作台标准编程门面与全量枚举验证（表格构建器/形状截图、文档富块与单元比对、多维表结构化公式与 `FBaseUI`、幻灯片表格构建器与 URN 智能图示、白板多泳道嵌套联动及 PDF 64 套表格主题预设） |
| `21-v16303-deep-facade-ui-and-codec-parity.spec.ts` | 六端二代深度对齐全链路验证（`moveFormulaRefOffset`、`<customSheetViews>` 独立筛选视图往返与图表 PNG 导出、CDN `docs-workbench` 查找替换注册/`FConnectorShape`/对象锁持久化与法规判例引证表 `TA/TOA` 往返、`FBaseRenderedView` 视口命中测试与超链接 `.xlsx` 往返、`FPresentation.id`/`FSlideTable` 合并范围/`FImageBuilder` 裁剪与 DiagramML 往返、`@yudaocode/univer-boards-ui/facade` 与泳道 PDF/PPTX 导出、`pdf.js` 统一 `univerAPI` 与 12 类列表标记画布渲染） |
