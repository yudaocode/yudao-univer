# `yudao-univer` End-to-End (E2E) 自动化回归测试套件

本目录基于 **Playwright (`@playwright/test`) + 真实 Chromium 浏览器** 对 `yudao-univer` 三大引擎（**PDFs · Docs · Sheets**）、**六态按需工作台**、**前后端按次双通道 IO (`browser` / `server`)** 以及两份对标架构 HTML 报告进行端到端真实渲染与交互回归保障。

## 快速运行

```bash
# 1. 运行全量无头 Chromium E2E 回归测试（自动复用或拉起 5188 端口 Playground）
pnpm test:e2e

# 2. 运行单个赛道的 E2E 用例
pnpm exec playwright test e2e/02-pdfs-e2e.spec.ts
pnpm exec playwright test e2e/03-docs-e2e.spec.ts
pnpm exec playwright test e2e/04-sheets-e2e.spec.ts

# 3. 打开可视化调试模式（有头浏览器 / UI Time-Travel）
pnpm exec playwright test --headed
pnpm exec playwright test --ui
```

## 测试分层覆盖矩阵

| 用例文件 | 核心覆盖范围 |
| :--- | :--- |
| `01-workbench-and-docs-html.spec.ts` | 六态顶栏切换（纯净态 vs 增强态）、按需 `features` 动态热开关、前后端 IO 模式联动、零未捕获异常监控、对标与架构 HTML 报告交互校验 |
| `02-pdfs-e2e.spec.ts` | 毫米标尺与画布图元撤销栈、`mode: 'form'` 交互填报、AcroForm 标准交互域读写、TTF 子集化/矢量中文、9 类一维/二维工业条码（含 `GS1_128 / DATAMATRIX / PDF417`）、静默打印 SPI、双通道 IO 防静默降级、AI 票据套打生成 |
| `03-docs-e2e.spec.ts` | 7 类原生 SDT 结构化控件、敏感词标红预警、明细表行循环、修订留痕（`<w:ins>/<w:del>` 接受/拒绝）、跨控件 `computedExpr` 与 `visibleIf` 实时联动、满血 `.docx`（含脚注/多栏/奇偶页眉）双向读写、纯前端直出骑缝章矢量 PDF、AI 合同风控审查 |
| `04-sheets-e2e.spec.ts` | 纵横交叉扩展、循环块/分栏/分组小计、`=CNMONEY`、满血 `.xlsx`（图片/数据验证/条件格式）双向读写、左/上父格嵌套与树形折叠、行式填报动态增删行与三态变更集、区域保护锁、大数据分页、纯前端直出矢量 PDF、AI 智能公式/建表 |
