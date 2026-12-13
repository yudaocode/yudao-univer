# @yudaocode/univer-boards-ui

React infinite canvas workbench UI plugin for `@yudaocode/univer-boards` (`UniverInstanceType.UNIVER_BOARD`).

## Features

- **Native Univer Workbench Integration (`UniverBoardsUIPlugin`)**:
  - Registers `BoardsLeftSidebar` (`LEFT_SIDEBAR`), `BoardsInfiniteCanvas` (`CONTENT`), `BoardsStatusBar` (`FOOTER`), `BoardsModalsHost` (`GLOBAL`), `BoardsInspectorPanel` (`ISidebarService`), Ribbon menu (`IMenuManagerService`), and `zh-CN` / `en-US` locales.
- **Interactive Infinite Canvas Stage (`BoardsInfiniteCanvas`)**:
  - Smooth cursor-centered wheel zoom (`10%–400%`), `Space+Drag` / Hand pan, Fit-to-Screen, and bottom-right **Minimap (鹰眼小地图)**.
  - Floating Left Creation Dock: Select (`V`), Hand (`H`), Frame (`F`), Swimlane (`S`), Sticky (`N`), Flowchart Shapes, LaTeX Math Formula Card, Static Resource Stencil Picker (`#resource=`), Smart Connector (`L`), Laser Pointer Trail, Freehand Ink (`P`), Mindmap (`M`), Entity Card (`E`), 16-Type Inline Chart/Table, Comment Pin, and **Mermaid Code Sync**.
  - Drag-to-move (dragging any `container`, multi-lane `swimlane`, or `frame` recursively moves all nested `parentId` / `laneId` descendants together; interactive lane divider resize & lane collapse), marquee multi-select, 8-way resize handles, hover `BoardConnectorSite` port anchor dots for drag-connecting orthogonal lines, double-click inline editing, sticky `+1` voting, and mindmap `+ 子节点` / `+ 同级` / collapse controls.
  - Top Collaboration & Presentation Bar: **Frame Presentation Tour (画框演示放映)** with **Laser Pointer (激光笔)**, **Private Brainstorming & Timed Reveal (私密共创 / 统一揭示)** with frosted privacy masks (`思考输入中 · 待揭示`), **Collaborator Follow & Facilitator Spotlight (跟随视角 / 全员聚焦我)**, **Structured Quota Voting (`限额投票`)**, **Workshop Countdown Timer (研讨倒计时器)** (`3m / 5m / 10m`), and one-click export (`SVG` / `PNG` / `PDF` / `PPTX` / `CSV`).
- **Bidirectional Mermaid Studio Modal (`BoardsMermaidModal`)**:
  - 5 built-in architecture & product templates, live SVG node layout preview, `解析并插入画布`, and `从当前画布反向生成代码`.
- **Workshop Voting Leaderboard Modal (`BoardsVotingModal`) & Document Tiler Modal (`BoardsDocImportModal`)**:
  - Per-user vote quota presets (`3 / 5 / 10 票`), optional target frame scoping, live remaining votes badge, ranked horizontal bar-chart leaderboard (`得票排行榜汇总面板`), and one-click pan-to-sticky (`定位便签`).
  - Upload `.pdf` or `.pptx` files (`导入 PDF / PPTX 拆页上墙`) from the `模板/导入` left sidebar tab or modal to tile slides/pages onto ordered infinite canvas `Frame` grids.
- **Resource Stencil & Whole-Board Scene Template Modal (`BoardsResourceModal`) + Print & High-DPI Export Modal (`BoardsPrintExportModal`)**:
  - Browse/search 4 vector stencil packs (`云原生架构 / BPMN 流程 / UI 线框 / 状态徽章`) and 5 multi-frame whole-board scene templates (`系统架构 / 迭代复盘 / 用户故事地图 / 商业模式画布 / 故障鱼骨图`), plus multi-scale (`1x~4x`) Print & Export preview modal and Breakout Frame group assignment in Inspector.
- **Live UI Facade Extension (`@yudaocode/univer-boards-ui/facade`)**:
  - Extends `FEnum.BoardInteractionMode` and `FBoard` with live renderer-synced methods: `getInteractionMode / setInteractionMode`, `getSettings / setSettings`, `getObjectListPanelOpen / setObjectListPanelOpen`, `findElementsByText`, `focusElement`, `getElementViewportPoint`, `analyzeRenderedLayout`, and `getScreenshot`.

## Usage

```ts
import { LocaleType, Univer } from '@univerjs/core';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import { createSampleArchitectureBoardData, UniverBoardsPlugin } from '@yudaocode/univer-boards';
import { UniverBoardsUIPlugin } from '@yudaocode/univer-boards-ui';
import '@yudaocode/univer-boards-ui/facade';
import '@yudaocode/univer-boards-ui/styles.css';

const univer = new Univer({ locale: LocaleType.ZH_CN });
univer.registerPlugin(UniverRenderEnginePlugin);
univer.registerPlugin(UniverUIPlugin, { container: 'app' });
univer.registerPlugin(UniverBoardsPlugin);
univer.registerPlugin(UniverBoardsUIPlugin);
```
