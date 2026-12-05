# @yudaocode/univer-slides-ui

Interactive React Presentation Workbench UI plugin (`UniverSlidesUIPlugin`, `type = UniverInstanceType.UNIVER_SLIDE`) for `@yudaocode/univer-slides`.

## Key Workbench Features

- **Left Slide Sorter (`SlidesLeftSidebar`)**:
  - Collapsible slide sections (`章节分组`), live scaled vector SVG thumbnails, slide index & hidden/transition/animation/notes badges, layout chooser (`标题幻灯片`, `标题和内容`, `节标题`, `两栏内容`, `对比版式`, `空白版式`), duplicate, hide/show, reorder, and delete.
- **Interactive Center Stage & Speaker Notes (`SlidesCanvasStage`)**:
  - Quick-insert & formatting bar (`文本框`, `形状`, `连接线`, `表格`, `图表`, `智能图示 SmartArt`, `图片`, `母版版式`, `切换动画`, `查找替换`, `导入/导出 PPTX`, `导出 PDF`, `从头放映 / 当前页放映`);
  - Scaled canvas with alignment snap guides, multi-select, drag-to-move, 8-way resize & top rotation handle, double-click inline text & table cell editing, and live vector Chart & SmartArt rendering;
  - Resizable and collapsible bottom **演讲者备注栏 (Speaker Notes)**.
- **Right Property & Animation Inspector (`SlidesInspectorPanel`)**:
  - **页面与母版**: `16:9` / `4:3` / `A4` switcher, built-in theme palettes, background editor, slide transitions & auto-advance timing;
  - **元素样式与数据**: Alignment & Z-order controls, geometry/fill/stroke/WordArt styling, Chart & SmartArt data editors, and `${}` / `#{}` dataset JSON template compiler;
  - **动画时间轴**: Entrance / Emphasis / Exit animation list with trigger, duration, and delay controls.
- **Full-Screen Presenter & Teleprompter (`SlidesPresenterModal`)**:
  - Dual-pane **演讲者视图** (active slide + Next Slide preview + Speaker Notes teleprompter with `A-` / `A+` + live Elapsed Timer) and clean **全屏放映**;
  - Interactive **激光笔 (Laser Pointer)** glowing cursor trail, **画笔批注 (Live Ink Overlay)**, slide jump overview grid, and keyboard navigation (`ArrowRight`, `Space`, `ArrowLeft`, `Escape`).

## Usage

```ts
import { LocaleType, Univer } from '@univerjs/core';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import { createSampleExecutiveDeckData, UniverSlidesPlugin } from '@yudaocode/univer-slides';
import { UniverSlidesUIPlugin } from '@yudaocode/univer-slides-ui';
import '@yudaocode/univer-slides-ui/styles.css';

const univer = new Univer({ locale: LocaleType.ZH_CN });
univer.registerPlugin(UniverRenderEnginePlugin);
univer.registerPlugin(UniverUIPlugin, { container: 'app' });
univer.registerPlugin(UniverSlidesPlugin);
univer.registerPlugin(UniverSlidesUIPlugin, { defaultOpenInspector: true });
```
