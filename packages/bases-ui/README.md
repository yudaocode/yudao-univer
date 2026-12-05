# @yudaocode/univer-bases-ui

React Workbench UI plugin for `@yudaocode/univer-bases` (`UniverInstanceType.UNIVER_BASE`).

## Key Capabilities

- **Full Univer Workbench Integration (`UniverBasesUIPlugin`)**:
  - `BuiltInUIPart.LEFT_SIDEBAR` (`BasesLeftSidebar`): Multi-table navigator, dashboard switcher, and enterprise template presets.
  - `BuiltInUIPart.CONTENT` (`BasesMainView`): View switcher toolbar, active view viewport, and slide-over `RecordDetailDrawer`.
  - `BuiltInUIPart.FOOTER` (`BasesStatusBar`): Live record counts, visible field summary, selection state, and revision indicator.
  - `BuiltInUIPart.GLOBAL` (`BasesModalsHost`): `.xlsx` / `.csv` / `.tsv` Import & Export modals and cross-table Link Record Picker modal.
  - `ISidebarService` (`BasesInspectorPanel`) & Ribbon Menu integration (`IMenuManagerService`).
- **6 Interactive Table Views + Live Dashboard View**:
  1. **Grid View (`表格视图`)**: Sticky row index & primary column, field type icons, click-to-configure field popover, rich inline cell editors (select pills, rating stars, checkboxes, inline barcode SVG preview, action buttons, link chips, computed badges), collapsible group headers, and summary footer row.
  2. **Kanban View (`看板视图`)**: Grouped lanes by `singleSelect` or `person`, numeric column sum badges, drag-and-drop or directional card movement, and quick card creation.
  3. **Calendar View (`日历视图`)**: 7-column monthly grid bound to configurable `date` fields, colored event pills, and single-click day record creation.
  4. **Gallery View (`画廊视图`)**: Responsive card grid with gradient cover banners and structured key-value field badges.
  5. **Gantt & Timeline View (`甘特图` & `时间轴`)**: Split task table + scrollable day/week/month timeline, progress bars, diamond milestone markers, and crisp vector SVG orthogonal dependency arrows.
  6. **Form View (`表单收集`)**: Dual **Design** and **Fill & Submit** modes with required-field validation and instant submission confirmation.
  7. **Dashboard View (`数据仪表盘`)**: KPI metric cards and pure-SVG Bar, Line, Pie, and Doughnut charts computed live across tables.

## Quick Start

```ts
import { LocaleType, Univer } from '@univerjs/core';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import { UniverBasesPlugin } from '@yudaocode/univer-bases';
import { UniverBasesUIPlugin } from '@yudaocode/univer-bases-ui';
import '@yudaocode/univer-bases-ui/styles.css';

const univer = new Univer({ locale: LocaleType.ZH_CN });
univer.registerPlugin(UniverRenderEnginePlugin);
univer.registerPlugin(UniverUIPlugin, { container: 'app' });
univer.registerPlugin(UniverBasesPlugin);
univer.registerPlugin(UniverBasesUIPlugin);
```
