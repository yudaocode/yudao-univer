# @yudaocode/univer-bases-ui

React Workbench UI plugin for `@yudaocode/univer-bases` (`UniverInstanceType.UNIVER_BASE`).

## Key Capabilities

- **Full Univer Workbench Integration (`UniverBasesUIPlugin`)**:
  - `BuiltInUIPart.LEFT_SIDEBAR` (`BasesLeftSidebar`): Multi-table navigator, dashboard switcher, and enterprise template presets.
  - `BuiltInUIPart.CONTENT` (`BasesMainView`): View switcher toolbar, active view viewport, and slide-over `RecordDetailDrawer` (supporting 1-column / 2-column switching and collapsible custom field sections).
  - `BuiltInUIPart.FOOTER` (`BasesStatusBar`): Live record counts, visible field summary, selection state, and revision indicator.
  - `BuiltInUIPart.GLOBAL` (`BasesModalsHost`): `.xlsx` / `.csv` / `.tsv` Import & Export modals, cross-table Link Record Picker modal, and Visual Multi-Step `AutomationBuilderModal`.
  - `ISidebarService` (`BasesInspectorPanel` with live automation triggers, dry-run execution, and run logs) & Ribbon Menu integration (`IMenuManagerService`).
- **8 Interactive Table Views + Live Dashboard View**:
  1. **Grid View (`表格视图`)**: Sticky row index & primary column, field type icons, click-to-configure field popover, rich inline cell editors (select pills, rating stars, checkboxes, inline barcode SVG preview, action buttons, link chips, computed badges), collapsible group headers, and summary footer row.
  2. **List / Tree View (`列表视图`)**: Hierarchical nested tree rows resolved from parent `link` fields with expand/collapse chevrons, indentation guides, status/assignee/date badges, inline `+ 子记录` creation, and promote/demote hierarchy controls.
  3. **Kanban View (`看板视图`)**: Grouped lanes by `singleSelect` or `person`, numeric column sum badges, drag-and-drop or directional card movement, and quick card creation.
  4. **Calendar View (`日历视图`)**: 7-column monthly grid bound to configurable `date` fields, colored event pills, and single-click day record creation.
  5. **Gallery View (`画廊视图`)**: Responsive card grid with gradient cover banners and structured key-value field badges.
  6. **Gantt & Timeline View (`甘特图` & `时间轴`)**: Split task table + scrollable day/week/month timeline, progress bars, diamond milestone markers, and crisp vector SVG orthogonal dependency arrows.
  7. **Form View (`表单收集`)**: Dual **Design** and **Fill & Submit** modes with real-time conditional field visibility (`visibleWhen`), conditional required validation, and instant submission confirmation.
  8. **Dashboard View (`数据仪表盘`)**: KPI metric cards and pure-SVG Bar, Line, Pie, and Doughnut charts computed live across tables.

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
