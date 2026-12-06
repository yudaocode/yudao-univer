# @yudaocode/univer-bases

Relational multi-table database unit plugin (`UniverInstanceType.UNIVER_BASE`) for Univer `@1.6.3`.

## Key Capabilities

- **Multi-Table Relational Unit Model (`BaseUnitModel`)**: Native `UnitModel<IBaseUnitData, UniverInstanceType.UNIVER_BASE>` managing ordered tables, views, cross-table relations, dashboards, and automation definitions.
- **30+ Built-in Field Types & Aliases (`BaseFieldType`)**:
  - **Basic & Rich**: `text`, `url` / `link` (`{ text, url }`), `email`, `phone`, `number`, `currency`, `percent`, `progress`, `date`, `duration`, `singleSelect`, `multiSelect`, `checkbox`, `rating`, `person`, `group`, `attachment`, `barcode`, `button`.
  - **System Auto**: `autoNumber` / `numbering`, `recordId`, `createdTime` / `createdAt`, `lastModifiedTime` / `updatedAt`, `createdBy`, `lastModifiedBy` / `updatedBy`.
  - **Relational & Computed**:
    - `recordLink` / `link`: Cross-table and self-table record references with automatic bidirectional `symmetricFieldId` synchronization.
    - `lookup`: Target field projection across linked records.
    - `rollup`: Linked record aggregation (`sum`, `avg`, `min`, `max`, `count`, `countValues`, `values`).
    - `count`: Count of linked records.
    - `formula`: Pure TypeScript recursive-descent formula evaluator supporting both `{单价} * {数量}` field references and structured `Table[[#This Row],[Field]]` / `Table[Field]` references (`IF`, `IFS`, `SWITCH`, `ROUND`, `SUM`, `AVG`, `MIN`, `MAX`, `CONCAT`, `AND`, `OR`, `NOT`, `LEN`, `UPPER`, `LOWER`, `TODAY`, `DAYS`, etc.) with cycle protection.
- **Query, Hierarchical Tree, Gantt & Dashboard Engine**:
  - `queryBaseTableView(unitData, tableId, viewId)` with 10 filter operators (`and` / `or`), full-text search, multi-column sorting, multi-level hierarchical grouping, conditional row coloring, and column summary aggregations.
  - `computeBaseHierarchicalList(unitData, tableId, viewId)` resolving self-referential `link` parent pointers into depth-indented hierarchical tree nodes with cycle protection.
  - `isFormFieldVisible` / `isFormFieldRequired` & `resolveBaseDetailLayout` supporting conditional form field rules (`visibleWhen`, `conditionalRequired`) and multi-section 1/2-column record detail layouts (`UpdateBaseDetailLayoutCommand`).
  - `computeBaseGanttTasks(unitData, tableId, viewId)` for timeline scheduling, milestones, and predecessor-to-successor dependency edges.
  - `computeBasePivotView(unitData, table, view)` & `renderBasePivotChartSvg(...)`: 9th `pivot` view supporting multi-level row/column cross-tabulation, 8 `showValuesAs` modes, cell-level drill-down `recordIds`, and `table | chart | chart-and-table` display modes.
  - `computeBaseDashboard(unitData, dashboard)` & `computeBaseDashboardWidget(...)`: 12-column free-layout Dashboard 2.0 supporting interactive global `tableFilter` linkage across sibling widgets, `pivotChart`, `formulaShape`, `text`, `image`, `funnel`, `scatter`, KPI, Bar, Line, Pie, and Doughnut widgets.
- **Record-Anchored Thread Comments**: `AddBaseRecordCommentCommand`, `ReplyBaseRecordCommentCommand`, `ResolveBaseRecordCommentCommand`, and `DeleteBaseRecordCommentCommand` with `@mention` extraction across views.
- **Live Multi-Step Automation Trigger Engine (`base-automation-engine.ts`)**:
  - Supports `recordCreated`, `recordUpdated`, `fieldChanged`, `conditionMatched`, `scheduled`, and `webhookReceived` triggers with filter conditions, multi-step pipelines (`updateRecord` with `{字段名}` & `=FORMULA` interpolation, `createLinkedRecord` with bidirectional linking, `ifElse`, `loopRecords`, `httpWebhook` with pluggable `webhookExecutor` or offline queue), execution audit logs (`automationLogs`), and recursion protection (`depth <= 3`).
- **Row-Level Read Scope & Cross-Base Table Sync (`base-sync-and-acl.ts`)**:
  - `applyBaseRowReadScope(unitData, context)` for role/owner row filtering and restricted field masking.
  - `syncOneWayBaseTable`, `syncTwoWayBaseTables` (`lastModifiedTime` conflict resolution), and `mergeMultipleSourcesIntoBaseTable` (multi-source consolidation with deduplication).
- **Commands & Reversible Undo/Redo**: Complete command & mutation suite integrated with `IUndoRedoService`.
- **Browser + Node Pure-TS Codecs & Pluggable IO**:
  - `exportBaseToXlsxBytes` / `importXlsxBytesToBase`: Zero-Node-dependency OpenXML `.xlsx` multi-sheet <-> multi-table codec with styled headers, column widths, and automatic field type inference.
  - `exportBaseTableToCsv` / `importCsvToBaseTable`: RFC-4180 `.csv` and `.tsv` reader/writer.
  - `exportBaseToPdfBytes` & `exportBasePrintHtml`: Zero-dependency multi-page CJK vector PDF 1.4 & paginated A4/Letter Print HTML exporter for Grid, Pivot View, Gantt, and Dashboards.
  - `IBaseIoService` with pluggable `IBaseIoAdapter`.
- **Facade & Locale API (`@yudaocode/univer-bases/facade` · `@yudaocode/univer-bases-ui/facade` · `/locale/*`)**: Extends `FUniver`, `FEnum` (`BaseFieldType` including `Progress` & `Group`, `BaseViewType`, `BaseFilterOperator`, etc.), and 12 cancelable `BeforeBase*` / `Base*` events, providing `FBase`, `FBaseTable` (including structured `Table[[#This Row],[Field]]` formulas via `getFormulaName()`), `FBaseTableField`, `FBaseTableRecord`, `FBaseTableRange`, `FBaseTableView`, `FBasePivotView`, `FBaseDashboard`, `FBasePermission`, `FBaseObjectPermission`, and `FBaseUI`.

## Quick Start

```ts
import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { createSampleProjectBaseData, UniverBasesPlugin } from '@yudaocode/univer-bases';
import '@yudaocode/univer-bases/facade';

const univer = new Univer({ locale: LocaleType.ZH_CN });
univer.registerPlugin(UniverBasesPlugin);

const univerAPI = FUniver.newAPI(univer);
const base = univerAPI.createBase(createSampleProjectBaseData());

const viewResult = base.queryView('tbl_tasks', 'vw_task_grid');
const xlsxBytes = base.exportXlsx();
```
