# @yudaocode/univer-bases

Relational multi-table database unit plugin (`UniverInstanceType.UNIVER_BASE`) for Univer `@1.6.2`.

## Key Capabilities

- **Multi-Table Relational Unit Model (`BaseUnitModel`)**: Native `UnitModel<IBaseUnitData, UniverInstanceType.UNIVER_BASE>` managing ordered tables, views, cross-table relations, dashboards, and automation definitions.
- **27 Built-in Field Types (`BaseFieldType`)**:
  - **Basic & Rich**: `text`, `url`, `email`, `phone`, `number`, `currency`, `percent`, `date`, `duration`, `singleSelect`, `multiSelect`, `checkbox`, `rating`, `person`, `attachment`, `barcode`, `button`.
  - **System Auto**: `autoNumber`, `createdTime`, `lastModifiedTime`, `createdBy`, `lastModifiedBy`.
  - **Relational & Computed**:
    - `link`: Cross-table and self-table record references with automatic bidirectional `symmetricFieldId` synchronization.
    - `lookup`: Target field projection across linked records.
    - `rollup`: Linked record aggregation (`sum`, `avg`, `min`, `max`, `count`, `countValues`, `values`).
    - `count`: Count of linked records.
    - `formula`: Pure TypeScript recursive-descent formula evaluator (`{单价} * {数量}`, `IF`, `IFS`, `SWITCH`, `ROUND`, `SUM`, `AVG`, `MIN`, `MAX`, `CONCAT`, `AND`, `OR`, `NOT`, `LEN`, `UPPER`, `LOWER`, `TODAY`, `DAYS`, etc.) with cycle protection.
- **Query, Group, Gantt & Dashboard Engine**:
  - `queryBaseTableView(unitData, tableId, viewId)` with 10 filter operators (`and` / `or`), full-text search, multi-column sorting, multi-level hierarchical grouping, conditional row coloring, and column summary aggregations.
  - `computeBaseGanttTasks(unitData, tableId, viewId)` for timeline scheduling, milestones, and predecessor-to-successor dependency edges.
  - `computeBaseDashboardWidget(unitData, widget)` for KPI, Bar, Line, Pie, and Doughnut series aggregation.
- **Commands & Reversible Undo/Redo**: Complete command & mutation suite integrated with `IUndoRedoService`.
- **Browser + Node Pure-TS Codecs & Pluggable IO**:
  - `exportBaseToXlsxBytes` / `importXlsxBytesToBase`: Zero-Node-dependency OpenXML `.xlsx` multi-sheet <-> multi-table codec with styled headers, column widths, and automatic field type inference.
  - `exportBaseTableToCsv` / `importCsvToBaseTable`: RFC-4180 `.csv` and `.tsv` reader/writer.
  - `IBaseIoService` with pluggable `IBaseIoAdapter`.
- **Facade API (`@yudaocode/univer-bases/facade`)**: Extends `FUniver` (`createBase`, `getActiveBase`, `getBase`, `importBaseXlsx`, `exportBaseXlsx`) and provides `FBase`.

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
