import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, resolve } from 'node:path';
import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { describe, expect, it } from 'vitest';
import {
  AddBaseRecordCommentCommand,
  type BaseUnitModel,
  computeBaseDashboard,
  computeBaseDashboardWidget,
  computeBasePivotView,
  createSampleProjectBaseData,
  DeleteBaseRecordCommentCommand,
  DeleteBaseRecordsCommand,
  encodePdfUtf16BeHex,
  evaluateBaseAggregateFormula,
  exportBasePrintHtml,
  exportBaseToPdfBytes,
  IBaseIoService,
  type IBaseRecordComment,
  type IBaseUnitData,
  normalizeBaseDashboardWidgetLayout,
  renderBasePivotChartSvg,
  ReplyBaseRecordCommentCommand,
  ResolveBaseRecordCommentCommand,
  UpdateBaseRecordCommand,
  UniverBasesPlugin,
} from '../index';
import {
  FBaseDashboard,
  FBaseObjectPermission,
  FBasePermission,
  FBasePivotView,
  FBaseTable,
  FBaseTableField,
  FBaseTableRange,
  FBaseTableRecord,
} from '../facade';

function collectSrcTsFiles(dir: string): string[] {
  const out: string[] = [];
  for (const entry of readdirSync(dir)) {
    if (entry === 'node_modules' || entry === 'lib' || entry === '__tests__') continue;
    const full = join(dir, entry);
    const st = statSync(full);
    if (st.isDirectory()) {
      out.push(...collectSrcTsFiles(full));
    } else if (/\.(ts|tsx)$/.test(entry)) {
      out.push(full);
    }
  }
  return out;
}

describe('@yudaocode/univer-bases Wave 1D — Pivot View, 12-Col Dashboard 2.0, Thread Comments, PDF 1.4 & OO Facades', () => {
  it('computes 9th View Type Pivot View cross-tab matrix, hierarchies, showValuesAs, drill-down recordIds & SVG charts', () => {
    const unit = createSampleProjectBaseData({ id: 'pivot-test' });
    const tasksTable = unit.tables.tbl_tasks;
    const pivotView = tasksTable.views.vw_task_pivot;

    // 1. Default normal sum aggregation on fld_task_hours by status x project stage
    const res = computeBasePivotView(unit, tasksTable, pivotView);
    expect(res.totalRecordCount).toBe(5);
    // Total hours in preset: 32 + 40 + 12 + 28 + 24 = 136
    expect(res.grandTotal.primaryRawValue).toBe(136);
    expect(res.grandTotal.primaryValue).toBe(136);
    expect(res.rowHeaders.length).toBe(3); // 已完成, 进行中, 代码评审
    expect(res.columnHeaders.length).toBe(3); // 研发推进, 联调测试, 已上线

    // Sum of rowTotals === grandTotal; sum of columnTotals === grandTotal
    const sumRowTotals = res.rowTotals.reduce((acc, r) => acc + r.primaryRawValue, 0);
    const sumColTotals = res.columnTotals.reduce((acc, c) => acc + c.primaryRawValue, 0);
    expect(sumRowTotals).toBe(136);
    expect(sumColTotals).toBe(136);

    // Verify cell drill-down recordIds: "进行中" x "研发推进" -> rec_task_2 (40h)
    const doingDevCell = res.cellsByKey['进行中::研发推进'];
    expect(doingDevCell).toBeDefined();
    expect(doingDevCell.recordIds).toEqual(['rec_task_2']);
    expect(doingDevCell.primaryValue).toBe(40);

    // 2. Multi-level row hierarchy & subtotals
    const multiRowRes = computeBasePivotView(unit, tasksTable, pivotView, {
      pivotConfig: {
        rowFieldIds: ['fld_task_status', 'fld_task_eval'],
        columnFieldIds: ['fld_task_verified'],
        valueSpecs: [{ fieldId: 'fld_task_hours', aggregation: 'sum', showValuesAs: 'normal' }],
        displayMode: 'chart-and-table',
      },
    });
    expect(multiRowRes.rowHierarchy.length).toBe(3);
    const doneSubNode = multiRowRes.rowHierarchy.find((n) => n.value === '已完成');
    expect(doneSubNode?.recordCount).toBe(2);
    expect(doneSubNode?.subtotalValues[0]?.rawValue).toBe(56); // 32 + 24
    expect(doneSubNode?.children.length).toBe(1);

    // 3. Verify showValuesAs: percentOfGrandTotal, percentOfRowTotal, percentOfColumnTotal
    const pctGrand = computeBasePivotView(unit, tasksTable, pivotView, {
      pivotConfig: {
        rowFieldIds: ['fld_task_status'],
        columnFieldIds: ['fld_task_proj_stage'],
        valueSpecs: [
          {
            fieldId: 'fld_task_hours',
            aggregation: 'sum',
            showValuesAs: 'percentOfGrandTotal',
          },
        ],
        displayMode: 'table',
      },
    });
    expect(pctGrand.grandTotal.primaryValue).toBe(100);
    expect(pctGrand.grandTotal.formattedPrimaryValue).toBe('100%');
    const rowPctSum = pctGrand.rowTotals.reduce((acc, r) => acc + r.primaryValue, 0);
    expect(rowPctSum).toBeCloseTo(100, 1);

    const pctRow = computeBasePivotView(unit, tasksTable, pivotView, {
      pivotConfig: {
        rowFieldIds: ['fld_task_status'],
        columnFieldIds: ['fld_task_proj_stage'],
        valueSpecs: [
          {
            fieldId: 'fld_task_hours',
            aggregation: 'sum',
            showValuesAs: 'percentOfRowTotal',
          },
        ],
        displayMode: 'table',
      },
    });
    // Row "进行中" has 40h (研发推进) + 28h (联调测试) = 68h -> 58.82% + 41.18% = 100%
    const doingRowIdx = pctRow.rowHeaders.findIndex((h) => h.key === '进行中');
    expect(doingRowIdx).toBeGreaterThanOrEqual(0);
    const doingCellsSum = pctRow.matrix[doingRowIdx].reduce((acc, c) => acc + c.primaryValue, 0);
    expect(doingCellsSum).toBeCloseTo(100, 1);
    expect(pctRow.rowTotals[doingRowIdx].primaryValue).toBe(100);

    const pctCol = computeBasePivotView(unit, tasksTable, pivotView, {
      pivotConfig: {
        rowFieldIds: ['fld_task_status'],
        columnFieldIds: ['fld_task_proj_stage'],
        valueSpecs: [
          {
            fieldId: 'fld_task_hours',
            aggregation: 'sum',
            showValuesAs: 'percentOfColumnTotal',
          },
        ],
        displayMode: 'table',
      },
    });
    const devColIdx = pctCol.columnHeaders.findIndex((c) => c.key === '研发推进');
    expect(devColIdx).toBeGreaterThanOrEqual(0);
    const devColSum = pctCol.matrix.reduce((acc, row) => acc + row[devColIdx].primaryValue, 0);
    expect(devColSum).toBeCloseTo(100, 1);
    expect(pctCol.columnTotals[devColIdx].primaryValue).toBe(100);

    // 4. Vector SVG chart rendering across all 6 chart types
    for (const chartType of ['column', 'bar', 'line', 'pie', 'doughnut', 'funnel'] as const) {
      const svg = renderBasePivotChartSvg(res, chartType);
      expect(svg).toContain('<svg');
      expect(svg).toContain(`data-chart-type="${chartType}"`);
      expect(svg).toContain('</svg>');
    }
  });

  it('computes 12-Column Dashboard 2.0 widgets (tableFilter global linkage, pivotChart, formulaShape, text, image, funnel & scatter)', () => {
    const unit = createSampleProjectBaseData({ id: 'dash-2-test' });
    const tasksTable = unit.tables.tbl_tasks;
    const allTaskRecords = tasksTable.recordOrder.map((id) => tasksTable.records[id]);

    // 1. Table-level aggregate formula evaluator
    expect(
      evaluateBaseAggregateFormula('SUM({立项预算})', Object.values(unit.tables.tbl_projects.records), unit.tables.tbl_projects, unit)
    ).toBe(480000 + 320000 + 260000);
    expect(
      evaluateBaseAggregateFormula('COUNTIF({任务状态}, "已完成")', allTaskRecords, tasksTable, unit)
    ).toBe(2);
    expect(
      evaluateBaseAggregateFormula('SUMIF({任务状态}, "已完成", {预估工时})', allTaskRecords, tasksTable, unit)
    ).toBe(32 + 24);
    expect(
      evaluateBaseAggregateFormula('ROUND(AVG({预估工时}), 1)', allTaskRecords, tasksTable, unit)
    ).toBeCloseTo(136 / 5, 1);

    // 2. Legacy widthSpan seamless mapping + 12-column explicit layout
    expect(
      normalizeBaseDashboardWidgetLayout({
        id: 'w_legacy_2',
        title: '全宽',
        type: 'bar',
        widthSpan: 2,
      }).columnSpan
    ).toBe(12);
    expect(
      normalizeBaseDashboardWidgetLayout({
        id: 'w_explicit',
        title: '四列卡',
        type: 'kpi',
        layout: { column: 4, row: 0, columnSpan: 4, rowSpan: 3 },
      })
    ).toEqual({ column: 4, row: 0, columnSpan: 4, rowSpan: 3 });

    // 3. Build a Dashboard 2.0 with global tableFilter dynamically filtering sibling KPI, formulaShape, pivotChart, funnel & scatter
    unit.dashboards = [
      {
        id: 'dash_v2',
        name: '12列自由布局联动看板',
        widgets: [
          {
            id: 'wdg_global_filter',
            title: '任务状态全局筛选',
            type: 'tableFilter',
            tableId: 'tbl_tasks',
            filterFieldId: 'fld_task_status',
            filterOperator: 'is',
            selectedFilterValue: '',
            layout: { column: 0, row: 0, columnSpan: 12, rowSpan: 2 },
          },
          {
            id: 'wdg_hours_kpi',
            title: '总工时KPI',
            type: 'kpi',
            tableId: 'tbl_tasks',
            valueFieldId: 'fld_task_hours',
            aggregation: 'sum',
            layout: { column: 0, row: 2, columnSpan: 4, rowSpan: 3 },
          },
          {
            id: 'wdg_formula_card',
            title: '高工时完成核算',
            type: 'formulaShape',
            tableId: 'tbl_tasks',
            formulaExpression: 'SUM({核算研发费用})',
            layout: { column: 4, row: 2, columnSpan: 4, rowSpan: 3 },
          },
          {
            id: 'wdg_pivot_card',
            title: '透视图表组件',
            type: 'pivotChart',
            tableId: 'tbl_tasks',
            pivotConfig: {
              rowFieldIds: ['fld_task_status'],
              columnFieldIds: [],
              valueSpecs: [{ fieldId: 'fld_task_hours', aggregation: 'sum' }],
              displayMode: 'chart',
              chartType: 'bar',
            },
            layout: { column: 8, row: 2, columnSpan: 4, rowSpan: 4 },
          },
          {
            id: 'wdg_funnel_card',
            title: '工时漏斗',
            type: 'funnel',
            tableId: 'tbl_tasks',
            groupByFieldId: 'fld_task_status',
            valueFieldId: 'fld_task_hours',
            aggregation: 'sum',
            layout: { column: 0, row: 5, columnSpan: 6, rowSpan: 4 },
          },
          {
            id: 'wdg_scatter_card',
            title: '工时与费用散点',
            type: 'scatter',
            tableId: 'tbl_tasks',
            xFieldId: 'fld_task_hours',
            valueFieldId: 'fld_task_cost',
            layout: { column: 6, row: 5, columnSpan: 6, rowSpan: 4 },
          },
          {
            id: 'wdg_text_card',
            title: '看板说明',
            type: 'text',
            markdownContent: '## 冲刺周报\n- **重点关注** 核心接口联调',
            layout: { column: 0, row: 9, columnSpan: 6, rowSpan: 3 },
          },
          {
            id: 'wdg_image_card',
            title: '架构示意图',
            type: 'image',
            imageUrl: 'https://example.com/arch.svg',
            objectFit: 'cover',
            layout: { column: 6, row: 9, columnSpan: 6, rowSpan: 3 },
          },
        ],
      },
    ];
    unit.activeDashboardId = 'dash_v2';

    const beforeFilterResults = computeBaseDashboard(unit, 'dash_v2');
    const byIdBefore = Object.fromEntries(beforeFilterResults.map((r) => [r.widgetId, r]));
    expect(byIdBefore.wdg_hours_kpi.totalValue).toBe(136);
    expect(byIdBefore.wdg_pivot_card.chartSvg).toContain('<svg');
    expect(byIdBefore.wdg_scatter_card.scatterPoints?.length).toBe(5);
    expect(byIdBefore.wdg_text_card.renderedHtml).toContain('<h2>冲刺周报</h2>');
    expect(byIdBefore.wdg_text_card.renderedHtml).toContain('<strong>重点关注</strong>');
    expect(byIdBefore.wdg_image_card.imageUrl).toBe('https://example.com/arch.svg');
    expect(byIdBefore.wdg_global_filter.filterOptions?.length).toBeGreaterThanOrEqual(3);

    // Activate global tableFilter = "已完成" (matches rec_task_1 [32h, 32*450=14400] & rec_task_5 [24h, 24*440=10560])
    unit.dashboards[0].widgets[0].selectedFilterValue = '已完成';

    const afterFilterResults = computeBaseDashboard(unit, 'dash_v2');
    const byIdAfter = Object.fromEntries(afterFilterResults.map((r) => [r.widgetId, r]));
    expect(byIdAfter.wdg_hours_kpi.recordCount).toBe(2);
    expect(byIdAfter.wdg_hours_kpi.totalValue).toBe(56);
    expect(byIdAfter.wdg_formula_card.totalValue).toBe(32 * 450 + 24 * 440);
    expect(byIdAfter.wdg_pivot_card.recordCount).toBe(2);
    expect(byIdAfter.wdg_pivot_card.totalValue).toBe(56);
    expect(byIdAfter.wdg_scatter_card.scatterPoints?.length).toBe(2);

    // Also verify direct single-widget call auto-discovers owning dashboard's tableFilter!
    const directKpi = computeBaseDashboardWidget(unit, unit.dashboards[0].widgets[1]);
    expect(directKpi.totalValue).toBe(56);
  });

  it('supports Record-Anchored Thread Comments (add, @mention parsing, reply, resolve, delete & Undo/Redo)', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin);
    const injector = univer.__getInjector();
    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);

    const model = instanceService.createUnit<Partial<IBaseUnitData>, BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE,
      createSampleProjectBaseData({ id: 'cmt-unit' })
    );

    // Add comment on rec_task_2 with @mentions
    let createdCommentId = '';
    expect(
      commandService.syncExecuteCommand(AddBaseRecordCommentCommand.id, {
        unitId: 'cmt-unit',
        tableId: 'tbl_tasks',
        recordId: 'rec_task_2',
        author: '陈嘉树',
        text: '@林知远 @苏瑾言 甘特图连线已在高分屏完成验证！',
        onCreated: (cmt: IBaseRecordComment) => {
          createdCommentId = cmt.id;
        },
      })
    ).toBe(true);

    const commentsAfterAdd = model.getTable('tbl_tasks')!.recordComments?.rec_task_2 ?? [];
    expect(commentsAfterAdd.length).toBe(1);
    expect(commentsAfterAdd[0].mentions).toEqual(['林知远', '苏瑾言']);
    expect(commentsAfterAdd[0].resolved).toBe(false);

    // Reply to comment
    expect(
      commandService.syncExecuteCommand(ReplyBaseRecordCommentCommand.id, {
        unitId: 'cmt-unit',
        tableId: 'tbl_tasks',
        recordId: 'rec_task_2',
        commentId: createdCommentId,
        author: '林知远',
        text: '收到，准予合入主干。',
      })
    ).toBe(true);
    expect(
      model.getTable('tbl_tasks')!.recordComments?.rec_task_2?.[0].replies.length
    ).toBe(1);

    // Resolve comment
    expect(
      commandService.syncExecuteCommand(ResolveBaseRecordCommentCommand.id, {
        unitId: 'cmt-unit',
        tableId: 'tbl_tasks',
        recordId: 'rec_task_2',
        commentId: createdCommentId,
        resolved: true,
      })
    ).toBe(true);
    expect(
      model.getTable('tbl_tasks')!.recordComments?.rec_task_2?.[0].resolved
    ).toBe(true);

    // Undo resolve -> back to unresolved
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(
      model.getTable('tbl_tasks')!.recordComments?.rec_task_2?.[0].resolved
    ).toBe(false);
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(
      model.getTable('tbl_tasks')!.recordComments?.rec_task_2?.[0].resolved
    ).toBe(true);

    // Delete comment
    expect(
      commandService.syncExecuteCommand(DeleteBaseRecordCommentCommand.id, {
        unitId: 'cmt-unit',
        tableId: 'tbl_tasks',
        recordId: 'rec_task_2',
        commentId: createdCommentId,
      })
    ).toBe(true);
    expect(model.getTable('tbl_tasks')!.recordComments?.rec_task_2).toBeUndefined();

    // Deleting a record cleans up its comments cleanly
    expect(model.getTable('tbl_tasks')!.recordComments?.rec_task_1?.length).toBe(1);
    expect(
      commandService.syncExecuteCommand(DeleteBaseRecordsCommand.id, {
        unitId: 'cmt-unit',
        tableId: 'tbl_tasks',
        recordIds: ['rec_task_1'],
      })
    ).toBe(true);
    expect(model.getTable('tbl_tasks')!.recordComments?.rec_task_1).toBeUndefined();

    univer.dispose();
  });

  it('exports valid multi-page %PDF-1.4 binary bytes (with CJK UTF-16BE CIDFontType2 & pagination) and Print HTML across Grid, Pivot, Gantt & Dashboard', async () => {
    const unit = createSampleProjectBaseData({ id: 'pdf-unit', name: '企业研发打印测试库' });
    const decoder = new TextDecoder('latin1');

    // 1. Multi-page Grid PDF with rowsPerPage = 2 (5 tasks -> 3 pages!)
    const gridPdf = exportBaseToPdfBytes(unit, {
      tableId: 'tbl_tasks',
      viewId: 'vw_task_grid',
      rowsPerPage: 2,
      orientation: 'landscape',
    });
    expect(gridPdf.byteLength).toBeGreaterThan(1500);
    const pdfText = decoder.decode(gridPdf);
    expect(pdfText.startsWith('%PDF-1.4\n')).toBe(true);
    expect(pdfText.trimEnd().endsWith('%%EOF')).toBe(true);
    expect(pdfText).toContain('/Type /Catalog');
    expect(pdfText).toContain('/Count 3');
    expect(pdfText).toContain('/Subtype /CIDFontType2');
    expect(pdfText).toContain('/Encoding /UniGB-UCS2-H');
    expect(pdfText).toContain('Page 1 / 3');
    expect(pdfText).toContain('Page 2 / 3');
    expect(pdfText).toContain('Page 3 / 3');
    // Verify CJK UTF-16BE hex encoding of "任务标题" appears in repeating header streams
    const headerHex = encodePdfUtf16BeHex('任务标题');
    expect(pdfText.split(headerHex).length - 1).toBe(3); // Repeated on all 3 pages!

    // 2. Pivot View PDF & Print HTML
    const pivotPdf = exportBaseToPdfBytes(unit, {
      tableId: 'tbl_tasks',
      viewId: 'vw_task_pivot',
    });
    const pivotPdfStr = decoder.decode(pivotPdf);
    expect(pivotPdfStr.startsWith('%PDF-1.4')).toBe(true);
    expect(pivotPdfStr.trimEnd().endsWith('%%EOF')).toBe(true);
    expect(pivotPdfStr).toContain(encodePdfUtf16BeHex('行总计'));

    const pivotHtml = exportBasePrintHtml(unit, {
      tableId: 'tbl_tasks',
      viewId: 'vw_task_pivot',
    });
    expect(pivotHtml).toContain('<!DOCTYPE html>');
    expect(pivotHtml).toContain('data-print-mode="pivot"');
    expect(pivotHtml).toContain('<svg');
    expect(pivotHtml).toContain('<thead>');
    expect(pivotHtml).toContain('<tfoot>');

    // 3. Gantt & Dashboard PDF + Print HTML
    const ganttHtml = exportBasePrintHtml(unit, {
      tableId: 'tbl_tasks',
      viewId: 'vw_task_gantt',
    });
    expect(ganttHtml).toContain('data-print-mode="gantt"');
    expect(ganttHtml).toContain('<svg');

    const ganttPdf = exportBaseToPdfBytes(unit, {
      tableId: 'tbl_tasks',
      viewId: 'vw_task_gantt',
    });
    expect(decoder.decode(ganttPdf).startsWith('%PDF-1.4')).toBe(true);

    const dashHtml = exportBasePrintHtml(unit, { mode: 'dashboard' });
    expect(dashHtml).toContain('data-print-mode="dashboard"');
    expect(dashHtml).toContain('立项总预算规模');

    const dashPdf = exportBaseToPdfBytes(unit, { mode: 'dashboard', rowsPerPage: 3 });
    const dashPdfStr = decoder.decode(dashPdf);
    expect(dashPdfStr).toContain('/Count 2'); // 6 widgets / 3 per page = 2 pages
    expect(dashPdfStr).toContain('Page 1 / 2');
    expect(dashPdfStr).toContain('Page 2 / 2');

    // 4. BaseIoService integration
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin);
    const ioService = univer.__getInjector().get(IBaseIoService);
    const ioPdf = await ioService.exportPdf(unit, { rowsPerPage: 2 });
    expect(ioPdf[0]).toBe(0x25); // '%'
    const ioHtml = await ioService.exportPrintHtml(unit, { rowsPerPage: 2 });
    expect(ioHtml).toContain('Page 3 / 3');
    univer.dispose();
  });

  it('exposes complete Object-Oriented Facade Hierarchy (FBaseTable, FBaseTableField, FBaseTableRecord, FBasePivotView, FBaseDashboard, FBasePermission & FBaseObjectPermission)', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const fBase = univerAPI.createBase(
      createSampleProjectBaseData({ id: 'oo-facade-base', name: '面向对象Facade库' })
    );

    // 1. FBaseTable & FBaseTableField
    const activeTbl = fBase.getActiveTable();
    expect(activeTbl).toBeInstanceOf(FBaseTable);
    expect(activeTbl?.getId()).toBe('tbl_tasks');

    const projTbl = fBase.getTableById('tbl_projects');
    expect(projTbl).toBeInstanceOf(FBaseTable);
    expect(projTbl?.getName()).toBe('研发项目与里程碑管理');

    const newField = activeTbl!.addField({
      name: '冲刺积分',
      type: 'number',
      config: { precision: 0 },
    });
    expect(newField).toBeInstanceOf(FBaseTableField);
    expect(newField!.getName()).toBe('冲刺积分');
    expect(newField!.setName('敏捷故事点')).toBe(true);
    expect(activeTbl!.getFieldByName('敏捷故事点')?.getId()).toBe(newField!.getId());

    // 2. FBaseTableRecord + Record Thread Comments via both FBase & FBaseTableRecord
    const newRec = activeTbl!.addRecord({
      fld_task_title: 'OO Facade 新建记录',
      fld_task_status: '进行中',
      fld_task_hours: 20,
      fld_task_rate: 500,
      [newField!.getId()]: 8,
    });
    expect(newRec).toBeInstanceOf(FBaseTableRecord);
    expect(newRec!.getValue('敏捷故事点')).toBe(8);
    // Computed formula field {单价成本} * {预估工时} = 500 * 20 = 10000
    expect(newRec!.getValue('核算研发费用')).toBe(10000);
    expect(newRec!.setValue('敏捷故事点', 13)).toBe(true);
    expect(newRec!.getValue('敏捷故事点')).toBe(13);

    const cmt = fBase.addRecordComment(newRec!.getId(), '@林知远 请确认故事点评估', {
      author: '苏瑾言',
    });
    expect(cmt).toBeTruthy();
    expect(fBase.getRecordComments(newRec!.getId()).length).toBe(1);
    expect(newRec!.replyComment(cmt!.id, '已确认 13 点合理', { author: '林知远' })).toBe(true);
    expect(newRec!.resolveComment(cmt!.id, true)).toBe(true);
    expect(newRec!.getComments()[0].resolved).toBe(true);
    expect(newRec!.getComments()[0].replies.length).toBe(1);

    // 3. FBasePivotView
    const pivotFacade = activeTbl!.createPivotView('故事点透视表', {
      rowFieldIds: ['fld_task_status'],
      columnFieldIds: [],
      valueSpecs: [{ fieldId: newField!.getId(), aggregation: 'sum', showValuesAs: 'normal' }],
      displayMode: 'chart-and-table',
      chartType: 'doughnut',
    });
    expect(pivotFacade).toBeInstanceOf(FBasePivotView);
    const pivotComputed = pivotFacade!.compute();
    expect(pivotComputed.grandTotal.primaryValue).toBe(13);
    expect(pivotFacade!.renderChartSvg()).toContain('data-chart-type="doughnut"');
    const drilled = pivotFacade!.drillDownCell('进行中', '__all_cols__');
    expect(drilled.some((r) => r.getId() === newRec!.getId())).toBe(true);

    // 4. FBaseDashboard
    expect(fBase.getDashboards().length).toBe(1);
    const customDash = fBase.createDashboard('高管经营驾驶舱');
    expect(customDash).toBeInstanceOf(FBaseDashboard);
    expect(customDash.getName()).toBe('高管经营驾驶舱');

    const fltWid = customDash.addWidget({
      title: '阶段筛选',
      type: 'tableFilter',
      tableId: 'tbl_projects',
      filterFieldId: 'fld_proj_stage',
      selectedFilterValue: '已上线',
      layout: { column: 0, row: 0, columnSpan: 12, rowSpan: 2 },
    });
    const fmlWid = customDash.addWidget({
      title: '上线项目预算总额',
      type: 'formulaShape',
      tableId: 'tbl_projects',
      formulaExpression: 'SUM({立项预算})',
      layout: { column: 0, row: 2, columnSpan: 6, rowSpan: 4 },
    });
    expect(fltWid).toBeTruthy();
    expect(fmlWid).toBeTruthy();
    // Only rec_proj_3 ("已上线") has budget 260,000
    expect(customDash.computeWidget(fmlWid!)?.totalValue).toBe(260000);
    expect(customDash.setTableFilterValue(fltWid!, '')).toBe(true);
    expect(customDash.computeWidget(fmlWid!)?.totalValue).toBe(1060000);

    // 5. FBasePermission & FBaseObjectPermission (Row-level & Field-level ACL)
    const perm = fBase.getPermission();
    expect(perm).toBeInstanceOf(FBasePermission);
    const projPerm = projTbl!.getPermission();
    expect(projPerm).toBeInstanceOf(FBaseObjectPermission);

    projPerm.addRule({
      roles: ['partner'],
      filters: [{ id: 'f_live', fieldId: 'fld_proj_stage', operator: 'is', value: '已上线' }],
      restrictedFieldIds: ['fld_proj_budget'],
      maskMode: 'mask',
      maskValue: '***',
    });

    expect(
      perm.checkRecordAccess('tbl_projects', 'rec_proj_3', {
        userId: 'ext_1',
        roles: ['partner'],
      })
    ).toBe(true);
    expect(
      perm.checkRecordAccess('tbl_projects', 'rec_proj_1', {
        userId: 'ext_1',
        roles: ['partner'],
      })
    ).toBe(false);

    const scopedSnap = projPerm.evaluateForUser({ userId: 'ext_1', roles: ['partner'] });
    expect(scopedSnap.tables.tbl_projects.recordOrder).toEqual(['rec_proj_3']);
    expect(scopedSnap.tables.tbl_projects.records.rec_proj_3.cells.fld_proj_budget).toBe('***');

    // 6. PDF & Print HTML via FBase
    const pdfBytes = fBase.exportPdfBytes({ mode: 'dashboard' });
    expect(pdfBytes[0]).toBe(0x25);
    const htmlStr = fBase.exportPrintHtml({ mode: 'dashboard' });
    expect(htmlStr).toContain('高管经营驾驶舱');

    univer.dispose();
  });

  it('supports FBaseTableRange (getRange, getRecordIds, getFieldIds, getValues, setValues & clear)', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const commandService = univer.__getInjector().get(ICommandService);

    const fBase = univerAPI.createBase(
      createSampleProjectBaseData({ id: 'range-facade-base', name: 'Range Facade 库' })
    );
    const projTbl = fBase.getTableById('tbl_projects')!;
    const orderedFields = projTbl.getFields();
    const priorityColIdx = orderedFields.findIndex((f) => f.getId() === 'fld_proj_priority');
    expect(priorityColIdx).toBeGreaterThanOrEqual(0);
    // fld_proj_priority, fld_proj_budget are adjacent editable fields in fieldOrder
    expect(orderedFields[priorityColIdx + 1]?.getId()).toBe('fld_proj_budget');

    const executedRecordCommands: string[] = [];
    const sub = commandService.onCommandExecuted((cmd) => {
      if (cmd.id === UpdateBaseRecordCommand.id) {
        executedRecordCommands.push((cmd.params as { recordId: string }).recordId);
      }
    });

    const range = projTbl.getRange(0, priorityColIdx, 2, 2);
    expect(range).toBeInstanceOf(FBaseTableRange);
    expect(range.getRowIndex()).toBe(0);
    expect(range.getColumnIndex()).toBe(priorityColIdx);
    expect(range.getNumRows()).toBe(2);
    expect(range.getNumColumns()).toBe(2);
    expect(range.getRecordIds()).toEqual(['rec_proj_1', 'rec_proj_2']);
    expect(range.getFieldIds()).toEqual(['fld_proj_priority', 'fld_proj_budget']);

    const initialValues = range.getValues();
    expect(initialValues).toHaveLength(2);
    expect(initialValues[0]).toEqual([5, 480000]);

    // Single-cell default dimensions check
    const singleCell = projTbl.getRange(0, 0);
    expect(singleCell.getNumRows()).toBe(1);
    expect(singleCell.getNumColumns()).toBe(1);
    expect(singleCell.getValues()).toEqual([['多维关系表计算引擎 V2']]);

    // setValues executes UpdateBaseRecordCommand once per row
    expect(
      range.setValues([
        [4, 520000],
        [5, 360000],
      ])
    ).toBe(true);
    expect(executedRecordCommands).toEqual(['rec_proj_1', 'rec_proj_2']);
    expect(range.getValues()).toEqual([
      [4, 520000],
      [5, 360000],
    ]);

    // clear() resets cells in the range to null
    expect(range.clear()).toBe(true);
    expect(range.getValues()).toEqual([
      [null, null],
      [null, null],
    ]);

    sub.dispose();
    univer.dispose();
  });

  it('maintains 100% clean-room runtime hygiene (zero node:* imports in src/)', () => {
    const srcFiles = collectSrcTsFiles(resolve(__dirname, '..'));

    for (const file of srcFiles) {
      const code = readFileSync(file, 'utf8');
      expect(code).not.toMatch(/from\s+['"]node:/);
    }
  });
});
