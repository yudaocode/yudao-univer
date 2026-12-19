import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { describe, expect, it } from 'vitest';
import {
  BaseDashboardWidgetType,
  BaseFieldKeyEnum,
  BaseFieldType,
  BaseFilterConjunction,
  BaseFilterOperator,
  UniverBasesPlugin,
} from '../index';
import { FBaseDashboard, FBasePivotView } from '../facade';

describe('v1.6.304 Bases Dashboard, PivotView & Table Overloads 1.6.3 Parity', () => {
  it('supports zero-arg, options-object, and string+options overloads on base.createDashboard and base.insertDashboard with undo/redo', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const base = univerAPI.createBase({
      id: 'v16304-dash-overloads',
      name: 'Dashboard Overloads Base',
      tables: {},
      tableOrder: [],
    });

    // 1. Object overload that previously threw `e.trim is not a function` in Chrome V3 live test
    const dashObj = base.createDashboard({ name: 'Dash 1', id: 'dash-obj-1' });
    expect(dashObj).toBeInstanceOf(FBaseDashboard);
    expect(dashObj.getId()).toBe('dash-obj-1');
    expect(dashObj.getName()).toBe('Dash 1');

    // 2. Zero-arg overload
    const dashZero = base.createDashboard();
    expect(dashZero).toBeInstanceOf(FBaseDashboard);
    expect(dashZero.getName()).toBe('Dashboard 2');

    // 3. String + options overload with index=0 insertion
    const dashFront = base.createDashboard('Executive Overview', {
      id: 'dash-exec',
      index: 0,
    });
    expect(dashFront.getId()).toBe('dash-exec');
    expect(base.getDashboards().map((d) => d.getId())).toEqual([
      'dash-exec',
      'dash-obj-1',
      dashZero.getId(),
    ]);

    // 4. Duplicate dashboard id throws Error per 1.6.3 spec
    expect(() => base.createDashboard('Collision', { id: 'dash-exec' })).toThrow();

    // 5. insertDashboard alias supports both object and string overloads
    const dashInsertedObj = base.insertDashboard({ name: 'Inserted Object Dash', id: 'dash-ins-1' });
    expect(dashInsertedObj.getName()).toBe('Inserted Object Dash');
    const dashInsertedStr = base.insertDashboard('Inserted String Dash', { id: 'dash-ins-2' });
    expect(dashInsertedStr.getId()).toBe('dash-ins-2');

    // 6. Undo & Redo
    expect(await base.undo()).toBe(true);
    expect(base.getDashboardById('dash-ins-2')).toBeNull();
    expect(await base.redo()).toBe(true);
    expect(base.getDashboardById('dash-ins-2')?.getName()).toBe('Inserted String Dash');

    univer.dispose();
  });

  it('implements all 16 official 1.6.3 FBaseDashboard methods with both positional and single-options overloads', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const base = univerAPI.createBase({
      id: 'v16304-dash-16-methods',
      name: 'Dashboard 16 Methods',
      tables: {},
      tableOrder: [],
    });

    const orders = base.insertTable('Orders', { primaryFieldName: 'OrderCode' });
    const regionFld = orders.addField('Region', BaseFieldType.SingleSelect, {
      config: {
        options: [
          { id: 'apac', name: 'APAC', color: '#2563EB' },
          { id: 'emea', name: 'EMEA', color: '#059669' },
        ],
      },
    });
    const revenueFld = orders.addField('Revenue', BaseFieldType.Number);

    orders.addRecord({ OrderCode: 'ORD-01', Region: 'apac', Revenue: 1200 }, BaseFieldKeyEnum.Name);
    orders.addRecord({ OrderCode: 'ORD-02', Region: 'emea', Revenue: 800 }, BaseFieldKeyEnum.Name);

    const pivot = base.createPivotView({
      name: 'Revenue Pivot',
      tableId: orders.getId(),
      config: {
        rowFieldIds: [regionFld.getId()],
        columnFieldIds: [],
        valueSpecs: [{ fieldId: revenueFld.getId(), aggregation: 'sum' }],
      },
    });

    const dash = base.createDashboard({ name: 'Ops Dashboard', id: 'ops-dash' });
    expect(dash.getId()).toBe('ops-dash');
    expect(dash.getName()).toBe('Ops Dashboard');
    expect(dash.setName('FY26 Ops Dashboard')).toBe(true);
    expect(dash.getName()).toBe('FY26 Ops Dashboard');

    // Permission ceiling
    const perm = dash.getPermission();
    expect(perm.canEdit()).toBe(true);
    await perm.setReadOnly();
    expect(perm.canEdit()).toBe(false);
    await perm.setEditable(true);
    expect(perm.canEdit()).toBe(true);

    // 1. addPivotChart (both positional & single-options overloads)
    const chartW1 = dash.addPivotChart(orders.getId(), pivot.getId(), {
      id: 'w-pivot-pos',
      layout: { column: 0, row: 0, columnSpan: 6, rowSpan: 4 },
      chart: { type: 'bar', title: 'By Region' },
    });
    expect(chartW1.id).toBe('w-pivot-pos');
    expect(chartW1.chart?.type).toBe('bar');

    const chartW2 = dash.addPivotChart({
      id: 'w-pivot-obj',
      tableId: orders.getId(),
      pivotViewId: pivot.getId(),
      layout: { column: 6, row: 0, columnSpan: 6, rowSpan: 4 },
    });
    expect(chartW2.id).toBe('w-pivot-obj');

    // 2. addTableFilter (both positional & single-options overloads)
    const filterW1 = dash.addTableFilter(orders.getId(), {
      id: 'w-filter-pos',
      layout: { column: 0, row: 4, columnSpan: 4, rowSpan: 2 },
      filter: {
        conjunction: BaseFilterConjunction.AND,
        conditions: [
          {
            fieldId: regionFld.getId(),
            operator: BaseFilterOperator.IS,
            operand: 'APAC',
          },
        ],
      },
    });
    expect(filterW1.id).toBe('w-filter-pos');

    const filterW2 = dash.addTableFilter({
      id: 'w-filter-obj',
      tableId: orders.getId(),
      filter: null,
      layout: { column: 4, row: 4, columnSpan: 4, rowSpan: 2 },
    });
    expect(filterW2.filter).toBeNull();

    // 3. addText & addImage
    const textW = dash.addText({
      id: 'w-text',
      text: 'Revenue grew 24% YoY.',
      appearance: { backgroundColor: '#F8FAFC', textColor: '#0F172A', alignment: 'left' },
      layout: { column: 0, row: 6, columnSpan: 4, rowSpan: 3 },
    });
    expect(textW.document?.body?.dataStream).toContain('Revenue grew 24% YoY.');

    const imgW = dash.addImage({
      id: 'w-img',
      source: 'https://example.com/chart.png',
      sourceType: 'URL',
      alt: 'Growth Banner',
      layout: { column: 4, row: 6, columnSpan: 4, rowSpan: 3 },
    });
    expect(imgW.displayMode).toBe('cover');

    // 4. addFormulaShape (both positional & single-options overloads)
    const fmlW1 = dash.addFormulaShape(orders.getId(), {
      id: 'w-fml-pos',
      shapeType: 'roundRect',
      shapeData: { formula: '=SUM(Orders[Revenue])' },
      layout: { column: 8, row: 6, columnSpan: 4, rowSpan: 3 },
    });
    expect(fmlW1.id).toBe('w-fml-pos');
    expect(dash.computeWidget('w-fml-pos')?.totalValue).toBe(1200); // filtered to APAC by w-filter-pos

    const fmlW2 = dash.addFormulaShape({
      id: 'w-fml-obj',
      tableId: orders.getId(),
      formula: '=COUNT(Orders[Revenue])',
      description: 'Order Count',
      layout: { column: 8, row: 9, columnSpan: 4, rowSpan: 2 },
    });
    expect(fmlW2.formulaExpression).toBe('=COUNT(Orders[Revenue])');

    // 5. upsertWidget returns boolean, updates existing or inserts at index
    expect(
      dash.upsertWidget(
        {
          id: 'w-upserted',
          type: BaseDashboardWidgetType.Text,
          markdownContent: 'Top pinned note',
          layout: { column: 0, row: 0, columnSpan: 12, rowSpan: 1 },
        },
        0
      )
    ).toBe(true);
    expect(dash.getWidgets()[0].id).toBe('w-upserted');
    expect(dash.getWidgetById('w-upserted')?.markdownContent).toBe('Top pinned note');

    // 6. getSnapshot returns { id, name, widgets: Record<string, ...>, widgetOrder: string[] }
    const snap = dash.getSnapshot();
    expect(snap.id).toBe('ops-dash');
    expect(snap.widgetOrder[0]).toBe('w-upserted');
    expect(snap.widgets['w-fml-pos'].type).toBe('formulaShape');

    // 7. moveWidget supports BOTH numeric index (widgetOrder) AND layout object
    expect(dash.moveWidget('w-fml-pos', 0)).toBe(true);
    expect(dash.getSnapshot().widgetOrder[0]).toBe('w-fml-pos');

    expect(
      dash.moveWidget('w-fml-pos', { column: 2, row: 10, columnSpan: 8, rowSpan: 4 })
    ).toBe(true);
    expect(dash.getWidgetById('w-fml-pos')?.layout).toEqual({
      column: 2,
      row: 10,
      columnSpan: 8,
      rowSpan: 4,
    });

    // 8. removeWidget & delete
    expect(dash.removeWidget('w-upserted')).toBe(true);
    expect(dash.getWidgetById('w-upserted')).toBeNull();

    expect(dash.delete()).toBe(true);
    expect(base.getDashboardById('ops-dash')).toBeNull();
    expect(() => dash.getSnapshot()).toThrow();

    univer.dispose();
  });

  it('supports all createPivotView overloads, all FBasePivotView 1.6.3 methods, sync + await calculate(), and table/field/record 1.6.3 options', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const base = univerAPI.createBase({
      id: 'v16304-pivot-and-table-options',
      name: 'Pivot Parity Base',
      tables: {},
      tableOrder: [],
    });

    const sales = base.insertTable('Sales', { primaryFieldName: 'Deal' });
    const marketFld = sales.addField('Market', BaseFieldType.SingleSelect, {
      fieldKey: BaseFieldKeyEnum.Name,
      config: {
        options: [
          { id: 'na', name: 'NA', color: '#2563EB' },
          { id: 'eu', name: 'EU', color: '#059669' },
        ],
      },
    });
    const amountFld = sales.addField('Amount', BaseFieldType.Number);

    // FBaseTable.addRecord with both 3-arg (values, fieldKey, record) and 2-arg options ({ fieldKey, record })
    const r1 = sales.addRecord(
      { Deal: 'Enterprise A', Market: 'na', Amount: 300 },
      BaseFieldKeyEnum.Name,
      { id: 'rec_custom_1', createdBy: 'user_1', orderKey: 'a0' }
    );
    expect(r1.getId()).toBe('rec_custom_1');
    expect(r1.getRecord().createdBy).toBe('user_1');

    const r2 = sales.addRecord(
      { Deal: 'Enterprise B', Market: 'eu', Amount: 700 },
      {
        fieldKey: BaseFieldKeyEnum.Name,
        record: { id: 'rec_custom_2', createdBy: 'user_2' },
      }
    );
    expect(r2.getId()).toBe('rec_custom_2');

    // createPivotView overload 1: ({ name, tableId })
    const pv1 = base.createPivotView({
      name: 'Pivot One',
      tableId: sales.getId(),
      id: 'pv-1',
    });
    expect(pv1).toBeInstanceOf(FBasePivotView);
    expect(pv1.getId()).toBe('pv-1');
    expect(pv1.getTableId()).toBe(sales.getId());
    expect(pv1.getName()).toBe('Pivot One');
    expect(pv1.setName('Pivot One Renamed')).toBe(true);
    expect(pv1.getName()).toBe('Pivot One Renamed');

    // createPivotView overload 2: ({ name, config: { tableId, displayMode } })
    const pv2 = base.createPivotView({
      name: 'Pivot Two',
      config: { tableId: sales.getId(), displayMode: 'chart' },
    });
    expect(pv2.getDisplayMode()).toBe('chart');
    expect(pv2.setDisplayMode('table')).toBe(true);
    expect(pv2.getDisplayMode()).toBe('table');

    // createPivotView overload 3: (name, config)
    const pv3 = base.createPivotView('Pivot Three', {
      tableId: sales.getId(),
      rowFieldIds: [marketFld.getId()],
      valueSpecs: [{ fieldId: amountFld.getId(), aggregation: 'sum' }],
      chart: { type: 'line', title: 'Market Trend' },
    });
    expect(pv3.getChartConfig().type).toBe('line');
    expect(pv3.setChartConfig({ type: 'bar', theme: 'univer1' })).toBe(true);
    expect(pv3.getChartConfig()).toMatchObject({ type: 'bar', theme: 'univer1' });

    // table.createPivotView overloads
    const pv4 = sales.createPivotView({
      name: 'Table Pivot Four',
      config: { displayMode: 'chart-and-table' },
    });
    const pt = pv4.getPivotTable();
    pt.addFieldWithSourceId(marketFld.getId(), 'Row');
    pt.addFieldWithSourceId(amountFld.getId(), 'Value', { aggregation: 'sum' });
    expect(pv4.updateConfig({ pivot: pt.toJSON() })).toBe(true);
    expect(pv4.setConfig({ showGrandTotals: true })).toBe(true);

    // Synchronous calculate() AND awaited calculate(filters)
    const syncCalc = pv4.calculate();
    expect(syncCalc.grandTotal.primaryValue).toBe(1000);
    expect(syncCalc.view.dataView.length).toBe(2);

    const awaitedCalc = await pv4.calculate([
      null,
      {
        conjunction: BaseFilterConjunction.AND,
        conditions: [
          {
            fieldId: marketFld.getId(),
            operator: BaseFilterOperator.IS,
            operand: 'EU',
          },
        ],
      },
    ]);
    expect(awaitedCalc.grandTotal.primaryValue).toBe(700);
    expect(awaitedCalc.view.dataView).toEqual([[700]]);

    // getPermission, getSnapshot, delete
    expect(pv4.getPermission().canEdit()).toBe(true);
    expect(pv4.getSnapshot().id).toBe(pv4.getId());
    expect(pv4.delete()).toBe(true);
    expect(() => pv4.getSnapshot()).toThrow();

    // duplicateTable options: includeRecords=false, regenerateViewIds=false
    const origViewIds = sales.getViews().map((v) => v.getId());
    const dupEmpty = base.duplicateTable(sales, {
      name: 'Sales Template',
      includeRecords: false,
      regenerateViewIds: false,
    });
    expect(dupEmpty.getName()).toBe('Sales Template');
    expect(dupEmpty.getRecords()).toHaveLength(0);
    expect(dupEmpty.getViews().map((v) => v.getId())).toEqual(origViewIds);

    univer.dispose();
  });
});
