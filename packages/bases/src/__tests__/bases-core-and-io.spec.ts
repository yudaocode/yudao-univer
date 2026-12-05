import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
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
import { describe, expect, it, vi } from 'vitest';
import {
  AddBaseDashboardWidgetCommand,
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  AddBaseTableCommand,
  AddBaseViewCommand,
  ALL_BASE_FIELD_TYPES,
  BatchInsertBaseRecordsCommand,
  type BaseUnitModel,
  type IBaseUnitData,
  computeBaseDashboardWidget,
  computeBaseGanttTasks,
  createDefaultBaseUnitData,
  createSampleCrmBaseData,
  createSampleProjectBaseData,
  DeleteBaseDashboardWidgetCommand,
  DeleteBaseFieldCommand,
  DeleteBaseRecordsCommand,
  DeleteBaseTableCommand,
  DeleteBaseViewCommand,
  evaluateBaseFormula,
  exportBaseTableToCsv,
  exportBaseToXlsxBytes,
  IBaseIoService,
  importCsvToBaseTable,
  importXlsxBytesToBase,
  queryBaseTableView,
  ReorderBaseFieldsCommand,
  ReplaceBaseSnapshotCommand,
  resolveBaseCellValue,
  SetActiveBaseTableCommand,
  SetActiveBaseViewCommand,
  SubmitBaseFormResponseCommand,
  UniverBasesPlugin,
  UpdateBaseDashboardWidgetCommand,
  UpdateBaseFieldCommand,
  UpdateBaseRecordCommand,
  UpdateBaseTableCommand,
  UpdateBaseViewCommand,
} from '../index';
import '../facade';

describe('@yudaocode/univer-bases relational model, 27 field types, query engine, commands, codecs & facade', () => {
  it('supports all 24+ field types including link, lookup, rollup, count, auto fields & formulas', () => {
    expect(ALL_BASE_FIELD_TYPES.length).toBeGreaterThanOrEqual(24);
    for (const requiredType of [
      'text',
      'url',
      'email',
      'phone',
      'number',
      'currency',
      'percent',
      'date',
      'duration',
      'singleSelect',
      'multiSelect',
      'checkbox',
      'rating',
      'person',
      'attachment',
      'barcode',
      'button',
      'autoNumber',
      'createdTime',
      'lastModifiedTime',
      'createdBy',
      'lastModifiedBy',
      'link',
      'lookup',
      'rollup',
      'count',
      'formula',
    ] as const) {
      expect(ALL_BASE_FIELD_TYPES).toContain(requiredType);
    }

    const unitData = createSampleProjectBaseData({ id: 'test-rd' });
    const projTable = unitData.tables.tbl_projects;
    const taskTable = unitData.tables.tbl_tasks;
    const proj1 = projTable.records.rec_proj_1;
    const task1 = taskTable.records.rec_task_1;
    const task2 = taskTable.records.rec_task_2;

    // Count & Rollup & Lookup on Project 1 (linked to rec_task_1 [32h], rec_task_2 [40h], rec_task_3 [12h] => 84h)
    expect(
      resolveBaseCellValue(unitData, 'tbl_projects', proj1, projTable.fields.fld_proj_task_count)
    ).toBe(3);
    expect(
      resolveBaseCellValue(unitData, 'tbl_projects', proj1, projTable.fields.fld_proj_total_hours)
    ).toBe(84);
    expect(
      resolveBaseCellValue(unitData, 'tbl_projects', proj1, projTable.fields.fld_proj_unit_budget)
    ).toBeCloseTo(480000 / 84, 2);

    const lookupStatuses = resolveBaseCellValue(
      unitData,
      'tbl_projects',
      proj1,
      projTable.fields.fld_proj_task_modules
    );
    expect(lookupStatuses).toEqual(['已完成', '进行中', '代码评审']);

    // Formula fields on Task 1 & Task 2
    expect(
      resolveBaseCellValue(unitData, 'tbl_tasks', task1, taskTable.fields.fld_task_cost)
    ).toBe(32 * 450);
    expect(
      resolveBaseCellValue(unitData, 'tbl_tasks', task1, taskTable.fields.fld_task_eval)
    ).toBe('达标');
    expect(
      resolveBaseCellValue(unitData, 'tbl_tasks', task2, taskTable.fields.fld_task_eval)
    ).toBe('进行中');

    // Rich built-in formula functions
    expect(
      evaluateBaseFormula('CONCAT(UPPER("univer"), "-", LOWER("BASES"))', task1, taskTable, unitData)
    ).toBe('UNIVER-bases');
    expect(
      evaluateBaseFormula('IF(AND({预估工时} >= 30, OR({复杂度星级} = 5, FALSE)), ROUND(19.876, 1), 0)', task1, taskTable, unitData)
    ).toBe(19.9);
    expect(
      evaluateBaseFormula('SUM(10, 20, {预估工时}) + LEN("研发")', task1, taskTable, unitData)
    ).toBe(64);
    expect(
      String(evaluateBaseFormula('TODAY()', task1, taskTable, unitData))
    ).toMatch(/^\d{4}-\d{2}-\d{2}$/);
    expect(
      evaluateBaseFormula('DAYS({截止日期}, {开始日期})', task1, taskTable, unitData)
    ).toBe(6);
  });

  it('evaluates rollup functions (avg, min, max, countValues, values) and CRM preset cleanly', () => {
    const crm = createSampleCrmBaseData();
    const accTable = crm.tables.tbl_accounts;
    const acc1 = accTable.records.rec_acc_1;

    expect(
      resolveBaseCellValue(crm, 'tbl_accounts', acc1, accTable.fields.fld_acc_deal_count)
    ).toBe(2);
    expect(
      resolveBaseCellValue(crm, 'tbl_accounts', acc1, accTable.fields.fld_acc_total_amount)
    ).toBe(1880000);

    // Test avg, min, max, countValues, values
    const baseRollup = accTable.fields.fld_acc_total_amount;
    expect(
      resolveBaseCellValue(crm, 'tbl_accounts', acc1, {
        ...baseRollup,
        config: { ...baseRollup.config, rollupFunction: 'avg' },
      })
    ).toBe(940000);
    expect(
      resolveBaseCellValue(crm, 'tbl_accounts', acc1, {
        ...baseRollup,
        config: { ...baseRollup.config, rollupFunction: 'min' },
      })
    ).toBe(680000);
    expect(
      resolveBaseCellValue(crm, 'tbl_accounts', acc1, {
        ...baseRollup,
        config: { ...baseRollup.config, rollupFunction: 'max' },
      })
    ).toBe(1200000);
    expect(
      resolveBaseCellValue(crm, 'tbl_accounts', acc1, {
        ...baseRollup,
        config: { ...baseRollup.config, rollupFunction: 'countValues' },
      })
    ).toBe(2);
    expect(
      String(
        resolveBaseCellValue(crm, 'tbl_accounts', acc1, {
          ...baseRollup,
          config: {
            ...baseRollup.config,
            lookupFieldId: 'fld_deal_stage',
            rollupFunction: 'values',
          },
        })
      )
    ).toContain('赢单签约');
  });

  it('executes queryBaseTableView filter, sort, multi-level group, rowColor, summaries, Gantt & Dashboard aggregations', () => {
    const unitData = createSampleProjectBaseData();

    // Filter + Sort + Group + RowColor
    const res = queryBaseTableView(unitData, 'tbl_tasks', 'vw_task_grid', {
      filterConjunction: 'and',
      filters: [
        { id: 'f1', fieldId: 'fld_task_hours', operator: 'gte', value: 24 },
        { id: 'f2', fieldId: 'fld_task_title', operator: 'notContains', value: '不存在词条' },
      ],
      sorts: [{ id: 's1', fieldId: 'fld_task_hours', direction: 'desc' }],
      groups: [{ fieldId: 'fld_task_status', direction: 'asc' }],
      colorRules: [
        {
          id: 'c1',
          fieldId: 'fld_task_hours',
          operator: 'gt',
          value: 35,
          color: '#fef2f2',
        },
      ],
    });

    expect(res.filteredRecordCount).toBe(4);
    expect(res.rows.map((r) => r.recordId)).toEqual([
      'rec_task_2',
      'rec_task_1',
      'rec_task_4',
      'rec_task_5',
    ]);
    expect(res.rowColors.rec_task_2).toBe('#fef2f2');
    expect(res.groups.length).toBe(2);
    expect(res.summaryByField.fld_task_hours).toBe(40 + 32 + 28 + 24);

    // Search query
    const searched = queryBaseTableView(unitData, 'tbl_tasks', 'vw_task_grid', {
      searchQuery: '编解码器',
    });
    expect(searched.rows.map((r) => r.recordId)).toEqual(['rec_task_5']);

    // Gantt layout & milestone + dependency edges
    const gantt = computeBaseGanttTasks(unitData, 'tbl_tasks', 'vw_task_gantt');
    expect(gantt.tasks.length).toBe(5);
    const milestoneTask = gantt.tasks.find((t) => t.recordId === 'rec_task_3');
    expect(milestoneTask?.isMilestone).toBe(true);
    expect(gantt.dependencies.length).toBeGreaterThanOrEqual(3);
    expect(
      gantt.dependencies.some(
        (d) => d.fromRecordId === 'rec_task_1' && d.toRecordId === 'rec_task_2'
      )
    ).toBe(true);

    // Dashboard widgets (KPI, Bar, Doughnut, Line, Pie)
    for (const widget of unitData.dashboards![0].widgets) {
      const wRes = computeBaseDashboardWidget(unitData, widget);
      expect(wRes.recordCount).toBeGreaterThan(0);
      expect(wRes.series.length).toBeGreaterThan(0);
    }
  });

  it('maintains bidirectional link sync, lastModifiedTime, form validation, and full Undo/Redo across commands', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin);

    const injector = univer.__getInjector();
    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);

    const model = instanceService.createUnit<Partial<IBaseUnitData>, BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE,
      createSampleProjectBaseData({ id: 'cmd-unit' })
    );

    // 1. Update bidirectional link: move rec_task_2 from rec_proj_1 to rec_proj_2
    const prevModified = model.getTable('tbl_tasks')!.records.rec_task_2.lastModifiedTime;
    expect(
      commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        recordId: 'rec_task_2',
        cells: { fld_task_project: ['rec_proj_2'] },
      })
    ).toBe(true);

    expect(model.getTable('tbl_tasks')!.records.rec_task_2.lastModifiedTime).not.toBe(
      prevModified
    );
    expect(model.getTable('tbl_projects')!.records.rec_proj_1.cells.fld_proj_tasks).not.toContain(
      'rec_task_2'
    );
    expect(model.getTable('tbl_projects')!.records.rec_proj_2.cells.fld_proj_tasks).toContain(
      'rec_task_2'
    );

    // Undo restores bidirectional links on BOTH tables!
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(model.getTable('tbl_projects')!.records.rec_proj_1.cells.fld_proj_tasks).toContain(
      'rec_task_2'
    );
    expect(model.getTable('tbl_projects')!.records.rec_proj_2.cells.fld_proj_tasks).not.toContain(
      'rec_task_2'
    );

    // Redo re-applies bidirectional link move!
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(model.getTable('tbl_projects')!.records.rec_proj_2.cells.fld_proj_tasks).toContain(
      'rec_task_2'
    );

    // 2. AddBaseFieldCommand with bidirectional link creation, Reorder, Update, Delete
    let createdFieldId = '';
    expect(
      commandService.syncExecuteCommand(AddBaseFieldCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        name: '协办关联项目',
        type: 'link',
        config: { linkedTableId: 'tbl_projects' },
        createSymmetric: true,
        symmetricFieldName: '协办冲刺项',
        onCreated: (fid: string) => {
          createdFieldId = fid;
        },
      })
    ).toBe(true);
    const createdField = model.getTable('tbl_tasks')!.fields[createdFieldId];
    expect(createdField.config?.symmetricFieldId).toBeTruthy();
    const symId = createdField.config!.symmetricFieldId!;
    expect(model.getTable('tbl_projects')!.fields[symId]?.name).toBe('协办冲刺项');

    expect(
      commandService.syncExecuteCommand(UpdateBaseFieldCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        fieldId: createdFieldId,
        patch: { name: '协办项目(已更名)' },
      })
    ).toBe(true);
    expect(model.getTable('tbl_tasks')!.fields[createdFieldId].name).toBe('协办项目(已更名)');

    const reversedOrder = [...model.getTable('tbl_tasks')!.fieldOrder].reverse();
    expect(
      commandService.syncExecuteCommand(ReorderBaseFieldsCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        fieldOrder: reversedOrder,
      })
    ).toBe(true);
    expect(model.getTable('tbl_tasks')!.fieldOrder[0]).toBe(reversedOrder[0]);

    expect(
      commandService.syncExecuteCommand(DeleteBaseFieldCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        fieldId: createdFieldId,
      })
    ).toBe(true);
    expect(model.getTable('tbl_tasks')!.fields[createdFieldId]).toBeUndefined();

    // 3. SubmitBaseFormResponseCommand enforces required fields
    expect(
      commandService.syncExecuteCommand(SubmitBaseFormResponseCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_form',
        values: { fld_task_title: '' }, // missing required title/status/endDate
      })
    ).toBe(false);

    let formRecId = '';
    expect(
      commandService.syncExecuteCommand(SubmitBaseFormResponseCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_form',
        values: {
          fld_task_title: '表单提报自动化任务',
          fld_task_status: '待排期',
          fld_task_end: '2026-03-30',
        },
        onSubmitted: (rid: string) => {
          formRecId = rid;
        },
      })
    ).toBe(true);
    expect(model.getTable('tbl_tasks')!.records[formRecId]).toBeDefined();

    // 4. BatchInsert & DeleteBaseRecordsCommand cleans dangling cross-table links
    expect(
      commandService.syncExecuteCommand(BatchInsertBaseRecordsCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        records: [
          { cells: { fld_task_title: '批量任务A', fld_task_project: ['rec_proj_1'] } },
          { cells: { fld_task_title: '批量任务B', fld_task_project: ['rec_proj_1'] } },
        ],
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(DeleteBaseRecordsCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        recordIds: ['rec_task_1'],
      })
    ).toBe(true);
    expect(model.getTable('tbl_projects')!.records.rec_proj_1.cells.fld_proj_tasks).not.toContain(
      'rec_task_1'
    );

    // 5. Table, View, Dashboard Widget, and ReplaceSnapshot commands
    let newTblId = '';
    expect(
      commandService.syncExecuteCommand(AddBaseTableCommand.id, {
        unitId: 'cmd-unit',
        name: '发布变更记录',
        onCreated: (tid: string) => {
          newTblId = tid;
        },
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(UpdateBaseTableCommand.id, {
        unitId: 'cmd-unit',
        tableId: newTblId,
        patch: { name: '发布变更台账' },
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(SetActiveBaseTableCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(DeleteBaseTableCommand.id, {
        unitId: 'cmd-unit',
        tableId: newTblId,
      })
    ).toBe(true);

    let newViewId = '';
    expect(
      commandService.syncExecuteCommand(AddBaseViewCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        name: '二级看板',
        type: 'kanban',
        onCreated: (vid: string) => {
          newViewId = vid;
        },
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        viewId: newViewId,
        patch: { name: '敏捷二级看板' },
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_grid',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(DeleteBaseViewCommand.id, {
        unitId: 'cmd-unit',
        tableId: 'tbl_tasks',
        viewId: newViewId,
      })
    ).toBe(true);

    let newWidgetId = '';
    expect(
      commandService.syncExecuteCommand(AddBaseDashboardWidgetCommand.id, {
        unitId: 'cmd-unit',
        widget: {
          title: '任务总数指标',
          type: 'kpi',
          tableId: 'tbl_tasks',
          aggregation: 'count',
        },
        onCreated: (wid: string) => {
          newWidgetId = wid;
        },
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(UpdateBaseDashboardWidgetCommand.id, {
        unitId: 'cmd-unit',
        widgetId: newWidgetId,
        patch: { title: '总任务数 KPI' },
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(DeleteBaseDashboardWidgetCommand.id, {
        unitId: 'cmd-unit',
        widgetId: newWidgetId,
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(ReplaceBaseSnapshotCommand.id, {
        unitId: 'cmd-unit',
        snapshot: createDefaultBaseUnitData({ id: 'cmd-unit', name: '重置快照' }),
      })
    ).toBe(true);
    expect(model.getName()).toBe('重置快照');

    univer.dispose();
  });

  it('round-trips multi-table OpenXML .xlsx and RFC-4180 .csv/.tsv with field type inference & BaseIoService', async () => {
    const original = createSampleProjectBaseData({ id: 'io-base', name: '进出口验证库' });

    // 1. Multi-sheet .xlsx round-trip
    const xlsxBytes = exportBaseToXlsxBytes(original);
    expect(xlsxBytes[0]).toBe(0x50); // 'P'
    expect(xlsxBytes[1]).toBe(0x4b); // 'K'
    expect(xlsxBytes.byteLength).toBeGreaterThan(1500);

    const reimported = importXlsxBytesToBase(xlsxBytes, { id: 're-xlsx', name: 'XLSX导入库' });
    expect(reimported.tableOrder.length).toBe(2);
    const reProj = reimported.tables[reimported.tableOrder[0]];
    const reTask = reimported.tables[reimported.tableOrder[1]];
    expect(reProj.name).toBe('研发项目与里程碑管理');
    expect(reTask.name).toBe('冲刺任务明细');
    expect(reTask.recordOrder.length).toBe(5);

    // Verify automatic field type inference on imported columns
    const inferredTypes = Object.values(reTask.fields).map((f) => f.type);
    expect(inferredTypes).toContain('number');
    expect(inferredTypes).toContain('date');
    expect(inferredTypes).toContain('checkbox');
    expect(inferredTypes).toContain('email');
    expect(inferredTypes).toContain('singleSelect');

    // 2. RFC-4180 CSV round-trip with embedded commas, quotes, and newlines
    const trickyCsv = [
      '客户名称,合同金额,是否签约,联系邮箱,交付日期,官网地址,行业分类',
      '"远航银行, 总行部","128000",true,contact@bank.example.com,2026-04-01,https://bank.example.com,金融',
      '"华曜 ""智慧"" 制造",96000,false,ops@mfg.example.com,2026-04-15,https://mfg.example.com,制造',
      '"星河云科技\n华东区",152000,true,cloud@star.example.com,2026-05-01,https://star.example.com,金融',
    ].join('\r\n');

    const csvTbl = importCsvToBaseTable(trickyCsv, { tableName: 'CSV测试表' });
    expect(csvTbl.recordOrder.length).toBe(3);
    const fieldByName = Object.fromEntries(Object.values(csvTbl.fields).map((f) => [f.name, f]));
    expect(fieldByName['合同金额'].type).toBe('number');
    expect(fieldByName['是否签约'].type).toBe('checkbox');
    expect(fieldByName['联系邮箱'].type).toBe('email');
    expect(fieldByName['交付日期'].type).toBe('date');
    expect(fieldByName['官网地址'].type).toBe('url');
    expect(fieldByName['行业分类'].type).toBe('singleSelect');

    const csvUnit = createDefaultBaseUnitData({
      tables: { [csvTbl.id]: csvTbl },
      tableOrder: [csvTbl.id],
    });
    const reExportedCsv = exportBaseTableToCsv(csvUnit, csvTbl.id);
    expect(reExportedCsv).toContain('"远航银行, 总行部"');
    expect(reExportedCsv).toContain('""智慧""');

    // 3. BaseIoService & pluggable IBaseIoAdapter
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin);
    const ioService = univer.__getInjector().get(IBaseIoService);
    const onSaveSpy = vi.fn();
    ioService.setAdapter({ name: 'custom-host-adapter', onSave: onSaveSpy });
    await ioService.saveBase(original);
    expect(onSaveSpy).toHaveBeenCalledTimes(1);
    univer.dispose();
  });

  it('exposes complete FUniver & FBase Facade API and maintains clean bundle externals', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const base = univerAPI.createBase(createSampleProjectBaseData({ id: 'facade-base', name: 'Facade协同库' }));
    expect(base.getId()).toBe('facade-base');
    expect(base.getName()).toBe('Facade协同库');
    expect(univerAPI.getActiveBase()?.getId()).toBe('facade-base');
    expect(univerAPI.getBase('facade-base')?.getName()).toBe('Facade协同库');
    expect(base.getTables().length).toBe(2);

    const addedRecId = base.addRecord(
      { fld_task_title: 'Facade新增任务', fld_task_hours: 16, fld_task_rate: 500 },
      { tableId: 'tbl_tasks' }
    );
    expect(addedRecId).toBeTruthy();
    expect(base.queryView('tbl_tasks').totalRecordCount).toBe(6);

    expect(base.updateRecord(addedRecId!, { fld_task_status: '已完成' }, 'tbl_tasks')).toBe(true);
    expect(base.undo()).toBe(true);
    expect(base.redo()).toBe(true);
    expect(base.deleteRecords([addedRecId!], 'tbl_tasks')).toBe(true);
    expect(base.queryView('tbl_tasks').totalRecordCount).toBe(5);

    const submittedId = base.submitForm(
      {
        fld_task_title: 'Facade表单提交项',
        fld_task_status: '进行中',
        fld_task_end: '2026-04-02',
      },
      { tableId: 'tbl_tasks', viewId: 'vw_task_form' }
    );
    expect(submittedId).toBeTruthy();

    const bytes = univerAPI.exportBaseXlsx('facade-base');
    const clonedBase = univerAPI.importBaseXlsx(bytes, { id: 'facade-imported', name: '重导库' });
    expect(clonedBase.getTables().length).toBe(2);
    expect(clonedBase.exportCsv().length).toBeGreaterThan(50);

    // Bundle hygiene check if built artifacts exist
    const facadeCjsPath = resolve(__dirname, '../../lib/cjs/facade/index.js');
    if (existsSync(facadeCjsPath)) {
      const facadeCode = readFileSync(facadeCjsPath, 'utf8');
      expect(facadeCode).not.toContain('createIdentifier(');
      expect(facadeCode).not.toContain('require("fs")');
      expect(facadeCode).not.toContain('require("crypto")');
    }

    univer.dispose();
  });
});
