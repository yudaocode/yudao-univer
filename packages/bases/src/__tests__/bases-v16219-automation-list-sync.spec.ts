import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { describe, expect, it, vi } from 'vitest';
import {
  AddBaseRecordCommand,
  AddBaseViewCommand,
  applyBaseRowReadScope,
  type BaseUnitModel,
  computeBaseHierarchicalList,
  createDefaultBaseUnitData,
  createSampleProjectBaseData,
  DeleteBaseAutomationRuleCommand,
  executeBaseAutomations,
  type IBaseAutomationRunLog,
  IBaseAutomationService,
  type IBaseUnitData,
  isFormFieldRequired,
  isFormFieldVisible,
  MAX_AUTOMATION_RECURSION_DEPTH,
  mergeMultipleSourcesIntoBaseTable,
  queryBaseTableView,
  resolveBaseDetailLayout,
  SaveBaseAutomationRuleCommand,
  SubmitBaseFormResponseCommand,
  syncBaseTables,
  syncOneWayBaseTable,
  syncTwoWayBaseTables,
  ToggleBaseAutomationRuleCommand,
  TriggerBaseAutomationCommand,
  UniverBasesPlugin,
  UpdateBaseDetailLayoutCommand,
  UpdateBaseRecordCommand,
  UpdateBaseViewCommand,
} from '../index';

describe('@yudaocode/univer-bases v1.6.219 — multi-step automation, hierarchical list view, conditional forms, detail layout, ACL & cross-base sync', () => {
  it('executes multi-step automations (recordCreated / fieldChanged -> ifElse -> updateRecord + createLinkedRecord + loopRecords + httpWebhook) with Undo/Redo', async () => {
    const webhookSpy = vi.fn().mockReturnValue({ status: 200, data: { received: true } });
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin, { webhookExecutor: webhookSpy });

    const injector = univer.__getInjector();
    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);

    const model = instanceService.createUnit<Partial<IBaseUnitData>, BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE,
      createSampleProjectBaseData({ id: 'auto-unit-1' })
    );

    // 1. Register a multi-step rule on tbl_tasks when recordCreated
    let createdRuleId = '';
    expect(
      commandService.syncExecuteCommand(SaveBaseAutomationRuleCommand.id, {
        unitId: 'auto-unit-1',
        rule: {
          name: '高工时任务自动立项与Webhook推送',
          tableId: 'tbl_tasks',
          enabled: true,
          trigger: 'recordCreated',
          conditions: [
            { id: 'c_hours', fieldId: 'fld_task_hours', operator: 'gte', value: 10 },
          ],
          steps: [
            {
              id: 's_ifelse',
              type: 'ifElse',
              conditions: [
                { id: 'c_high', fieldId: 'fld_task_hours', operator: 'gte', value: 30 },
              ],
              thenSteps: [
                {
                  id: 's_upd_high',
                  type: 'updateRecord',
                  fieldUpdates: {
                    fld_task_barcode: '=CONCAT("HIGH-", {任务标题})',
                    fld_task_rating: 5,
                  },
                },
                {
                  id: 's_create_proj',
                  type: 'createLinkedRecord',
                  targetTableId: 'tbl_projects',
                  linkBackFieldId: 'fld_task_project',
                  recordCells: {
                    fld_proj_name: '[自动衍生项目] {任务标题}',
                    fld_proj_stage: '研发推进',
                    fld_proj_budget: '={预估工时} * 2000',
                  },
                },
              ],
              elseSteps: [
                {
                  id: 's_upd_std',
                  type: 'updateRecord',
                  fieldUpdates: {
                    fld_task_barcode: 'STD-{任务标题}',
                    fld_task_rating: 3,
                  },
                },
              ],
            },
            {
              id: 's_webhook',
              type: 'httpWebhook',
              webhookMethod: 'POST',
              webhookUrl: 'https://hooks.example.com/tasks/{recordId}',
              webhookHeaders: { 'X-Task-Status': '{任务状态}' },
              webhookBodyTemplate: {
                title: '{任务标题}',
                hours: '{预估工时}',
              },
            },
          ],
        },
        onSaved: (rid: string) => {
          createdRuleId = rid;
        },
      })
    ).toBe(true);
    expect(createdRuleId).toBeTruthy();

    // 2. Add a high-effort task (40h >= 30 -> hits Then branch + createLinkedRecord + httpWebhook!)
    const prevProjCount = model.getTable('tbl_projects')!.recordOrder.length;
    let newTaskId = '';
    expect(
      commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
        unitId: 'auto-unit-1',
        tableId: 'tbl_tasks',
        cells: {
          fld_task_title: '分布式同步内核攻坚',
          fld_task_status: '进行中',
          fld_task_hours: 40,
        },
        onCreated: (rid: string) => {
          newTaskId = rid;
        },
      })
    ).toBe(true);

    const createdTask = model.getTable('tbl_tasks')!.records[newTaskId];
    expect(createdTask.cells.fld_task_barcode).toBe('HIGH-分布式同步内核攻坚');
    expect(createdTask.cells.fld_task_rating).toBe(5);

    // Verify linked project record was automatically created AND bidirectionally linked!
    const projTblAfter = model.getTable('tbl_projects')!;
    expect(projTblAfter.recordOrder.length).toBe(prevProjCount + 1);
    const linkedProjIds = createdTask.cells.fld_task_project as string[];
    expect(linkedProjIds.length).toBe(1);
    const autoProj = projTblAfter.records[linkedProjIds[0]];
    expect(autoProj.cells.fld_proj_name).toBe('[自动衍生项目] 分布式同步内核攻坚');
    expect(autoProj.cells.fld_proj_budget).toBe(80000);
    expect(autoProj.cells.fld_proj_tasks).toContain(newTaskId);

    // Verify webhookExecutor received interpolated URL, headers, and payload
    expect(webhookSpy).toHaveBeenCalledTimes(1);
    expect(webhookSpy.mock.calls[0][0]).toEqual({
      url: `https://hooks.example.com/tasks/${newTaskId}`,
      method: 'POST',
      headers: { 'X-Task-Status': '进行中' },
      body: { title: '分布式同步内核攻坚', hours: '40.0' },
    });

    // Verify automationLogs recorded success
    const logs = model.getAutomationLogs();
    expect(logs.some((l) => l.ruleId === createdRuleId && l.status === 'success')).toBe(true);

    // 3. Test atomic Undo & Redo across record creation + automation mutations!
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(model.getTable('tbl_tasks')!.records[newTaskId]).toBeUndefined();
    expect(model.getTable('tbl_projects')!.recordOrder.length).toBe(prevProjCount);

    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(model.getTable('tbl_tasks')!.records[newTaskId]?.cells.fld_task_rating).toBe(5);
    expect(model.getTable('tbl_projects')!.recordOrder.length).toBe(prevProjCount + 1);

    // 4. Add a standard-effort task (16h -> hits Else branch!)
    let stdTaskId = '';
    expect(
      commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
        unitId: 'auto-unit-1',
        tableId: 'tbl_tasks',
        cells: {
          fld_task_title: '常规文档巡检',
          fld_task_status: '待排期',
          fld_task_hours: 16,
        },
        onCreated: (rid: string) => {
          stdTaskId = rid;
        },
      })
    ).toBe(true);
    expect(model.getTable('tbl_tasks')!.records[stdTaskId].cells.fld_task_barcode).toBe(
      'STD-常规文档巡检'
    );
    expect(model.getTable('tbl_tasks')!.records[stdTaskId].cells.fld_task_rating).toBe(3);

    // 5. Add a 4h task (< 10h condition -> skipped!)
    expect(
      commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
        unitId: 'auto-unit-1',
        tableId: 'tbl_tasks',
        cells: {
          fld_task_title: '微调文案',
          fld_task_hours: 4,
        },
      })
    ).toBe(true);
    expect(
      model.getAutomationLogs().some((l) => l.ruleId === createdRuleId && l.status === 'skipped')
    ).toBe(true);

    // 6. Test fieldChanged + loopRecords + Toggle / Trigger / Delete commands + offline webhook queue
    injector.get(IBaseAutomationService).setWebhookExecutor(undefined);
    let fieldRuleId = '';
    expect(
      commandService.syncExecuteCommand(SaveBaseAutomationRuleCommand.id, {
        unitId: 'auto-unit-1',
        rule: {
          name: '项目上线批量勾选任务验收并入队Webhook',
          tableId: 'tbl_projects',
          enabled: true,
          trigger: 'fieldChanged',
          triggerFieldIds: ['fld_proj_stage'],
          conditions: [
            { id: 'c_live', fieldId: 'fld_proj_stage', operator: 'is', value: '已上线' },
          ],
          steps: [
            {
              id: 's_loop',
              type: 'loopRecords',
              loopTableId: 'tbl_tasks',
              loopConditions: [
                { id: 'lc_done', fieldId: 'fld_task_status', operator: 'is', value: '已完成' },
              ],
              loopSteps: [
                {
                  id: 'ls_verify',
                  type: 'updateRecord',
                  fieldUpdates: { fld_task_verified: true },
                },
              ],
            },
            {
              id: 's_offline_wh',
              type: 'httpWebhook',
              webhookUrl: 'https://offline.local/release',
              webhookMethod: 'POST',
            },
          ],
        },
        onSaved: (rid: string) => {
          fieldRuleId = rid;
        },
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
        unitId: 'auto-unit-1',
        tableId: 'tbl_projects',
        recordId: 'rec_proj_1',
        cells: { fld_proj_stage: '已上线' },
      })
    ).toBe(true);
    expect(model.getSnapshot().queuedWebhooks?.length).toBeGreaterThanOrEqual(1);
    expect(model.getSnapshot().queuedWebhooks?.[0].url).toBe('https://offline.local/release');

    // Toggle off & manual TriggerBaseAutomationCommand
    expect(
      commandService.syncExecuteCommand(ToggleBaseAutomationRuleCommand.id, {
        unitId: 'auto-unit-1',
        ruleId: fieldRuleId,
        enabled: false,
      })
    ).toBe(true);
    expect(model.getAutomations().find((r) => r.id === fieldRuleId)?.enabled).toBe(false);

    let manualLogsCount = 0;
    expect(
      commandService.syncExecuteCommand(TriggerBaseAutomationCommand.id, {
        unitId: 'auto-unit-1',
        ruleId: fieldRuleId,
        recordId: 'rec_proj_1',
        onExecuted: (l: IBaseAutomationRunLog[]) => {
          manualLogsCount = l.length;
        },
      })
    ).toBe(true);
    expect(manualLogsCount).toBe(1);

    expect(
      commandService.syncExecuteCommand(DeleteBaseAutomationRuleCommand.id, {
        unitId: 'auto-unit-1',
        ruleId: fieldRuleId,
      })
    ).toBe(true);
    expect(model.getAutomations().some((r) => r.id === fieldRuleId)).toBe(false);

    // Async executeBaseAutomations engine test with async webhookExecutor
    const asyncWebhook = vi.fn().mockResolvedValue({ status: 201 });
    const asyncRes = await executeBaseAutomations(
      model.getSnapshot(),
      {
        trigger: 'manual',
        ruleId: createdRuleId,
        tableId: 'tbl_tasks',
        recordId: newTaskId,
      },
      { webhookExecutor: asyncWebhook }
    );
    expect(asyncWebhook).toHaveBeenCalledTimes(1);
    expect(asyncRes.logs[0].status).toBe('success');

    univer.dispose();
  });

  it('enforces max-depth recursion guard (depth <= 3) on self-triggering automations', async () => {
    const base = createSampleProjectBaseData({ id: 'recursion-guard-base' });
    base.automations = [
      {
        id: 'rule_self_loop',
        name: '自触发递增工时测试',
        tableId: 'tbl_tasks',
        enabled: true,
        trigger: 'recordUpdated',
        steps: [
          {
            id: 'step_inc',
            type: 'updateRecord',
            fieldUpdates: {
              fld_task_hours: '={预估工时} + 1',
            },
          },
        ],
      },
    ];

    const startHours = Number(base.tables.tbl_tasks.records.rec_task_1.cells.fld_task_hours);
    const result = await executeBaseAutomations(base, {
      trigger: 'recordUpdated',
      tableId: 'tbl_tasks',
      recordId: 'rec_task_1',
      changedFieldIds: ['fld_task_hours'],
    });

    const finalHours = Number(
      result.unitData.tables.tbl_tasks.records.rec_task_1.cells.fld_task_hours
    );
    expect(finalHours).toBe(startHours + MAX_AUTOMATION_RECURSION_DEPTH);
    const successLogs = result.logs.filter((l) => l.status === 'success');
    const skippedGuardLogs = result.logs.filter((l) => l.status === 'skipped');
    expect(successLogs.length).toBe(MAX_AUTOMATION_RECURSION_DEPTH);
    expect(skippedGuardLogs.length).toBe(1);
    expect(skippedGuardLogs[0].summary).toContain('递归深度超过上限');
  });

  it('builds nested hierarchical list trees via computeBaseHierarchicalList with cycle protection', () => {
    const unitData = createSampleProjectBaseData({ id: 'tree-base' });
    // Default tbl_tasks links: rec_task_2 -> [rec_task_1], rec_task_3 -> [rec_task_2], rec_task_4 -> [rec_task_1]
    const tree = computeBaseHierarchicalList(unitData, 'tbl_tasks', 'vw_task_list');
    expect(tree.parentField?.id).toBe('fld_task_deps');
    expect(tree.totalNodeCount).toBe(5);
    expect(tree.maxDepth).toBe(2);
    expect(tree.roots.map((r) => r.recordId)).toEqual(['rec_task_1', 'rec_task_5']);

    const root1 = tree.roots[0];
    expect(root1.descendantCount).toBe(3); // task_2, task_3, task_4
    expect(root1.children.map((c) => c.recordId)).toEqual(['rec_task_2', 'rec_task_4']);
    expect(root1.children[0].children[0].recordId).toBe('rec_task_3');
    expect(root1.children[0].children[0].depth).toBe(2);

    // Collapsed node hides descendants from flattenedVisibleNodes
    const collapsedTree = computeBaseHierarchicalList(unitData, 'tbl_tasks', 'vw_task_list', {
      collapsedRecordIds: ['rec_task_1'],
    });
    expect(collapsedTree.flattenedVisibleNodes.map((n) => n.recordId)).toEqual([
      'rec_task_1',
      'rec_task_5',
    ]);

    // Cycle protection: introduce 3-node cycle rec_task_1 -> rec_task_3 -> rec_task_2 -> rec_task_1 AND self-cycle on rec_task_5
    unitData.tables.tbl_tasks.records.rec_task_1.cells.fld_task_deps = ['rec_task_3'];
    unitData.tables.tbl_tasks.records.rec_task_5.cells.fld_task_deps = ['rec_task_5'];

    const cyclicTree = computeBaseHierarchicalList(unitData, 'tbl_tasks', 'vw_task_list');
    expect(cyclicTree.totalNodeCount).toBe(5);
    expect(cyclicTree.flattenedVisibleNodes.length).toBe(5);
    expect(cyclicTree.flattenedVisibleNodes.some((n) => n.cycleDetected)).toBe(true);
  });

  it('evaluates conditional Form field visibility & conditionalRequired and supports 2-column sectioned Record Detail layout', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin);
    const injector = univer.__getInjector();
    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);

    const model = instanceService.createUnit<Partial<IBaseUnitData>, BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE,
      createSampleProjectBaseData({ id: 'form-detail-unit' })
    );

    // Configure conditional visibility on vw_task_form: fld_task_email visible & required ONLY when fld_task_status === '代码评审'
    expect(
      commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
        unitId: 'form-detail-unit',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_form',
        patch: {
          formConfig: {
            title: '条件联动提报单',
            fields: [
              { fieldId: 'fld_task_title', visible: true, required: true },
              { fieldId: 'fld_task_status', visible: true, required: true },
              {
                fieldId: 'fld_task_email',
                visible: true,
                required: false,
                conditionalRequired: true,
                visibleWhen: [
                  {
                    id: 'vw_cond_1',
                    fieldId: 'fld_task_status',
                    operator: 'is',
                    value: '代码评审',
                  },
                ],
              },
            ],
          },
        },
      })
    ).toBe(true);

    const snap = model.getSnapshot();
    const tbl = snap.tables.tbl_tasks;
    const formConfig = tbl.views.vw_task_form.formConfig!;
    const emailItem = formConfig.fields[2];

    // When status is '待排期', email field is hidden and NOT required
    expect(
      isFormFieldVisible(emailItem, { fld_task_status: '待排期' }, tbl, snap, formConfig)
    ).toBe(false);
    expect(
      isFormFieldRequired(emailItem, { fld_task_status: '待排期' }, tbl, snap, formConfig)
    ).toBe(false);

    // Submitting without email succeeds when status is '待排期'
    expect(
      commandService.syncExecuteCommand(SubmitBaseFormResponseCommand.id, {
        unitId: 'form-detail-unit',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_form',
        values: {
          fld_task_title: '无需评审人邮箱的常规任务',
          fld_task_status: '待排期',
        },
      })
    ).toBe(true);

    // When status is '代码评审', email field becomes visible AND conditionally required!
    expect(
      isFormFieldVisible(emailItem, { fld_task_status: '代码评审' }, tbl, snap, formConfig)
    ).toBe(true);
    expect(
      isFormFieldRequired(emailItem, { fld_task_status: '代码评审' }, tbl, snap, formConfig)
    ).toBe(true);

    // Submitting without email fails when status === '代码评审'
    expect(
      commandService.syncExecuteCommand(SubmitBaseFormResponseCommand.id, {
        unitId: 'form-detail-unit',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_form',
        values: {
          fld_task_title: '代码评审任务漏填邮箱',
          fld_task_status: '代码评审',
        },
      })
    ).toBe(false);

    // Submitting WITH email succeeds AND triggers any active automations!
    expect(
      commandService.syncExecuteCommand(SubmitBaseFormResponseCommand.id, {
        unitId: 'form-detail-unit',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_form',
        values: {
          fld_task_title: '代码评审任务完整提报',
          fld_task_status: '代码评审',
          fld_task_email: 'reviewer@example.com',
        },
      })
    ).toBe(true);

    // Custom Record Detail 2-column & multi-section layout command + Undo/Redo
    expect(
      commandService.syncExecuteCommand(UpdateBaseDetailLayoutCommand.id, {
        unitId: 'form-detail-unit',
        tableId: 'tbl_tasks',
        detailLayout: {
          columns: 2,
          sections: [
            {
              id: 'sec_basic',
              title: '核心任务概况',
              fieldIds: ['fld_task_title', 'fld_task_status', 'fld_task_assignee'],
            },
            {
              id: 'sec_schedule',
              title: '排期与工时核算',
              collapsed: true,
              fieldIds: ['fld_task_start', 'fld_task_end', 'fld_task_hours', 'fld_task_cost'],
            },
          ],
        },
      })
    ).toBe(true);

    const resolvedLayout = resolveBaseDetailLayout(model.getTable('tbl_tasks')!);
    expect(resolvedLayout.columns).toBe(2);
    expect(resolvedLayout.sections.length).toBe(3); // 2 custom + 1 remaining fields section
    expect(resolvedLayout.sections[0].title).toBe('核心任务概况');
    expect(resolvedLayout.sections[1].collapsed).toBe(true);

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(resolveBaseDetailLayout(model.getTable('tbl_tasks')!).columns).toBe(1);
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(resolveBaseDetailLayout(model.getTable('tbl_tasks')!).columns).toBe(2);

    // AddViewCommand supports 'list' view type directly
    expect(
      commandService.syncExecuteCommand(AddBaseViewCommand.id, {
        unitId: 'form-detail-unit',
        tableId: 'tbl_projects',
        type: 'list',
      })
    ).toBe(true);
    expect(
      Object.values(model.getTable('tbl_projects')!.views).some((v) => v.type === 'list')
    ).toBe(true);

    univer.dispose();
  });

  it('enforces row-level read scope (owner/role filters & field masking) and 1-way, 2-way, and multi-source Cross-Base table sync', () => {
    const baseData = createSampleProjectBaseData({ id: 'acl-base' });

    // 1. Row-level read scope for engineer usr_1 ('林知远') vs manager
    const accessRules = [
      {
        id: 'acl_engineer',
        tableId: 'tbl_tasks',
        roles: ['engineer'],
        ownerFieldId: 'fld_task_assignee',
        restrictedFieldIds: ['fld_task_rate', 'fld_task_cost'],
      },
      {
        id: 'acl_qa_review',
        tableId: 'tbl_tasks',
        roles: ['qa'],
        filters: [
          {
            id: 'f_qa',
            fieldId: 'fld_task_status',
            operator: 'is' as const,
            value: '代码评审',
          },
        ],
        restrictedFieldIds: ['fld_task_rate', 'fld_task_cost'],
      },
      {
        id: 'acl_director',
        tableId: 'tbl_tasks',
        roles: ['director'],
        allowAllRecords: true,
      },
    ];

    const engineerView = applyBaseRowReadScope(baseData, {
      userId: 'usr_1',
      roles: ['engineer'],
      rules: accessRules,
    });
    // usr_1 ('林知远') owns rec_task_1 & rec_task_3 only!
    expect(engineerView.tables.tbl_tasks.recordOrder).toEqual(['rec_task_1', 'rec_task_3']);
    expect(engineerView.tables.tbl_tasks.records.rec_task_1.cells.fld_task_rate).toBe('***');
    const engQuery = queryBaseTableView(engineerView, 'tbl_tasks', 'vw_task_grid');
    expect(engQuery.rows[0].displayValues.fld_task_cost).toBe('***');

    // Cross-table link pruning: rec_proj_1 linked tasks pruned to ['rec_task_1', 'rec_task_3']
    expect(engineerView.tables.tbl_projects.records.rec_proj_1.cells.fld_proj_tasks).toEqual([
      'rec_task_1',
      'rec_task_3',
    ]);

    // Director with both 'engineer' and 'director' roles sees ALL 5 records UNMASKED!
    const directorView = applyBaseRowReadScope(baseData, {
      userId: 'usr_1',
      roles: ['engineer', 'director'],
      rules: accessRules,
    });
    expect(directorView.tables.tbl_tasks.recordOrder.length).toBe(5);
    expect(directorView.tables.tbl_tasks.records.rec_task_1.cells.fld_task_rate).toBe(450);

    // Unauthorized guest with no matching role sees 0 records
    const guestView = applyBaseRowReadScope(baseData, {
      userId: 'usr_guest',
      roles: ['guest'],
      rules: accessRules,
    });
    expect(guestView.tables.tbl_tasks.recordOrder.length).toBe(0);

    // 2. One-Way Cross-Base Table Sync (incremental insert + update by key field)
    const buildRegionUnit = (
      id: string,
      rows: Array<{ code: string; title: string; status: string; hours: number; mtime: string }>
    ) =>
      createDefaultBaseUnitData({
        id,
        tables: {
          tbl_sync: {
            id: 'tbl_sync',
            name: '同步任务表',
            primaryFieldId: 'f_code',
            fieldOrder: ['f_code', 'f_title', 'f_status', 'f_hours'],
            fields: {
              f_code: { id: 'f_code', name: '工单编码', type: 'text', isPrimary: true },
              f_title: { id: 'f_title', name: '任务名称', type: 'text' },
              f_status: { id: 'f_status', name: '任务状态', type: 'text' },
              f_hours: { id: 'f_hours', name: '预估工时', type: 'number' },
            },
            recordOrder: rows.map((_, i) => `r_${i + 1}`),
            records: Object.fromEntries(
              rows.map((r, i) => [
                `r_${i + 1}`,
                {
                  id: `r_${i + 1}`,
                  createdTime: '2026-03-01 09:00:00',
                  lastModifiedTime: r.mtime,
                  cells: {
                    f_code: r.code,
                    f_title: r.title,
                    f_status: r.status,
                    f_hours: r.hours,
                  },
                },
              ])
            ),
            viewOrder: ['v1'],
            views: { v1: { id: 'v1', name: '表格', type: 'grid' } },
            activeViewId: 'v1',
          },
        },
      });

    const sourceUnit = buildRegionUnit('src-u', [
      { code: 'T-100', title: '网关鉴权升级', status: '已完成', hours: 24, mtime: '2026-03-20 12:00:00' },
      { code: 'T-101', title: '分布式缓存压测', status: '进行中', hours: 16, mtime: '2026-03-20 14:00:00' },
    ]);
    const targetUnit = buildRegionUnit('tgt-u', [
      { code: 'T-100', title: '网关鉴权升级', status: '进行中', hours: 20, mtime: '2026-03-18 10:00:00' },
    ]);

    const oneWay = syncOneWayBaseTable(sourceUnit, 'tbl_sync', targetUnit, 'tbl_sync', {
      sourceKeyField: '工单编码',
      targetKeyField: '工单编码',
    });
    expect(oneWay.updatedCount).toBe(1);
    expect(oneWay.insertedCount).toBe(1);
    expect(oneWay.totalTargetRecords).toBe(2);
    const syncedRecs = Object.values(oneWay.targetUnit.tables.tbl_sync.records);
    expect(syncedRecs.find((r) => r.cells.f_code === 'T-100')?.cells.f_status).toBe('已完成');
    expect(syncedRecs.find((r) => r.cells.f_code === 'T-101')?.cells.f_hours).toBe(16);

    // 3. Two-Way Cross-Base Sync (conflict winner resolved by lastModifiedTime!)
    const biUnitA = buildRegionUnit('bi-a', [
      { code: 'T-200', title: 'A端较新修改', status: '已上线', hours: 30, mtime: '2026-03-22 18:00:00' },
      { code: 'T-201', title: 'A端较旧版本', status: '待排期', hours: 10, mtime: '2026-03-19 08:00:00' },
      { code: 'T-202', title: '仅A端新增项', status: '进行中', hours: 12, mtime: '2026-03-21 09:00:00' },
    ]);
    const biUnitB = buildRegionUnit('bi-b', [
      { code: 'T-200', title: 'B端旧版本', status: '进行中', hours: 25, mtime: '2026-03-20 10:00:00' },
      { code: 'T-201', title: 'B端最新修订', status: '联调测试', hours: 18, mtime: '2026-03-23 11:00:00' },
      { code: 'T-203', title: '仅B端新增项', status: '已完成', hours: 8, mtime: '2026-03-21 15:00:00' },
    ]);

    const twoWay = syncTwoWayBaseTables(biUnitA, 'tbl_sync', biUnitB, 'tbl_sync', {
      sourceKeyField: 'f_code',
      targetKeyField: 'f_code',
    });
    expect(twoWay.conflictsResolved).toBe(2);
    expect(twoWay.insertedInA).toBe(1); // T-203 inserted into A
    expect(twoWay.insertedInB).toBe(1); // T-202 inserted into B
    expect(twoWay.updatedInB).toBe(1); // T-200 A won -> updated B
    expect(twoWay.updatedInA).toBe(1); // T-201 B won -> updated A

    const recsA = Object.values(twoWay.unitA.tables.tbl_sync.records);
    const recsB = Object.values(twoWay.unitB.tables.tbl_sync.records);
    expect(recsA.length).toBe(4);
    expect(recsB.length).toBe(4);
    expect(recsA.find((r) => r.cells.f_code === 'T-201')?.cells.f_title).toBe('B端最新修订');
    expect(recsB.find((r) => r.cells.f_code === 'T-200')?.cells.f_title).toBe('A端较新修改');

    // 4. Multi-Source Consolidation with Deduplication & Source Tagging
    const eastUnit = buildRegionUnit('east', [
      { code: 'ORD-01', title: '华东核心集群扩容', status: '进行中', hours: 40, mtime: '2026-03-20 10:00:00' },
      { code: 'ORD-02', title: '跨区域灾备演练', status: '待排期', hours: 16, mtime: '2026-03-19 10:00:00' },
    ]);
    const southUnit = buildRegionUnit('south', [
      { code: 'ORD-02', title: '跨区域灾备演练(华南最新完结)', status: '已完成', hours: 20, mtime: '2026-03-24 16:00:00' },
      { code: 'ORD-03', title: '华南边缘节点部署', status: '进行中', hours: 28, mtime: '2026-03-21 12:00:00' },
    ]);
    const masterEmpty = buildRegionUnit('master', []);

    const consolidated = mergeMultipleSourcesIntoBaseTable(
      [
        { unit: eastUnit, tableId: 'tbl_sync', sourceTag: '华东研发分部' },
        { unit: southUnit, tableId: 'tbl_sync', sourceTag: '华南交付分部' },
      ],
      masterEmpty,
      'tbl_sync',
      '工单编码'
    );
    expect(syncBaseTables.mergeMultipleSources).toBe(mergeMultipleSourcesIntoBaseTable);
    expect(consolidated.totalTargetRecords).toBe(3); // ORD-01, ORD-02 (deduplicated!), ORD-03
    expect(consolidated.deduplicatedCount).toBe(1);
    const masterRecs = Object.values(consolidated.targetUnit.tables.tbl_sync.records);
    const ord02 = masterRecs.find((r) => r.cells.f_code === 'ORD-02')!;
    expect(ord02.cells.f_status).toBe('已完成');
    expect(ord02.cells.fld_sync_source_tag).toBe('华南交付分部');
  });
});
