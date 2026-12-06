import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, resolve } from 'node:path';
import {
  ICommandService,
  LocaleType,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { describe, expect, it, vi } from 'vitest';
import {
  AddBaseRecordCommand,
  createBaseSharedViewLink,
  createSampleProjectBaseData,
  evaluateAutomationTransformStep,
  executeBaseAutomations,
  hashBaseSharePassword,
  type IBaseViewShareConfig,
  SaveBaseAutomationRuleCommand,
  sha256Hex,
  UniverBasesPlugin,
  verifyAndExtractSharedBaseView,
} from '../index';
import '../facade';

function collectSrcFiles(dir: string): string[] {
  const out: string[] = [];
  for (const entry of readdirSync(dir)) {
    if (entry === 'node_modules' || entry === 'lib' || entry === '__tests__') continue;
    const full = join(dir, entry);
    const st = statSync(full);
    if (st.isDirectory()) {
      out.push(...collectSrcFiles(full));
    } else if (/\.(ts|tsx)$/.test(entry)) {
      out.push(full);
    }
  }
  return out;
}

describe('@yudaocode/univer-bases v1.6.220 Wave 4E — evaluateTransform Automation Step & Password/Expiry Shared View Links', () => {
  it('evaluates multi-variable chained formulas & table aggregates in evaluateTransform step (sync + async + Undo/Redo) with zero eval/new Function', async () => {
    // 1. Verify zero eval / new Function across all source files
    const srcFiles = collectSrcFiles(resolve(__dirname, '..'));
    for (const f of srcFiles) {
      const src = readFileSync(f, 'utf8');
      expect(src).not.toMatch(/\beval\s*\(/);
      expect(src).not.toMatch(/\bnew\s+Function\s*\(/);
    }

    const webhookSpy = vi.fn().mockReturnValue({ status: 200, data: { ok: true } });
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin, { webhookExecutor: webhookSpy });
    const univerAPI = FUniver.newAPI(univer);
    const commandService = univer.__getInjector().get(ICommandService);

    const fBase = univerAPI.createBase(
      createSampleProjectBaseData({ id: 'transform-base-1', name: '研发效能库' })
    );

    // Add target fields on tbl_tasks to receive derived outputs
    const sharePctFieldId = fBase.addField({
      tableId: 'tbl_tasks',
      fieldId: 'fld_task_share_pct',
      name: '工时占比',
      type: 'percent',
      config: { precision: 2 },
    })!;
    const costFieldId = fBase.addField({
      tableId: 'tbl_tasks',
      fieldId: 'fld_task_est_cost',
      name: '核算成本',
      type: 'currency',
      config: { precision: 2, currencySymbol: '¥' },
    })!;
    const summaryTagFieldId = fBase.addField({
      tableId: 'tbl_tasks',
      fieldId: 'fld_task_transform_tag',
      name: '智能分级摘要',
      type: 'text',
    })!;

    expect(sharePctFieldId).toBe('fld_task_share_pct');
    expect(costFieldId).toBe('fld_task_est_cost');
    expect(summaryTagFieldId).toBe('fld_task_transform_tag');

    // 2. Direct pure-engine evaluation check (record fields + table aggregates + chained variables)
    const snapBefore = fBase.getSnapshot();
    const tblTasks = snapBefore.tables.tbl_tasks;
    const rec2 = tblTasks.records.rec_task_2; // 40h out of 136h total, 2 completed tasks (56h)
    const computedVars = evaluateAutomationTransformStep(
      {
        teamTotalHours: 'SUM({预估工时})',
        completedCount: 'COUNTIF({任务状态}, "已完成")',
        completedHours: 'SUMIF({任务状态}, "已完成", {预估工时})',
        sharePct: 'ROUND(({预估工时} / {teamTotalHours}) * 100, 2)',
        estCost: '{预估工时} * 650',
        tier: 'IF({sharePct} >= 25, "CORE", "NORMAL")',
      },
      snapBefore,
      tblTasks,
      rec2
    );

    expect(computedVars.teamTotalHours).toBe(136);
    expect(computedVars.completedCount).toBe(2);
    expect(computedVars.completedHours).toBe(56);
    expect(computedVars.sharePct).toBeCloseTo(29.41, 2);
    expect(computedVars.estCost).toBe(26000);
    expect(computedVars.tier).toBe('CORE');

    // 3. Multi-step automation rule combining evaluateTransform -> ifElse (branching on derived variable) -> httpWebhook
    const ruleId = fBase.saveAutomationRule({
      name: '工时占比与成本自动核算流水线',
      tableId: 'tbl_tasks',
      enabled: true,
      trigger: 'recordCreated',
      steps: [
        {
          id: 'step_transform_1',
          type: 'evaluateTransform',
          expressions: {
            totalHours: 'SUM({预估工时})',
            doneTasks: 'COUNTIF({任务状态}, "已完成")',
            shareRatio: 'ROUND(({预估工时} / {totalHours}) * 100, 2)',
            fld_task_est_cost: '{预估工时} * 800',
            tierCode: 'IF({shareRatio} >= 20, "P0-重点", "P2-常规")',
          },
          targetFields: {
            fld_task_share_pct: 'shareRatio',
            fld_task_est_cost: 'fld_task_est_cost',
            fld_task_transform_tag: '{tierCode} | 总工时={totalHours}h | 已完结={doneTasks}',
          },
        },
        {
          id: 'step_branch_on_var',
          type: 'ifElse',
          conditions: [{ id: 'c_tier', fieldId: 'shareRatio', operator: 'gte', value: 20 }],
          thenSteps: [
            {
              id: 'step_high_rating',
              type: 'updateRecord',
              fieldUpdates: {
                fld_task_rating: 5,
              },
            },
          ],
          elseSteps: [
            {
              id: 'step_low_rating',
              type: 'updateRecord',
              fieldUpdates: {
                fld_task_rating: 3,
              },
            },
          ],
        },
        {
          id: 'step_wh_notify',
          type: 'httpWebhook',
          webhookMethod: 'POST',
          webhookUrl: 'https://hooks.yudao.local/transform/{recordId}',
          webhookBodyTemplate: {
            tier: '{tierCode}',
            share: '{shareRatio}',
            totalHours: '{totalHours}',
          },
        },
      ],
    });
    expect(ruleId).toBeTruthy();

    // Add a new 64h task -> new totalHours = 136 + 64 = 200h -> shareRatio = 32% (>= 20 -> P0-重点, rating=5)
    let newRecId = '';
    expect(
      commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
        unitId: fBase.getId(),
        tableId: 'tbl_tasks',
        recordId: 'rec_task_transform_new',
        cells: {
          fld_task_title: '分布式公式流引擎压测',
          fld_task_status: '进行中',
          fld_task_hours: 64,
        },
        onCreated: (rid: string) => {
          newRecId = rid;
        },
      })
    ).toBe(true);
    expect(newRecId).toBe('rec_task_transform_new');

    const updatedRec = fBase.getTable('tbl_tasks')!.records.rec_task_transform_new;
    expect(updatedRec.cells.fld_task_share_pct).toBe(32);
    expect(updatedRec.cells.fld_task_est_cost).toBe(51200);
    expect(updatedRec.cells.fld_task_transform_tag).toBe('P0-重点 | 总工时=200h | 已完结=2');
    expect(updatedRec.cells.fld_task_rating).toBe(5);

    expect(webhookSpy).toHaveBeenCalledTimes(1);
    expect(webhookSpy.mock.calls[0][0].body).toEqual({
      tier: 'P0-重点',
      share: '32',
      totalHours: '200',
    });

    // Undo / Redo reverts and re-applies record creation + transform mutations atomically
    expect(fBase.undo()).toBe(true);
    expect(fBase.getTable('tbl_tasks')!.records.rec_task_transform_new).toBeUndefined();

    expect(fBase.redo()).toBe(true);
    const redoneRec = fBase.getTable('tbl_tasks')!.records.rec_task_transform_new;
    expect(redoneRec.cells.fld_task_share_pct).toBe(32);
    expect(redoneRec.cells.fld_task_est_cost).toBe(51200);
    expect(redoneRec.cells.fld_task_rating).toBe(5);

    // 4. Async executeBaseAutomations with implicit direct-field expressions & cross-table aggregateTableId
    const asyncUnit = createSampleProjectBaseData({ id: 'async-transform-unit' });
    asyncUnit.automations = [
      {
        id: 'rule_async_transform',
        name: '跨表预算汇总写回',
        tableId: 'tbl_tasks',
        enabled: true,
        trigger: 'scheduled',
        steps: [
          {
            id: 's_cross_agg',
            type: 'evaluateTransform',
            aggregateTableId: 'tbl_projects',
            expressions: {
              allProjectBudget: 'AGG:SUM({立项预算})',
              fld_task_barcode: 'CONCAT("BUDGET-", {allProjectBudget}, "-", {预估工时})',
            },
          },
        ],
      },
    ];

    const asyncRes = await executeBaseAutomations(asyncUnit, {
      trigger: 'manual',
      tableId: 'tbl_tasks',
      recordId: 'rec_task_1',
      ruleId: 'rule_async_transform',
    });
    expect(asyncRes.logs[0]?.status).toBe('success');
    // Sample projects budgets: 480000 + 320000 + 260000 = 1060000; rec_task_1 hours = 32
    expect(asyncRes.unitData.tables.tbl_tasks.records.rec_task_1.cells.fld_task_barcode).toBe(
      'BUDGET-1060000-32'
    );

    void SaveBaseAutomationRuleCommand;
    univer.dispose();
  });

  it('creates SHA-256 password-, domain-, and expiry-controlled Shared View Links and materializes zero-leakage read-only IBaseUnitData via FBase', () => {
    // 1. Verify pure-TS SHA-256 against NIST FIPS 180-4 vectors
    expect(sha256Hex('')).toBe(
      'e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855'
    );
    expect(sha256Hex('abc')).toBe(
      'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad'
    );

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const fBase = univerAPI.createBase(
      createSampleProjectBaseData({ id: 'enterprise-base', name: '企业核心研发库' })
    );

    // Add a sensitive hidden field on tbl_tasks + a formula field referencing it + comments on both kept & filtered-out records
    fBase.addField({
      tableId: 'tbl_tasks',
      fieldId: 'fld_internal_cost_rate',
      name: '内部保密单价',
      type: 'currency',
    });
    fBase.updateField('fld_internal_cost_rate', { hidden: true }, 'tbl_tasks');
    fBase.updateRecord('rec_task_1', { fld_internal_cost_rate: 9999 }, 'tbl_tasks');
    fBase.updateRecord('rec_task_2', { fld_internal_cost_rate: 8888 }, 'tbl_tasks');

    // Add a filtered view that shows ONLY "已完成" tasks and hides `fld_task_barcode`
    const sharedViewId = fBase.addView({
      tableId: 'tbl_tasks',
      viewId: 'vw_public_completed',
      name: '对外已交付里程碑视图',
      type: 'grid',
    })!;
    fBase.updateView(
      {
        filters: [{ id: 'f_done', fieldId: 'fld_task_status', operator: 'is', value: '已完成' }],
        hiddenFieldIds: ['fld_task_barcode'],
      },
      { tableId: 'tbl_tasks', viewId: sharedViewId }
    );

    // Add comment on rec_task_1 (已完成 -> should be kept) and rec_task_2 (进行中 -> filtered out, must be stripped!)
    fBase.addRecordComment({
      tableId: 'tbl_tasks',
      recordId: 'rec_task_1',
      text: '公开里程碑验收通过说明',
      author: 'PM',
    });
    fBase.addRecordComment({
      tableId: 'tbl_tasks',
      recordId: 'rec_task_2',
      text: '内部未完成排期机密讨论',
      author: 'Lead',
    });

    // Also ensure source base has automations that must be stripped in shared bundle
    fBase.saveAutomationRule({
      name: '内部敏感Webhook规则',
      tableId: 'tbl_tasks',
      enabled: true,
      trigger: 'recordCreated',
      steps: [
        {
          id: 's_secret_wh',
          type: 'httpWebhook',
          webhookUrl: 'https://internal-secret.corp/hook',
        },
      ],
    });

    const shareConfig: IBaseViewShareConfig = {
      id: 'shr_milestone_2026',
      tableId: 'tbl_tasks',
      viewId: sharedViewId,
      readOnly: true,
      allowSubmitForm: false,
      allowExportCsv: true,
      password: 'S3cret!Share#2026',
      allowedEmailDomains: ['@partner.com', 'client.org'],
      expiresAt: '2027-06-01T00:00:00Z',
    };

    const bundle = fBase.createSharedView(shareConfig);
    expect(bundle.id).toBe('shr_milestone_2026');
    expect(bundle.shareId).toBe('shr_milestone_2026');
    expect(bundle.readOnly).toBe(true);
    expect(bundle.passwordProtected).toBe(true);
    expect(bundle.passwordHash).toBe(
      hashBaseSharePassword('S3cret!Share#2026', bundle.passwordSalt!)
    );

    // Plaintext password, hidden fields, other tables, filtered-out records, automations & unrelated comments NEVER appear in bundle JSON
    const serializedBundle = JSON.stringify(bundle);
    expect(serializedBundle).not.toContain('S3cret!Share#2026');
    expect(serializedBundle).not.toContain('fld_internal_cost_rate');
    expect(serializedBundle).not.toContain('9999');
    expect(serializedBundle).not.toContain('fld_task_barcode');
    expect(serializedBundle).not.toContain('tbl_projects');
    expect(serializedBundle).not.toContain('internal-secret.corp');
    expect(serializedBundle).not.toContain('内部未完成排期机密讨论');

    // 2. Verify access rejections: missing password, wrong password, missing email, wrong domain, expired
    expect(
      verifyAndExtractSharedBaseView(bundle, {
        viewerEmail: 'alice@partner.com',
        now: '2027-01-15T00:00:00Z',
      })
    ).toMatchObject({ allowed: false, reason: 'PASSWORD_REQUIRED' });

    expect(
      verifyAndExtractSharedBaseView(bundle, {
        password: 'wrong-password',
        viewerEmail: 'alice@partner.com',
        now: '2027-01-15T00:00:00Z',
      })
    ).toMatchObject({ allowed: false, reason: 'INVALID_PASSWORD' });

    expect(
      verifyAndExtractSharedBaseView(bundle, {
        password: 'S3cret!Share#2026',
        now: '2027-01-15T00:00:00Z',
      })
    ).toMatchObject({ allowed: false, reason: 'EMAIL_REQUIRED' });

    expect(
      verifyAndExtractSharedBaseView(bundle, {
        password: 'S3cret!Share#2026',
        viewerEmail: 'eve@competitor.io',
        now: '2027-01-15T00:00:00Z',
      })
    ).toMatchObject({ allowed: false, reason: 'DOMAIN_NOT_ALLOWED' });

    expect(
      verifyAndExtractSharedBaseView(bundle, {
        password: 'S3cret!Share#2026',
        viewerEmail: 'alice@partner.com',
        now: '2027-06-02T00:00:00Z',
      })
    ).toMatchObject({ allowed: false, reason: 'EXPIRED' });

    // 3. Valid credentials open scoped read-only FBase via fBase.openSharedView
    const opened = fBase.openSharedView(bundle, {
      password: 'S3cret!Share#2026',
      viewerEmail: 'Alice.Wang@Partner.com',
      now: '2027-03-01T12:00:00Z',
    });

    expect(opened.allowed).toBe(true);
    expect(opened.capabilities).toEqual({
      readOnly: true,
      allowSubmitForm: false,
      allowExportCsv: true,
    });
    expect(opened.sharedBase).not.toBeNull();

    const scopedData = opened.unitData!;
    expect(scopedData.tableOrder).toEqual(['tbl_tasks']);
    expect(Object.keys(scopedData.tables)).toEqual(['tbl_tasks']);
    expect(scopedData.automations).toEqual([]);
    expect(scopedData.dashboards).toEqual([]);

    const scopedTable = scopedData.tables.tbl_tasks;
    // Only the 2 "已完成" records remain (rec_task_1 & rec_task_5)
    expect(scopedTable.recordOrder).toEqual(['rec_task_1', 'rec_task_5']);
    expect(scopedTable.fields.fld_internal_cost_rate).toBeUndefined();
    expect(scopedTable.fields.fld_task_barcode).toBeUndefined();
    expect(
      scopedTable.recordComments?.rec_task_1?.some((c) => c.text === '公开里程碑验收通过说明')
    ).toBe(true);
    expect(scopedTable.recordComments?.rec_task_2).toBeUndefined();

    // Cross-table link/lookup fields were cleanly materialized as static values without needing tbl_projects
    const sharedFacade = opened.sharedBase!;
    expect(sharedFacade.isSharedReadOnly()).toBe(true);
    const queried = sharedFacade.queryView();
    expect(queried.rows).toHaveLength(2);
    expect(queried.rows[0].displayValues.fld_task_project).toContain('多维关系表计算引擎 V2');

    // Read-only enforcement on sharedFacade: record/field/table mutations & form submit blocked, CSV export allowed
    expect(sharedFacade.addRecord({ fld_task_title: '非法写入' })).toBeNull();
    expect(sharedFacade.updateRecord('rec_task_1', { fld_task_title: '篡改' })).toBe(false);
    expect(sharedFacade.deleteRecords(['rec_task_1'])).toBe(false);
    expect(sharedFacade.submitForm({ fld_task_title: '禁止提交表单' })).toBeNull();

    const exportedCsv = sharedFacade.exportCsv();
    expect(exportedCsv).toContain('rec_task_1'.length > 0 ? queried.rows[0].displayValues.fld_task_title : '');
    expect(exportedCsv).not.toContain('内部保密单价');

    // Original author fBase remains 100% intact with all tables and records
    expect(fBase.getTables()).toHaveLength(2);
    expect(fBase.getTable('tbl_tasks')!.recordOrder.length).toBe(5);

    // 4. Form share bundle with allowSubmitForm: true and allowExportCsv: false
    const formBundle = createBaseSharedViewLink(fBase.getSnapshot(), {
      tableId: 'tbl_tasks',
      viewId: 'vw_task_form',
      allowSubmitForm: true,
      allowExportCsv: false,
    });
    const openedForm = fBase.openSharedView(formBundle);
    expect(openedForm.allowed).toBe(true);
    const sharedFormBase = openedForm.sharedBase!;
    expect(() => sharedFormBase.exportCsv()).toThrow(/CSV export is disabled/);
    const submittedId = sharedFormBase.submitForm({
      fld_task_title: '外部合作伙伴提交工单',
      fld_task_status: '进行中',
      fld_task_end: '2026-12-31',
      fld_task_hours: 16,
    });
    expect(submittedId).toBeTruthy();

    univer.dispose();
  });
});
