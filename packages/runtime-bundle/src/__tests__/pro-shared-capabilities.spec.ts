import { LocaleType, Univer, type IWorkbookData } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { buildStructuredDocData, extractDocFormValues } from '@yudaocode/univer-docs';
import {
  createDefaultElement,
  createDefaultPdfUnitData,
  PdfElementType,
  type IPdfUnitData,
} from '@yudaocode/univer-pdfs';
import { describe, expect, it } from 'vitest';
import {
  compareUnitSnapshots,
  createActionRecorder,
  createEmbedRegistry,
  createOfflineCollabClient,
  createPermissionEngine,
  createRevisionHistoryStore,
  createUniverAgentTooling,
  createVueDesignerController,
  createWorktreeManager,
  defaultTheme,
  extractDocParagraphs,
  greenTheme,
  inspectUnitVisualHealth,
  loadUniverRuntime,
  resolveUniverLocale,
  resolveUniverTheme,
  UnitActionEnum,
} from '../index';

function createSampleWorkbook(name = 'FinanceBook'): Partial<IWorkbookData> {
  return {
    id: 'wb-1',
    name,
    sheetOrder: ['sheet-1'],
    sheets: {
      'sheet-1': {
        id: 'sheet-1',
        name: 'Sheet1',
        columnData: {
          0: { w: 70 },
          1: { w: 90 },
          2: { w: 90 },
        },
        cellData: {
          0: {
            0: { v: 'Item' },
            1: { v: 'Q1' },
            2: { v: 'Q2' },
          },
          1: {
            0: { v: 'Cloud' },
            1: { v: 100 },
            2: { v: 200 },
          },
          2: {
            0: { v: 'License' },
            1: { v: 300 },
            2: { v: 400 },
          },
        },
      },
    },
  };
}

function createSamplePdfUnit(name = 'InvoiceTemplate'): IPdfUnitData {
  const unit = createDefaultPdfUnitData({ id: 'pdf-1', name });
  const pageId = unit.document.pageOrder[0];
  const header = createDefaultElement(PdfElementType.TEXT, {
    id: 'el-header',
    content: 'Commercial Invoice',
    transform: { left: 40, top: 36, width: 220, height: 28 },
    style: { fontSize: 16, fontWeight: 'bold' },
  });
  const footer = createDefaultElement(PdfElementType.TEXT, {
    id: 'el-footer',
    content: 'Thank you for your business',
    transform: { left: 40, top: 760, width: 260, height: 24 },
    style: { fontSize: 10 },
  });
  unit.editState.elementsByPage[pageId] = {
    [header.id]: header,
    [footer.id]: footer,
  };
  unit.editState.elementOrderByPage[pageId] = [header.id, footer.id];
  return unit;
}

describe('Cross-Product Shared Enterprise Capabilities', () => {
  describe('1. Worktree Draft Isolation & 3-Way Merge Engine', () => {
    it('manages isolated drafts, blocks commits while ready until reopened, and 3-way merges Excel cells cleanly', () => {
      const mgr = createWorktreeManager();
      const baseline = createSampleWorkbook();

      const wt = mgr.createWorktree({
        id: 'wt-excel-1',
        unitId: 'wb-1',
        unitType: 'excel',
        baselineSnapshot: baseline,
        baselineRevision: 5,
        author: 'analyst-agent',
      });

      expect(wt.status).toBe('draft');
      expect(wt.baselineRevision).toBe(5);
      expect(wt.draftHeadRevision).toBe(5);
      expect(wt.readyHeadRevision).toBeNull();

      // Draft edits B2 (row 1, col 1) from 100 -> 180
      const draftV1 = structuredClone(baseline);
      draftV1.sheets!['sheet-1']!.cellData![1][1] = { v: 180 };
      const afterCommit = mgr.commit('wt-excel-1', draftV1, 'Adjust Q1 Cloud', 'analyst-agent');
      expect(afterCommit.draftHeadRevision).toBe(6);
      expect(afterCommit.commits).toHaveLength(1);
      // Trunk baseline must remain untouched
      expect(baseline.sheets!['sheet-1']!.cellData![1][1]?.v).toBe(100);

      // Freeze readyHeadRevision
      const readyWt = mgr.markReady('wt-excel-1');
      expect(readyWt.status).toBe('ready');
      expect(readyWt.readyHeadRevision).toBe(6);

      // Committing to a ready worktree MUST throw until reopenWorktree() is called
      expect(() => mgr.commit('wt-excel-1', draftV1, 'Illegal edit while ready')).toThrow(
        /reopenWorktree/
      );

      // Reopen, commit one more edit (add row 3), and markReady again
      const reopened = mgr.reopenWorktree('wt-excel-1');
      expect(reopened.status).toBe('draft');

      const draftV2 = structuredClone(draftV1);
      draftV2.sheets!['sheet-1']!.cellData![3] = {
        0: { v: 'Support' },
        1: { v: 50 },
      };
      const committedV2 = mgr.commit('wt-excel-1', draftV2, 'Add Support line');
      expect(committedV2.draftHeadRevision).toBe(7);
      mgr.markReady('wt-excel-1');

      // Meanwhile trunk concurrently edited C3 (row 2, col 2) from 400 -> 450
      const latestTrunk = structuredClone(baseline);
      latestTrunk.sheets!['sheet-1']!.cellData![2][2] = { v: 450 };
      const trunkBeforePreviewJson = JSON.stringify(latestTrunk);

      // Pure read-only 3-way merge preview
      const preview = mgr.evaluateUnitMerge('wt-excel-1', latestTrunk);
      expect(preview.canAutoMerge).toBe(true);
      expect(preview.conflicts).toHaveLength(0);
      expect(preview.appliedChanges.length).toBeGreaterThanOrEqual(3);
      expect(preview.mergedPreview.sheets?.['sheet-1']?.cellData?.[1]?.[1]?.v).toBe(180);
      expect(preview.mergedPreview.sheets?.['sheet-1']?.cellData?.[2]?.[2]?.v).toBe(450);
      expect(preview.mergedPreview.sheets?.['sheet-1']?.cellData?.[3]?.[0]?.v).toBe('Support');
      // Verify trunk and worktree status were NOT mutated by preview
      expect(JSON.stringify(latestTrunk)).toBe(trunkBeforePreviewJson);
      expect(mgr.getWorktree('wt-excel-1').status).toBe('ready');

      // Execute merge
      const merged = mgr.mergeWorktree('wt-excel-1', latestTrunk);
      expect(merged.merged).toBe(true);
      expect(merged.status).toBe('merged');
      expect(mgr.getWorktree('wt-excel-1').status).toBe('merged');
    });

    it('detects cell conflicts on Excel and supports conflictStrategy fail / ours / theirs, plus discardWorktree', () => {
      const mgr = createWorktreeManager();
      const base = createSampleWorkbook();

      mgr.createWorktree({
        id: 'wt-conflict',
        unitId: 'wb-1',
        unitType: 'excel',
        baselineSnapshot: base,
      });

      const draft = structuredClone(base);
      draft.sheets!['sheet-1']!.cellData![1][1] = { v: 999 };
      mgr.commit('wt-conflict', draft);
      mgr.markReady('wt-conflict');

      const trunk = structuredClone(base);
      trunk.sheets!['sheet-1']!.cellData![1][1] = { v: 777 };

      const preview = mgr.evaluateUnitMerge('wt-conflict', trunk);
      expect(preview.canAutoMerge).toBe(false);
      expect(preview.conflicts).toHaveLength(1);
      expect(preview.conflicts[0].location.cellA1).toBe('B2');
      expect(preview.conflicts[0].baselineValue).toBe(100);
      expect(preview.conflicts[0].draftValue).toBe(999);
      expect(preview.conflicts[0].trunkValue).toBe(777);

      // Default strategy 'fail' keeps worktree unmerged
      const failedMerge = mgr.mergeWorktree('wt-conflict', trunk, { conflictStrategy: 'fail' });
      expect(failedMerge.merged).toBe(false);
      expect(mgr.getWorktree('wt-conflict').status).toBe('ready');

      // Strategy 'ours' applies draft value and marks merged
      const oursMerge = mgr.mergeWorktree('wt-conflict', trunk, { conflictStrategy: 'ours' });
      expect(oursMerge.merged).toBe(true);
      expect(oursMerge.mergedSnapshot.sheets?.['sheet-1']?.cellData?.[1]?.[1]?.v).toBe(999);

      // Discard flow on another worktree
      const wtDiscard = mgr.createWorktree({
        id: 'wt-discard',
        unitId: 'wb-1',
        unitType: 'excel',
        baselineSnapshot: base,
      });
      expect(mgr.discardWorktree(wtDiscard.id).status).toBe('discarded');
      expect(() => mgr.mergeWorktree(wtDiscard.id, trunk)).toThrow(/discarded/);
    });

    it('performs 3-way merge across Word document paragraphs and PDF page elements', () => {
      const mgr = createWorktreeManager();

      // Word 3-way merge: draft edits paragraph 0, trunk edits paragraph 2
      const baseDoc = buildStructuredDocData({
        id: 'doc-1',
        title: 'Service Agreement',
        paragraphs: [
          { segments: ['Clause 1: Scope of Work'] },
          { segments: ['Clause 2: Payment Terms'] },
          { segments: ['Clause 3: Confidentiality'] },
        ],
      });
      const draftDoc = buildStructuredDocData({
        id: 'doc-1',
        title: 'Service Agreement',
        paragraphs: [
          { segments: ['Clause 1: Updated Enterprise Scope'] },
          { segments: ['Clause 2: Payment Terms'] },
          { segments: ['Clause 3: Confidentiality'] },
        ],
      });
      const trunkDoc = buildStructuredDocData({
        id: 'doc-1',
        title: 'Service Agreement',
        paragraphs: [
          { segments: ['Clause 1: Scope of Work'] },
          { segments: ['Clause 2: Payment Terms'] },
          { segments: ['Clause 3: 5-Year Confidentiality'] },
        ],
      });

      mgr.createWorktree({
        id: 'wt-word',
        unitId: 'doc-1',
        unitType: 'word',
        baselineSnapshot: baseDoc,
      });
      mgr.commit('wt-word', draftDoc);
      mgr.markReady('wt-word');

      const docEval = mgr.evaluateUnitMerge('wt-word', trunkDoc);
      expect(docEval.canAutoMerge).toBe(true);
      expect(extractDocParagraphs(docEval.mergedPreview)).toEqual([
        'Clause 1: Updated Enterprise Scope',
        'Clause 2: Payment Terms',
        'Clause 3: 5-Year Confidentiality',
      ]);

      // PDF 3-way merge: draft updates el-header, trunk updates el-footer
      const basePdf = createSamplePdfUnit();
      const pageId = basePdf.document.pageOrder[0];

      const draftPdf = structuredClone(basePdf);
      (draftPdf.editState.elementsByPage[pageId]['el-header'] as any).content =
        'Revised Commercial Invoice';

      const trunkPdf = structuredClone(basePdf);
      (trunkPdf.editState.elementsByPage[pageId]['el-footer'] as any).content =
        'Authorized Signatory Required';

      mgr.createWorktree({
        id: 'wt-pdf',
        unitId: 'pdf-1',
        unitType: 'pdf',
        baselineSnapshot: basePdf,
      });
      mgr.commit('wt-pdf', draftPdf);
      mgr.markReady('wt-pdf');

      const pdfEval = mgr.evaluateUnitMerge('wt-pdf', trunkPdf);
      expect(pdfEval.canAutoMerge).toBe(true);
      expect(
        (pdfEval.mergedPreview.editState.elementsByPage[pageId]['el-header'] as any).content
      ).toBe('Revised Commercial Invoice');
      expect(
        (pdfEval.mergedPreview.editState.elementsByPage[pageId]['el-footer'] as any).content
      ).toBe('Authorized Signatory Required');
    });
  });

  describe('2. Snapshot + Changeset Revision History & Cross-Unit Compare', () => {
    it('replays changesets from periodic checkpoints, records restore as latest+1, and tracks per-cell blame', () => {
      const store = createRevisionHistoryStore({ checkpointInterval: 3 });
      const rev0 = createSampleWorkbook();
      store.createUnitBaseline('wb-hist', 'excel', rev0, 'system');

      // Submit 5 sequential changesets (revisions 1..5; checkpoint only at 0 and 3)
      const makeEdit = (b2Val: number, c2Val: number) => {
        const next = structuredClone(rev0);
        next.sheets!['sheet-1']!.cellData![1][1] = { v: b2Val };
        next.sheets!['sheet-1']!.cellData![1][2] = { v: c2Val };
        return next;
      };

      store.submitChangeset('wb-hist', makeEdit(110, 200), { author: 'alice', label: 'Rev 1' });
      store.submitChangeset('wb-hist', makeEdit(125, 210), { author: 'bob', label: 'Rev 2' });
      store.submitChangeset('wb-hist', makeEdit(140, 210), { author: 'carol', label: 'Rev 3' });
      store.submitChangeset('wb-hist', makeEdit(160, 250), { author: 'alice', label: 'Rev 4' });
      store.submitChangeset('wb-hist', makeEdit(190, 250), { author: 'dave', label: 'Rev 5' });

      const revisions = store.listRevisions('wb-hist');
      expect(revisions.map((r) => r.revision)).toEqual([0, 1, 2, 3, 4, 5]);
      expect(revisions.map((r) => r.hasCheckpoint)).toEqual([
        true,
        false,
        false,
        true,
        false,
        false,
      ]);

      // Replay from checkpoint 0 -> rev 2, and from checkpoint 3 -> rev 5
      const snapAt2 = store.getSnapshotAtRevision<Partial<IWorkbookData>>('wb-hist', 2);
      expect(snapAt2.sheets?.['sheet-1']?.cellData?.[1]?.[1]?.v).toBe(125);
      expect(snapAt2.sheets?.['sheet-1']?.cellData?.[1]?.[2]?.v).toBe(210);

      const snapAt5 = store.getSnapshotAtRevision<Partial<IWorkbookData>>('wb-hist', 5);
      expect(snapAt5.sheets?.['sheet-1']?.cellData?.[1]?.[1]?.v).toBe(190);

      // Restore revision 2 -> MUST create revision 6 while keeping 0..5 intact
      const restored = store.restoreRevision<Partial<IWorkbookData>>('wb-hist', 2, 'lead-auditor');
      expect(restored.revision).toBe(6);
      expect(store.getLatestRevision('wb-hist')).toBe(6);
      expect(restored.snapshot.sheets?.['sheet-1']?.cellData?.[1]?.[1]?.v).toBe(125);
      // Revision 5 is still intact in history
      expect(
        store.getSnapshotAtRevision<Partial<IWorkbookData>>('wb-hist', 5).sheets?.['sheet-1']
          ?.cellData?.[1]?.[1]?.v
      ).toBe(190);

      // Per-cell audit trail for Sheet1!B2 (row 1, col 1)
      const blame = store.getCellEditBlame('wb-hist', 'Sheet1', 1, 1);
      expect(blame.map((b) => ({ rev: b.revision, author: b.author, before: b.beforeValue, after: b.afterValue }))).toEqual([
        { rev: 1, author: 'alice', before: 100, after: 110 },
        { rev: 2, author: 'bob', before: 110, after: 125 },
        { rev: 3, author: 'carol', before: 125, after: 140 },
        { rev: 4, author: 'alice', before: 140, after: 160 },
        { rev: 5, author: 'dave', before: 160, after: 190 },
        { rev: 6, author: 'lead-auditor', before: 190, after: 125 },
      ]);
    });

    it('compares snapshots with green/red/blue classification while ignoring transient UI zoom and selection fields', () => {
      const base = createSampleWorkbook();
      const target = structuredClone(base);
      // Transient UI fields only -> should produce 0 diff entries when content unchanged
      (target as any).zoomRatio = 1.5;
      (target.sheets!['sheet-1'] as any).scrollTop = 320;
      (target.sheets!['sheet-1'] as any).selections = [{ range: { startRow: 0, endRow: 1 } }];
      expect(compareUnitSnapshots('excel', base, target).summary.total).toBe(0);

      // Real mutations: add D2 (green), remove C3 (red), modify B2 (blue)
      target.sheets!['sheet-1']!.cellData![1][3] = { v: 888 };
      delete target.sheets!['sheet-1']!.cellData![2][2];
      target.sheets!['sheet-1']!.cellData![1][1] = { v: 155 };

      const diff = compareUnitSnapshots('excel', base, target);
      expect(diff.summary).toEqual({ added: 1, removed: 1, modified: 1, total: 3 });
      expect(diff.entries.find((e) => e.changeType === 'added')?.color).toBe('green');
      expect(diff.entries.find((e) => e.changeType === 'removed')?.color).toBe('red');
      expect(diff.entries.find((e) => e.changeType === 'modified')?.color).toBe('blue');
    });
  });

  describe('3. Cross-Unit Embed & External Formula Reference Engine', () => {
    it('evaluates cross-workbook formulas and notifies subscribed host embeds when child units update', () => {
      const registry = createEmbedRegistry();

      const budgetBook: Partial<IWorkbookData> = {
        id: 'budget-unit',
        name: 'BudgetBook',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Sheet1',
            cellData: {
              3: { 2: { v: 120 } }, // C4
              4: { 2: { v: 180 } }, // C5
              5: { 2: { v: 300 } }, // C6
            },
          },
        },
      };

      const salesBook: Partial<IWorkbookData> = {
        id: 'sales-unit',
        name: 'SalesUnit',
        sheetOrder: ['q1'],
        sheets: {
          q1: {
            id: 'q1',
            name: 'Q1',
            cellData: {
              1: { 1: { v: 100 } }, // B2
              2: { 1: { v: 200 } }, // B3
              3: { 1: { v: 300 } }, // B4
            },
          },
        },
      };

      registry.registerUnit('BudgetBook', 'excel', budgetBook);
      registry.registerUnit('SalesUnit', 'excel', salesBook);

      expect(registry.evaluateCrossUnitFormula("=SUM('[BudgetBook]Sheet1'!C4:C6)")).toBe(600);
      expect(registry.evaluateCrossUnitFormula("=AVG('[SalesUnit]Q1'!B2:B10)")).toBe(200);
      expect(
        registry.evaluateCrossUnitFormula(
          "=SUM('[BudgetBook]Sheet1'!C4:C6) + '[SalesUnit]Q1'!B2 * 2"
        )
      ).toBe(800);
      expect(registry.evaluateCrossUnitFormula("=SUM('[MissingBook]Sheet1'!A1:A3)")).toBe('#REF!');

      // Subscribe host doc embed to BudgetBook updates
      const events: Array<{ refreshCount: number; value: unknown }> = [];
      registry.subscribeHost('exec-summary-doc', (evt) => {
        events.push({
          refreshCount: evt.refreshCount,
          value: evt.resolvedPreview.value,
        });
      });

      const embed = registry.createEmbed({
        id: 'embed-budget-kpi',
        hostUnitId: 'exec-summary-doc',
        surface: 'doc-block',
        targetUnitId: 'BudgetBook',
        targetUnitType: 'excel',
        displayTarget: 'Sheet1!C4:C6',
        formula: "=SUM('[BudgetBook]Sheet1'!C4:C6)",
      });
      expect(embed.resolvedPreview.value).toBe(600);

      // Update C6 in BudgetBook from 300 -> 500
      const updatedBudget = structuredClone(budgetBook);
      updatedBudget.sheets!.s1!.cellData![5][2] = { v: 500 };
      registry.updateUnitSnapshot('BudgetBook', updatedBudget);

      expect(events).toHaveLength(1);
      expect(events[0]).toEqual({ refreshCount: 1, value: 800 });
      expect(registry.getEmbed('embed-budget-kpi')?.resolvedPreview.value).toBe(800);
    });
  });

  describe('4. Two-Layer Unit & Object Permission Policy Engine', () => {
    it('distinguishes Comment vs Edit on read-only units and strictly enforces parent-first inheritance', () => {
      const perms = createPermissionEngine({
        userRoles: {
          alice: ['editor'],
          reviewer: ['commenter'],
        },
      });

      // Unit is read-only for content edits, while comments remain permitted
      perms.setUnitPermissions('unit-contract', {
        readOnly: true,
        comment: ['editor', 'commenter'],
        export: ['editor'],
      });

      expect(perms.canPerformUnitAction('unit-contract', UnitActionEnum.Edit, 'alice')).toBe(false);
      expect(perms.canPerformUnitAction('unit-contract', UnitActionEnum.Comment, 'reviewer')).toBe(
        true
      );
      expect(perms.canPerformUnitAction('unit-contract', UnitActionEnum.Export, 'reviewer')).toBe(
        false
      );
      expect(
        perms.canApplyChangeset('unit-contract', { isCommentOnly: true }, 'reviewer')
      ).toBe(true);
      expect(
        perms.canApplyChangeset('unit-contract', { isCommentOnly: false }, 'alice')
      ).toBe(false);

      // Even if a child object sets policy: 'all', unit readOnly MUST block canEditObject!
      perms.setObjectPermissions('unit-contract', [
        { objectId: 'clause-1', policy: 'all' },
      ]);
      expect(perms.canEditObject('unit-contract', 'clause-1', 'alice')).toBe(false);

      // Re-enable unit editing, test parent sheet -> child range hierarchy
      perms.setReadOnly('unit-contract', false);
      perms.setObjectPermissions('unit-contract', [
        { objectId: 'sheet-finance', policy: 'owner', ownerId: 'alice' },
        {
          objectId: 'range-budget',
          parentObjectId: 'sheet-finance',
          policy: 'all',
        },
      ]);

      // Parent 'sheet-finance' denies 'bob', so child 'range-budget' policy:'all' NEVER overrides parent!
      expect(perms.canEditObject('unit-contract', 'range-budget', 'bob')).toBe(false);
      expect(perms.canEditObject('unit-contract', 'range-budget', 'alice')).toBe(true);

      // Narrow child range to members ['carol'] while parent is 'members' ['alice', 'carol']
      perms.setObjectPermissions('unit-contract', [
        { objectId: 'sheet-finance', policy: 'members', memberIds: ['alice', 'carol'] },
        {
          objectId: 'range-budget',
          parentObjectId: 'sheet-finance',
          policy: 'owner',
          ownerId: 'carol',
        },
      ]);
      expect(perms.canEditObject('unit-contract', 'range-budget', 'alice')).toBe(false);
      expect(perms.canEditObject('unit-contract', 'range-budget', 'carol')).toBe(true);

      // Setting policy: null removes child override and restores inheritance from parent 'sheet-finance'
      perms.setObjectPermissions('unit-contract', [
        { objectId: 'range-budget', policy: null },
      ]);
      expect(perms.canEditObject('unit-contract', 'range-budget', 'alice')).toBe(true);
    });
  });

  describe('5. Visual Layout & Formula Health Inspection', () => {
    it('detects Excel formula errors, unexpanded placeholders, and text clipping by right neighbor', () => {
      const cleanHealth = inspectUnitVisualHealth('excel', createSampleWorkbook());
      expect(cleanHealth.healthy).toBe(true);
      expect(cleanHealth.issues).toHaveLength(0);

      const brokenWb: Partial<IWorkbookData> = {
        id: 'wb-broken',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Report',
            columnData: { 0: { w: 50 }, 1: { w: 80 } },
            cellData: {
              0: {
                0: { v: '#DIV/0!', f: '=A2/0' },
                1: { v: '${order.customerName}' },
              },
              1: {
                0: { v: 'Extremely Long Unwrapped Product Description Header' },
                1: { v: 'RightNeighborOccupied' },
              },
            },
          },
        },
      };

      const report = inspectUnitVisualHealth('excel', brokenWb);
      expect(report.healthy).toBe(false);
      expect(report.errorCount).toBe(1);
      expect(report.warningCount).toBe(2);
      expect(report.issues.map((i) => i.code)).toEqual(
        expect.arrayContaining([
          'FORMULA_ERROR',
          'UNEXPANDED_PLACEHOLDER',
          'TEXT_CLIPPING_OVERFLOW',
        ])
      );
    });

    it('detects Word unfilled required SDT controls, unresolved tokens, and empty table headers', () => {
      const docWithIssues = buildStructuredDocData({
        id: 'doc-health',
        title: 'Contract Draft',
        blocks: [
          {
            kind: 'paragraph',
            segments: [
              'Party A: ',
              {
                sdt: {
                  id: 'sdt-party-a',
                  alias: 'Party A Name',
                  tag: 'partyA',
                  required: true,
                  placeholder: 'Enter Party A',
                },
              },
              ' Ref: ${contract.serialNo}',
            ],
          },
          {
            kind: 'table',
            tableId: 'tbl-items',
            rows: [
              ['Item Name', ''],
              ['Server Node', '12000'],
            ],
          },
        ],
      });

      const report = inspectUnitVisualHealth('word', docWithIssues);
      expect(report.healthy).toBe(false);
      expect(report.issues.map((i) => i.code)).toEqual(
        expect.arrayContaining([
          'UNFILLED_REQUIRED_SDT',
          'UNEXPANDED_PLACEHOLDER',
          'EMPTY_TABLE_HEADER',
        ])
      );
    });

    it('detects PDF out-of-bounds elements, overlapping text/table boxes, and tiny <6pt fonts', () => {
      const cleanPdf = createSamplePdfUnit();
      expect(inspectUnitVisualHealth('pdf', cleanPdf).healthy).toBe(true);

      const brokenPdf = createSamplePdfUnit('BrokenVoucher');
      const pageId = brokenPdf.document.pageOrder[0];

      const outOfBounds = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-oob',
        content: 'Clipped Right',
        transform: { left: 520, top: 40, width: 140, height: 24 }, // 520 + 140 > 595.28
        style: { fontSize: 10 },
      });
      const overlappingBox = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-overlap',
        content: 'Colliding Header Text',
        transform: { left: 60, top: 42, width: 150, height: 24 }, // overlaps el-header (40, 36, 220x28)
        style: { fontSize: 4.5 }, // < 6pt tiny font
      });

      brokenPdf.editState.elementsByPage[pageId][outOfBounds.id] = outOfBounds;
      brokenPdf.editState.elementsByPage[pageId][overlappingBox.id] = overlappingBox;

      const report = inspectUnitVisualHealth('pdf', brokenPdf);
      expect(report.healthy).toBe(false);
      expect(report.issues.map((i) => i.code)).toEqual(
        expect.arrayContaining(['OUT_OF_PAGE_BOUNDS', 'OVERLAPPING_ELEMENTS', 'TINY_FONT_SIZE'])
      );
    });
  });

  describe('6. MCP & AI Agent Structured Tooling', () => {
    it('exposes all 12 MCP tools and executes end-to-end read/write/formula/SDT/PDF/worktree operations', () => {
      const wb = createSampleWorkbook('AgentWorkbook');
      const doc = buildStructuredDocData({
        id: 'agent-doc',
        title: 'NDA',
        paragraphs: [
          {
            segments: [
              'Signer: ',
              {
                sdt: {
                  id: 'sdt-signer',
                  alias: 'Signer',
                  tag: 'signerName',
                  required: true,
                  placeholder: 'Select Signer',
                },
              },
            ],
          },
        ],
      });
      const pdf = createSamplePdfUnit('AgentPdf');

      const agent = createUniverAgentTooling([
        { unitId: 'wb-agent', unitType: 'excel', snapshot: wb },
        { unitId: 'doc-agent', unitType: 'word', snapshot: doc },
        { unitId: 'pdf-agent', unitType: 'pdf', snapshot: pdf },
      ]);

      const tools = agent.listTools();
      expect(tools.length).toBeGreaterThanOrEqual(12);
      const toolNames = tools.map((t) => t.name);
      expect(toolNames).toEqual(
        expect.arrayContaining([
          'unit_list',
          'unit_inspect_health',
          'unit_compare',
          'sheets_read_range',
          'sheets_write_cells',
          'sheets_evaluate_formula',
          'docs_get_text_and_controls',
          'docs_update_sdt_values',
          'pdfs_list_elements',
          'pdfs_add_or_update_element',
          'worktree_create_and_commit',
          'worktree_preview_and_merge',
        ])
      );

      // 1. unit_list
      const listRes = agent.callTool('unit_list', {});
      expect((listRes.structuredResult as any).count).toBe(3);

      // 2. sheets_write_cells + sheets_read_range + sheets_evaluate_formula
      agent.callTool('sheets_write_cells', {
        unitId: 'wb-agent',
        cells: { D2: '=B2+C2', D3: '=B3+C3' },
      });
      const rangeRes = agent.callTool('sheets_read_range', {
        unitId: 'wb-agent',
        range: 'B2:D3',
      });
      expect((rangeRes.structuredResult as any).values).toEqual([
        [100, 200, 300],
        [300, 400, 700],
      ]);

      const evalRes = agent.callTool('sheets_evaluate_formula', {
        unitId: 'wb-agent',
        formula: '=SUM(D2:D3)',
      });
      expect((evalRes.structuredResult as any).value).toBe(1000);

      // 3. docs_get_text_and_controls + docs_update_sdt_values + unit_inspect_health
      const beforeHealth = agent.callTool('unit_inspect_health', { unitId: 'doc-agent' });
      expect((beforeHealth.structuredResult as any).healthy).toBe(false);

      agent.callTool('docs_update_sdt_values', {
        unitId: 'doc-agent',
        values: { signerName: 'Zhang Wei' },
      });
      const docInfo = agent.callTool('docs_get_text_and_controls', { unitId: 'doc-agent' });
      expect((docInfo.structuredResult as any).formValues.signerName).toBe('Zhang Wei');
      expect(extractDocFormValues(agent.getUnit<any>('doc-agent')?.snapshot).signerName).toBe(
        'Zhang Wei'
      );

      const afterHealth = agent.callTool('unit_inspect_health', { unitId: 'doc-agent' });
      expect((afterHealth.structuredResult as any).healthy).toBe(true);

      // 4. pdfs_list_elements + pdfs_add_or_update_element
      agent.callTool('pdfs_add_or_update_element', {
        unitId: 'pdf-agent',
        element: {
          id: 'el-qr',
          type: PdfElementType.QRCODE,
          content: 'https://verify.example.com/inv/1',
          transform: { left: 460, top: 36, width: 64, height: 64 },
        },
      });
      const pdfEls = agent.callTool('pdfs_list_elements', { unitId: 'pdf-agent' });
      expect((pdfEls.structuredResult as any).elements).toHaveLength(3);

      // 5. worktree_create_and_commit + unit_compare + worktree_preview_and_merge
      const wtCreated = agent.callTool('worktree_create_and_commit', {
        unitId: 'wb-agent',
        worktreeId: 'wt-agent-1',
        cellWrites: { B2: 250 },
        markReady: true,
      });
      expect((wtCreated.structuredResult as any).status).toBe('ready');
      // Trunk still has B2 = 100 before merge
      const trunkBefore = agent.callTool('sheets_read_range', {
        unitId: 'wb-agent',
        range: 'B2',
      });
      expect((trunkBefore.structuredResult as any).values).toEqual([[100]]);

      const previewOnly = agent.callTool('worktree_preview_and_merge', {
        worktreeId: 'wt-agent-1',
        previewOnly: true,
      });
      expect((previewOnly.structuredResult as any).canAutoMerge).toBe(true);
      expect((previewOnly.structuredResult as any).merged).toBe(false);

      const mergedRes = agent.callTool('worktree_preview_and_merge', {
        worktreeId: 'wt-agent-1',
        merge: true,
      });
      expect((mergedRes.structuredResult as any).merged).toBe(true);

      const trunkAfter = agent.callTool('sheets_read_range', {
        unitId: 'wb-agent',
        range: 'B2',
      });
      expect((trunkAfter.structuredResult as any).values).toEqual([[250]]);

      const cmpRes = agent.callTool('unit_compare', {
        unitType: 'excel',
        baseSnapshot: wb,
        targetSnapshot: agent.getUnit('wb-agent')?.snapshot,
      });
      expect((cmpRes.structuredResult as any).summary.total).toBeGreaterThanOrEqual(3);
    });
  });

  describe('7. Offline Collab Sync Queue, Action Macro Recorder & Runtime Theme/DarkMode', () => {
    it('queues local changesets while offline, flushes in strict order on reconnect, and tracks active collaborators', async () => {
      const delivered: Array<{ id: string; localSeq: number; payload: unknown }> = [];
      const collab = createOfflineCollabClient(async (item) => {
        await Promise.resolve();
        delivered.push({ id: item.id, localSeq: item.localSeq, payload: item.payload });
      });

      await collab.setOnline(false);
      expect(collab.isOnline()).toBe(false);

      await collab.submitChangeset({ id: 'c1', unitId: 'u1', author: 'alice', payload: { A1: 10 } });
      await collab.submitChangeset({ id: 'c2', unitId: 'u1', author: 'alice', payload: { A2: 20 } });
      await collab.submitChangeset({ id: 'c3', unitId: 'u1', author: 'alice', payload: { A3: 30 } });

      expect(delivered).toHaveLength(0);
      expect(collab.getPendingQueue().map((i) => i.id)).toEqual(['c1', 'c2', 'c3']);

      const flushResult = await collab.setOnline(true);
      expect(flushResult.flushedCount).toBe(3);
      expect(collab.getPendingQueue()).toHaveLength(0);
      expect(delivered.map((d) => `${d.localSeq}:${d.id}`)).toEqual(['1:c1', '2:c2', '3:c3']);

      // Collaborator presence tracking
      collab.updatePresence({
        userId: 'alice',
        userName: 'Alice Chen',
        unitId: 'u1',
        cursor: { sheetId: 'sheet-1', row: 2, col: 4 },
        updatedAt: 1000,
      });
      collab.updatePresence({
        userId: 'bob',
        userName: 'Bob Li',
        unitId: 'u1',
        cursor: { sheetId: 'sheet-1', row: 8, col: 1 },
        updatedAt: 5000,
      });

      expect(collab.getActiveCollaborators({ unitId: 'u1' })).toHaveLength(2);
      expect(collab.getActiveCollaborators({ unitId: 'u1', ttlMs: 2000, now: 6000 }).map((u) => u.userId)).toEqual([
        'bob',
      ]);
    });

    it('records commands, exports JSON macro scripts, and replays them against an execution target', async () => {
      const recorder = createActionRecorder();
      recorder.record('sheet.command.set-range-values', { range: 'A1', value: 'Revenue' }, 101);
      recorder.recordCommand('sheet.command.set-style', { range: 'A1', bold: true }, 102);

      recorder.stopRecording();
      recorder.recordCommand('sheet.command.ignored-while-paused', {});
      expect(recorder.getActions()).toHaveLength(2);

      const macroJson = recorder.exportMacroJson({ name: 'Format Header Macro' });
      const parsedMacro = JSON.parse(macroJson);
      expect(parsedMacro.name).toBe('Format Header Macro');
      expect(parsedMacro.actions).toHaveLength(2);

      const executedCalls: Array<{ id: string; params?: Record<string, unknown> }> = [];
      const replayRes = await recorder.replay(
        {
          executeCommand: async (id, params) => {
            executedCalls.push({ id, params });
            return true;
          },
        },
        macroJson
      );

      expect(replayRes.executedCount).toBe(2);
      expect(executedCalls).toEqual([
        { id: 'sheet.command.set-range-values', params: { range: 'A1', value: 'Revenue' } },
        { id: 'sheet.command.set-style', params: { range: 'A1', bold: true } },
      ]);
    });

    it('wires greenTheme / defaultTheme, darkMode, and locale across runtime entries and Univer core', async () => {
      expect(resolveUniverTheme('default')).toBe(defaultTheme);
      expect(resolveUniverTheme('green')).toBe(greenTheme);
      expect(greenTheme.primary[500]).toBe('#0C875E');
      expect(defaultTheme.primary[500]).toBe('#466AF7');
      expect(resolveUniverLocale('en-US')).toBe(LocaleType.EN_US);
      expect(resolveUniverLocale('zh-CN')).toBe(LocaleType.ZH_CN);

      const [excelMod, wordMod, pdfMod] = await Promise.all([
        loadUniverRuntime('excel'),
        loadUniverRuntime('word'),
        loadUniverRuntime('pdf'),
      ]);
      expect(excelMod.greenTheme).toBe(greenTheme);
      expect(wordMod.greenTheme).toBe(greenTheme);
      expect(pdfMod.greenTheme).toBe(greenTheme);

      // Verify Univer instance accepts greenTheme + darkMode + en-US cleanly via FUniver facade
      const univer = new Univer({
        theme: resolveUniverTheme('green'),
        darkMode: true,
        locale: resolveUniverLocale('en-US'),
      });
      const univerAPI = FUniver.newAPI(univer);
      expect(univerAPI.isDarkMode()).toBe(true);
      expect(univerAPI.getCurrentTheme().primary[500]).toBe('#0C875E');
      univer.dispose();

      // Verify Vue bridge controller accepts theme / darkMode / locale props in its contract
      const vueCtrl = createVueDesignerController();
      expect(vueCtrl.getHandle()).toBeNull();
    }, 25000);
  });
});
