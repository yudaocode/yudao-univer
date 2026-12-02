import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  ICommandService,
  ILocalStorageService,
  LocaleService,
  type Plugin,
  type PluginCtor,
  Univer,
  type IWorkbookData,
} from '@univerjs/core';
import { FindReplaceService, IFindReplaceService, UniverFindReplacePlugin } from '@univerjs/find-replace';
import { UniverUIPlugin } from '@univerjs/ui';
import {
  buildStructuredDocData,
  IDocSdtService,
  insertCalloutIntoSnapshot,
  readDocTemplateMetadataFromSnapshot,
} from '@yudaocode/univer-docs';
import {
  createDefaultElement,
  createDefaultPdfUnitData,
  PdfElementType,
  type IPdfTableElement,
  type IPdfUnitData,
} from '@yudaocode/univer-pdfs';
import {
  IPdfsUIFeatureService,
  PdfsUIFeatureService,
  SetPdfInteractionModeOperation,
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
} from '@yudaocode/univer-pdfs-ui';
import { computeGs1Mod10CheckDigit } from '@yudaocode/univer-sheets';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  AgentReadOnlyGuardError,
  attachEmbedFacade,
  bindWorkbookToHtml,
  createAgentCollabRuntime,
  createEmbedRegistry,
  createPermissionEngine,
  FEmbed,
  formatUnitResourceRef,
  inspectUnitVisualHealth,
  parseUnitResourceRef,
  resetSharedEmbedRegistry,
  UnitActionEnum,
} from '../index';
import { mountWorkbook } from '../excel-entry';
import { mountPdf } from '../pdf-entry';
import { mountDoc } from '../word-entry';

function spyHeadlessRegisterPlugin() {
  const originalRegister = Univer.prototype.registerPlugin;
  const spy = vi
    .spyOn(Univer.prototype, 'registerPlugin')
    .mockImplementation(function (this: Univer, plugin: any, config?: any) {
      const pluginName = String(plugin?.pluginName ?? plugin?.name ?? 'unknown');

      if (plugin === UniverPdfsUIPlugin) {
        const injector = this.__getInjector();
        if (!injector.has(IPdfsUIFeatureService)) {
          injector.add([
            IPdfsUIFeatureService,
            { useFactory: () => new PdfsUIFeatureService(config?.features) },
          ]);
        }
        const cmdSvc = injector.get(ICommandService);
        cmdSvc.registerCommand(SetPdfInteractionModeOperation);
        cmdSvc.registerCommand(UpdatePdfUIFeaturesOperation);
        return;
      }

      if (plugin === UniverFindReplacePlugin) {
        const injector = this.__getInjector();
        if (!injector.has(IFindReplaceService)) {
          injector.add([IFindReplaceService, { useClass: FindReplaceService }]);
        }
        return;
      }

      if (plugin === UniverUIPlugin) {
        const injector = this.__getInjector();
        if (!injector.has(ILocalStorageService)) {
          const mem = new Map<string, unknown>();
          injector.add([
            ILocalStorageService,
            {
              useValue: {
                getItem: async <T>(k: string) => (mem.get(k) as T) ?? null,
                setItem: async <T>(k: string, v: T) => {
                  mem.set(k, v);
                  return v;
                },
                removeItem: async (k: string) => {
                  mem.delete(k);
                },
                clear: async () => {
                  mem.clear();
                },
                key: async (index: number) => Array.from(mem.keys())[index] ?? null,
                keys: async () => Array.from(mem.keys()),
                iterate: async <T, U>(
                  iteratee: (value: T, key: string, iterationNumber: number) => U
                ) => {
                  let last!: U;
                  let idx = 0;
                  for (const [k, v] of mem.entries()) {
                    last = iteratee(v as T, k, idx++);
                  }
                  return last;
                },
              },
            },
          ]);
        }
        return;
      }

      if (
        pluginName.includes('_UI_PLUGIN') ||
        pluginName.includes('UI_PLUGIN') ||
        pluginName.includes('CROSSHAIR') ||
        pluginName.includes('FIND_REPLACE')
      ) {
        return;
      }

      return originalRegister.call(this, plugin as PluginCtor<Plugin>, config);
    });
  return spy;
}

afterEach(() => {
  resetSharedEmbedRegistry();
  vi.restoreAllMocks();
});

describe('Runtime Bundle Round 3 Deep Audit Capabilities', () => {
  describe('1. Official FEmbed Facade, Canonical ResourceRefs, pdf-page Surface & Single-Active-Embed Invariant', () => {
    it('formats and strictly parses canonical #unit=...&type=sheet|doc|pdf ResourceRefs while rejecting unknown context keys', () => {
      const refSheet = formatUnitResourceRef({
        unitId: 'dept/finance 2026?q=4#v1',
        type: 'excel',
      });
      expect(refSheet).toBe('#unit=dept%2Ffinance%202026%3Fq%3D4%23v1&type=sheet');
      expect(parseUnitResourceRef(refSheet)).toEqual({
        unitId: 'dept/finance 2026?q=4#v1',
        type: 'sheet',
      });

      const refDoc = formatUnitResourceRef({ unitId: 'contract-01', type: 'doc' });
      expect(refDoc).toBe('#unit=contract-01&type=doc');
      expect(parseUnitResourceRef(refDoc)).toEqual({ unitId: 'contract-01', type: 'doc' });

      const refPdf = formatUnitResourceRef({ unitId: 'voucher-pdf', type: 'pdf' });
      expect(refPdf).toBe('#unit=voucher-pdf&type=pdf');
      expect(parseUnitResourceRef('#type=pdf&unit=voucher-pdf')).toEqual({
        unitId: 'voucher-pdf',
        type: 'pdf',
      });

      // Reject unknown context keys, duplicate keys, missing hash, or unsupported types
      expect(() =>
        parseUnitResourceRef('#unit=wb-1&type=sheet&displayTarget=Sheet1!A1')
      ).toThrow(/Unknown context key/);
      expect(() => parseUnitResourceRef('#unit=wb-1&type=sheet&page=2')).toThrow(
        /Unknown context key/
      );
      expect(() => parseUnitResourceRef('#unit=wb-1&unit=wb-2&type=sheet')).toThrow(/Duplicate/);
      expect(() => parseUnitResourceRef('unit=wb-1&type=sheet')).toThrow(/Invalid unit resource ref/);
      expect(() => parseUnitResourceRef('#unit=wb-1&type=slide')).toThrow(/Invalid unit type/);
      expect(() => parseUnitResourceRef('#unit=&type=doc')).toThrow(/cannot be empty/);
    });

    it('manages FEmbed lifecycle on pdf-page surface, separates displayTarget from transient local navigation, and enforces single-active + acyclic invariants', async () => {
      const registry = createEmbedRegistry();
      const loadedIds: string[] = [];

      const hostFacade = attachEmbedFacade(
        {
          getActivePdf: () => ({
            getId: () => 'pdf-host-1',
            getActivePage: () => ({ getId: () => 'page-cover' }),
          }),
        },
        registry,
        async ({ unitId, type }) => {
          loadedIds.push(`${type}:${unitId}`);
          const wbSnap: Partial<IWorkbookData> = {
            id: unitId,
            name: 'EmbeddedLedger',
            sheetOrder: ['s1', 's2'],
            sheets: {
              s1: {
                id: 's1',
                name: 'Summary',
                cellData: { 0: { 0: { v: 'Net Revenue' }, 1: { v: 128000 } } },
              },
              s2: {
                id: 's2',
                name: 'Detail',
                cellData: { 0: { 0: { v: 'Region' }, 1: { v: 'East' } } },
              },
            },
          };
          return { snapshot: wbSnap };
        }
      );

      // Missing pageId on 'pdf-page' surface must fail validation
      expect(() =>
        registry.createEmbed({
          hostUnitId: 'pdf-host-1',
          surface: 'pdf-page',
          resourceRef: '#unit=ledger-q4&type=sheet',
          rect: { left: 20, top: 30, width: 240, height: 140 },
        })
      ).toThrow(/pageId/);

      const embed = hostFacade.createEmbed({
        id: 'emb-pdf-sheet-1',
        surface: 'pdf-page',
        resourceRef: '#unit=ledger-q4&type=sheet',
        displayTarget: 'Summary!A1:B1',
        placement: { pageId: 'page-1', left: 36, top: 72, width: 320, height: 180 },
      });

      expect(embed).toBeInstanceOf(FEmbed);
      expect(embed.id).toBe('emb-pdf-sheet-1');
      expect(embed.resourceRef).toBe('#unit=ledger-q4&type=sheet');
      expect(embed.host).toEqual({
        unitId: 'pdf-host-1',
        surface: 'pdf-page',
        pageId: 'page-1',
        placement: { pageId: 'page-1', left: 36, top: 72, width: 320, height: 180 },
      });
      expect(embed.getDisplayTarget()).toBe('Summary!A1:B1');

      // Transient local child navigation MUST NOT overwrite persisted displayTarget or toJSON()
      embed.setLocalNavigation('Detail!A1:B10');
      expect(embed.getLocalNavigation()).toBe('Detail!A1:B10');
      expect(embed.getDisplayTarget()).toBe('Summary!A1:B1');
      expect(embed.toJSON().displayTarget).toBe('Summary!A1:B1');
      expect('localNavigation' in (embed.toJSON() as unknown as Record<string, unknown>)).toBe(false);

      // Async unit loading populates registry and resolves preview
      const loadedUnit = await embed.loadAsync();
      expect(loadedUnit.unitId).toBe('ledger-q4');
      expect(loadedIds).toEqual(['sheet:ledger-q4']);
      expect(embed.getPreview().grid).toEqual([['Net Revenue', 128000]]);

      // Update displayTarget, bounds, and placement
      embed.setDisplayTarget('Detail!B1');
      expect(embed.getDisplayTarget()).toBe('Detail!B1');
      expect(embed.getPreview().value).toBe('East');
      // Transient navigation remains independent
      expect(embed.getLocalNavigation()).toBe('Detail!A1:B10');

      embed.setBounds({ left: 48, top: 96, width: 400, height: 220 });
      expect(embed.getBounds()).toEqual({ left: 48, top: 96, width: 400, height: 220 });
      expect(embed.getPlacement()).toEqual({
        pageId: 'page-1',
        left: 48,
        top: 96,
        width: 400,
        height: 220,
      });

      embed.setPlacement({ pageId: 'page-2', left: 60, top: 80, width: 360, height: 200 });
      expect(embed.host.pageId).toBe('page-2');
      expect(embed.toJSON().placement).toEqual({
        pageId: 'page-2',
        left: 60,
        top: 80,
        width: 360,
        height: 200,
      });

      // Single-active-embed invariant: embedding 'ledger-q4' again while active MUST throw
      expect(() =>
        hostFacade.createEmbed({
          hostUnitId: 'another-doc-host',
          surface: 'doc-block',
          resourceRef: '#unit=ledger-q4&type=sheet',
        })
      ).toThrow(/Single-active-embed invariant violated/);

      // Self-embedding and cyclic embedding prevention
      expect(() =>
        hostFacade.createEmbed({
          hostUnitId: 'pdf-host-1',
          surface: 'pdf-page',
          resourceRef: '#unit=pdf-host-1&type=pdf',
          placement: { pageId: 'page-1', left: 10, top: 10, width: 100, height: 100 },
        })
      ).toThrow(/Self-embedding/);

      // Chain: doc-root -> pdf-host-1 -> ledger-q4; attempting ledger-q4 -> doc-root creates a 3-hop cycle!
      hostFacade.createEmbed({
        id: 'emb-root-to-pdf',
        hostUnitId: 'doc-root',
        surface: 'doc-block',
        resourceRef: '#unit=pdf-host-1&type=pdf',
      });
      expect(() =>
        hostFacade.createEmbed({
          hostUnitId: 'ledger-q4',
          surface: 'sheet-float',
          resourceRef: '#unit=doc-root&type=doc',
          bounds: { left: 10, top: 10, width: 200, height: 120 },
        })
      ).toThrow(/Cyclic embedding detected/);

      expect(hostFacade.listEmbeds()).toHaveLength(2);
      expect(hostFacade.getEmbed('emb-pdf-sheet-1')).toBe(embed);

      // Removing 'emb-pdf-sheet-1' releases the single-active-embed lock on 'ledger-q4'
      expect(embed.remove()).toBe(true);
      expect(embed.isRemoved()).toBe(true);
      expect(hostFacade.getEmbed('emb-pdf-sheet-1')).toBeUndefined();

      const reEmbedded = hostFacade.createEmbed({
        hostUnitId: 'another-doc-host',
        surface: 'doc-block',
        resourceRef: '#unit=ledger-q4&type=sheet',
      });
      expect(reEmbedded.getTargetUnitId()).toBe('ledger-q4');
    });

    it('attaches embed facade automatically across mountWorkbook, mountDoc, and mountPdf entries', async () => {
      spyHeadlessRegisterPlugin();
      const fakeContainer = {} as HTMLElement;
      const sharedRegistry = createEmbedRegistry();

      const wbHandle = mountWorkbook(fakeContainer, {
        snapshot: { id: 'wb-shared-child', name: 'KPI Sheet' },
        embedRegistry: sharedRegistry,
      });
      const docHandle = mountDoc(fakeContainer, {
        snapshot: buildStructuredDocData({
          id: 'doc-shared-child',
          title: 'Executive Brief',
          paragraphs: [{ segments: ['Executive Brief Clause'] }],
        }),
        embedRegistry: sharedRegistry,
      });
      const pdfHandle = mountPdf(fakeContainer, {
        snapshot: createDefaultPdfUnitData({ id: 'pdf-shared-host', name: 'Board Deck' }),
        embedRegistry: sharedRegistry,
        embedUnitLoader: async ({ unitId }) => {
          if (unitId === 'wb-shared-child') return { snapshot: wbHandle.getSnapshot() };
          if (unitId === 'doc-shared-child') return { snapshot: docHandle.getSnapshot() };
          throw new Error(`Unexpected unitId ${unitId}`);
        },
      });

      try {
        expect(typeof wbHandle.univerAPI.createEmbed).toBe('function');
        expect(typeof docHandle.univerAPI.createEmbed).toBe('function');
        expect(typeof pdfHandle.univerAPI.createEmbed).toBe('function');
        expect(typeof pdfHandle.univerAPI.loadUnitAsync).toBe('function');

        const pageId = pdfHandle.getSnapshot().document.pageOrder[0];
        const fEmbed = pdfHandle.univerAPI.createEmbed({
          resourceRef: formatUnitResourceRef({ unitId: 'wb-shared-child', type: 'sheet' }),
          surface: 'pdf-page',
          placement: { pageId, left: 40, top: 80, width: 260, height: 150 },
        });
        expect(fEmbed.host.unitId).toBe('pdf-shared-host');
        await fEmbed.loadAsync();
        expect(pdfHandle.univerAPI.listEmbeds('pdf-shared-host')).toHaveLength(1);

        const loadedDoc = await pdfHandle.univerAPI.loadUnitAsync('#unit=doc-shared-child&type=doc');
        expect(loadedDoc.unitType).toBe('word');
      } finally {
        pdfHandle.dispose();
        // Disposing host cleans up its active embeds in the shared registry
        expect(sharedRegistry.listEmbeds('pdf-shared-host')).toHaveLength(0);
        docHandle.dispose();
        wbHandle.dispose();
      }
    });
  });

  describe('2. Time-Expiring Share Grants, Password Gate, Watermark Policy & Changeset Authorization', () => {
    it('enforces expiresAt with fallbackRoleOnExpire (viewer | none), passwordVerifier unlock gate, and resolveEffectiveWatermark', () => {
      const perms = createPermissionEngine();

      // 1. Expiring collaborator/share grants
      perms.setUnitPolicy('unit-q4-plan', {
        ownerId: 'owner-root',
        grants: [
          {
            userId: 'contractor-viewer-fb',
            role: 'editor',
            expiresAt: '2026-12-01T12:00:00.000Z',
            fallbackRoleOnExpire: 'viewer',
          },
          {
            userId: 'temp-vendor-none-fb',
            role: 'commenter',
            expiresAt: 1_800_000_000_000,
            fallbackRoleOnExpire: 'none',
          },
        ],
        watermarkPolicy: {
          enforceOnView: true,
          enforceOnExport: true,
          enforceOnPrint: false,
          template: 'CONFIDENTIAL - {{userName}} ({{department}}) {{date}}',
        },
      });

      const beforeExpiry = Date.parse('2026-12-01T11:59:59.000Z');
      const afterExpiry = Date.parse('2026-12-01T12:00:00.000Z');

      // Before expiry: contractor is full editor
      expect(
        perms.canPerformUnitAction('unit-q4-plan', UnitActionEnum.View, 'contractor-viewer-fb', {
          now: beforeExpiry,
        })
      ).toBe(true);
      expect(
        perms.canPerformUnitAction('unit-q4-plan', UnitActionEnum.Edit, 'contractor-viewer-fb', {
          now: beforeExpiry,
        })
      ).toBe(true);

      // At/after expiry with fallbackRoleOnExpire === 'viewer': view stays true, edit & comment become false
      expect(
        perms.canPerformUnitAction('unit-q4-plan', UnitActionEnum.View, 'contractor-viewer-fb', {
          now: afterExpiry,
        })
      ).toBe(true);
      expect(
        perms.canPerformUnitAction('unit-q4-plan', UnitActionEnum.Edit, 'contractor-viewer-fb', {
          now: afterExpiry,
        })
      ).toBe(false);
      expect(
        perms.canPerformUnitAction('unit-q4-plan', UnitActionEnum.Comment, 'contractor-viewer-fb', {
          now: afterExpiry,
        })
      ).toBe(false);

      // Vendor with fallbackRoleOnExpire === 'none': loses even 'view' after expiresAt
      expect(
        perms.canPerformUnitAction('unit-q4-plan', UnitActionEnum.Comment, 'temp-vendor-none-fb', {
          now: 1_799_999_999_000,
        })
      ).toBe(true);
      expect(
        perms.canPerformUnitAction('unit-q4-plan', UnitActionEnum.View, 'temp-vendor-none-fb', {
          now: 1_800_000_000_000,
        })
      ).toBe(false);

      // Watermark resolution across view / export / print
      const viewWm = perms.resolveEffectiveWatermark('unit-q4-plan', UnitActionEnum.View, {
        userId: 'u-42',
        userName: 'Chen Lin',
        department: 'Audit',
        now: '2026-12-01T08:30:00.000Z',
      });
      expect(viewWm).toEqual({
        enforced: true,
        action: 'view',
        text: 'CONFIDENTIAL - Chen Lin (Audit) 2026-12-01',
        template: 'CONFIDENTIAL - {{userName}} ({{department}}) {{date}}',
      });
      expect(
        perms.resolveEffectiveWatermark('unit-q4-plan', UnitActionEnum.Export, {
          userName: 'Chen Lin',
          department: 'Audit',
          now: '2026-12-01T08:30:00.000Z',
        }).enforced
      ).toBe(true);
      expect(
        perms.resolveEffectiveWatermark('unit-q4-plan', UnitActionEnum.Print, {
          userName: 'Chen Lin',
        })
      ).toEqual({
        enforced: false,
        action: 'print',
        text: null,
        template: 'CONFIDENTIAL - {{userName}} ({{department}}) {{date}}',
      });

      // 2. Password-verified access gate
      perms.setUnitPolicy('unit-vault', {
        ownerId: 'vault-owner',
        requirePassword: true,
        passwordVerifier: (pw, ctx) => pw === `sec-${ctx.unitId}-2026`,
      });

      expect(perms.canPerformUnitAction('unit-vault', UnitActionEnum.View, 'auditor-1')).toBe(
        false
      );
      expect(
        perms.canPerformUnitAction('unit-vault', UnitActionEnum.View, 'auditor-1', {
          password: 'wrong-password',
        })
      ).toBe(false);
      // Stateless inline context password works for single check
      expect(
        perms.canPerformUnitAction('unit-vault', UnitActionEnum.View, 'auditor-1', {
          password: 'sec-unit-vault-2026',
        })
      ).toBe(true);
      // Session remains locked until unlockUnitWithPassword succeeds
      expect(perms.isUnitUnlocked('unit-vault', 'auditor-1')).toBe(false);
      expect(perms.unlockUnitWithPassword('unit-vault', 'auditor-1', 'bad')).toBe(false);
      expect(
        perms.unlockUnitWithPassword('unit-vault', 'auditor-1', 'sec-unit-vault-2026')
      ).toBe(true);
      expect(perms.canPerformUnitAction('unit-vault', UnitActionEnum.View, 'auditor-1')).toBe(true);
      // Owner bypasses share password gate
      expect(perms.canPerformUnitAction('unit-vault', UnitActionEnum.Edit, 'vault-owner')).toBe(
        true
      );
    });

    it('authorizes pure comment/annotation changesets for commenters (with author/owner check on update/delete) while requiring Edit + object permission for content mutations', () => {
      const perms = createPermissionEngine();
      perms.setUnitPolicy('doc-review-1', {
        ownerId: 'lead-counsel',
        collaborators: {
          'reviewer-1': { userId: 'reviewer-1', role: 'commenter', canComment: true, canEdit: false },
          'editor-bob': { userId: 'editor-bob', role: 'editor' },
          'viewer-sam': { userId: 'viewer-sam', role: 'viewer' },
        },
      });
      perms.setObjectPermissions('doc-review-1', [
        { objectId: 'clause-locked-counsel', policy: 'owner', ownerId: 'lead-counsel' },
        { objectId: 'clause-open', policy: 'all' },
      ]);

      // Commenter CAN add, reply, resolve, and update/delete their OWN comments/annotations
      expect(
        perms.authorizeChangesetSubmission(
          'doc-review-1',
          {
            operations: [
              { kind: 'comment:add', objectType: 'comment', objectId: 'c-1' },
              { kind: 'comment:reply', objectType: 'comment', objectId: 'c-1' },
              { kind: 'comment:resolve', objectType: 'comment', objectId: 'c-1' },
              {
                kind: 'comment:update',
                objectType: 'comment',
                objectId: 'c-1',
                targetAuthorId: 'reviewer-1',
              },
            ],
          },
          'reviewer-1'
        )
      ).toEqual({
        allowed: true,
        classification: 'comment-only',
      });

      // Commenter CANNOT update or delete another user's comment
      const crossAuthorDelete = perms.authorizeChangesetSubmission(
        'doc-review-1',
        {
          operations: [
            {
              kind: 'comment:delete',
              objectType: 'comment',
              objectId: 'c-other',
              targetAuthorId: 'editor-bob',
            },
          ],
        },
        'reviewer-1'
      );
      expect(crossAuthorDelete.allowed).toBe(false);
      expect(crossAuthorDelete.deniedOperationIndex).toBe(0);

      // Unit owner CAN delete another user's comment
      expect(
        perms.authorizeChangesetSubmission(
          'doc-review-1',
          {
            operations: [
              {
                kind: 'comment:delete',
                objectType: 'comment',
                objectId: 'c-other',
                targetAuthorId: 'editor-bob',
              },
            ],
          },
          'lead-counsel'
        ).allowed
      ).toBe(true);

      // Viewer CANNOT submit comment changesets
      expect(
        perms.authorizeChangesetSubmission(
          'doc-review-1',
          { operations: [{ kind: 'comment:add' }] },
          'viewer-sam'
        ).allowed
      ).toBe(false);

      // Commenter CANNOT smuggle a content edit inside a mixed comment+content changeset
      const smuggled = perms.authorizeChangesetSubmission(
        'doc-review-1',
        {
          operations: [
            { kind: 'comment:add', objectId: 'c-2' },
            { kind: 'doc:replace-text', objectType: 'clause', objectId: 'clause-open' },
          ],
        },
        'reviewer-1'
      );
      expect(smuggled.allowed).toBe(false);
      expect(smuggled.classification).toBe('mixed');
      expect(smuggled.deniedOperationIndex).toBe(1);

      // Editor CAN mutate open object, but is DENIED on owner-locked object!
      expect(
        perms.authorizeChangesetSubmission(
          'doc-review-1',
          {
            operations: [{ kind: 'doc:replace-text', objectId: 'clause-open' }],
          },
          'editor-bob'
        ).allowed
      ).toBe(true);

      const objDenied = perms.authorizeChangesetSubmission(
        'doc-review-1',
        {
          operations: [{ kind: 'doc:replace-text', objectId: 'clause-locked-counsel' }],
        },
        'editor-bob'
      );
      expect(objDenied.allowed).toBe(false);
      expect(objDenied.reason).toContain('clause-locked-counsel');
    });
  });

  describe('3. Agent Collaboration State Machine, PDF Visual Health Rules & bindWorkbookToHtml Re-export', () => {
    it('drives pull() / execute({ mode: read | write }) / commit() state transitions and preserves (sessionId, reqId) across retry without re-executing mutations', async () => {
      expect(typeof bindWorkbookToHtml).toBe('function');

      interface IAgentSheetModel {
        cells: Record<string, number | string>;
        tags: string[];
      }

      let serverRev = 3;
      let serverState: IAgentSheetModel = { cells: { A1: 100, B1: 200 }, tags: ['q1'] };
      const committedServerRequests: Array<{ sessionId: string; reqId: string; baseRevision: number }> = [];
      let nextTransportOutcome: 'retry' | 'confirmed' | 'conflict' = 'retry';

      const runtime = createAgentCollabRuntime<IAgentSheetModel, { cell: string; value: number }>({
        unitId: 'wb-agent-collab',
        sessionId: 'sess-agent-01',
        initialState: serverState,
        initialRevision: 3,
        fetchHead: async () => ({
          revision: serverRev,
          snapshot: structuredClone(serverState),
        }),
        submitCommit: async (req) => {
          if (nextTransportOutcome === 'retry') {
            return { status: 'retry', reason: '503 gateway timeout' };
          }
          if (nextTransportOutcome === 'conflict') {
            return { status: 'conflict', headRevision: serverRev, reason: 'Conflicting cell B1 edit' };
          }
          committedServerRequests.push({
            sessionId: req.sessionId,
            reqId: req.reqId,
            baseRevision: req.baseRevision,
          });
          serverRev += 1;
          serverState = structuredClone(req.snapshot);
          return { status: 'confirmed', revision: serverRev };
        },
      });

      expect(runtime.baseRevision).toBe(3);
      expect(runtime.knownHeadRevision).toBe(3);
      expect(runtime.pendingMutationCount).toBe(0);
      expect(runtime.awaitingChangeset).toBeNull();

      // 1. Clean commit -> 'nothing-to-commit'
      expect((await runtime.commit()).status).toBe('nothing-to-commit');

      // 2. Read-only execution succeeds when pure, and throws AgentReadOnlyGuardError on any mutation attempt
      const sum = runtime.execute({ mode: 'read' }, (ctx) => {
        return Number(ctx.state.cells.A1) + Number(ctx.state.cells.B1);
      });
      expect(sum).toBe(300);

      expect(() =>
        runtime.execute({ mode: 'read' }, (ctx) => {
          ctx.state.cells.A1 = 999;
        })
      ).toThrow(AgentReadOnlyGuardError);

      expect(() =>
        runtime.execute({ mode: 'read' }, (ctx) => {
          ctx.state.tags.push('illegal');
        })
      ).toThrow(AgentReadOnlyGuardError);

      expect(runtime.getSnapshot().cells.A1).toBe(100);
      expect(runtime.pendingMutationCount).toBe(0);

      // 3. Stale baseRevision behind knownHeadRevision -> 'pull-required', resolved by pull()
      runtime.execute({ mode: 'write' }, (ctx) => {
        ctx.mutate(
          (draft) => {
            draft.cells.A1 = 150;
          },
          { cell: 'A1', value: 150 }
        );
      });
      expect(runtime.pendingMutationCount).toBe(1);

      serverRev = 4;
      serverState = { cells: { A1: 110, B1: 200 }, tags: ['q1'] };
      runtime.notifyHeadRevision(4);
      expect(runtime.knownHeadRevision).toBe(4);

      const pullReqRes = await runtime.commit();
      expect(pullReqRes.status).toBe('pull-required');

      const pulled = await runtime.pull();
      expect(pulled.revision).toBe(4);
      expect(runtime.baseRevision).toBe(4);
      expect(runtime.knownHeadRevision).toBe(4);
      expect(runtime.pendingMutationCount).toBe(0);
      expect(runtime.getSnapshot().cells.A1).toBe(110);

      // 4. Write -> transient 'retry' -> idempotent 'confirmed' preserving (sessionId, reqId) WITHOUT re-running writeFn!
      let writeExecutionCount = 0;
      runtime.execute({ mode: 'write' }, (ctx) => {
        writeExecutionCount += 1;
        ctx.mutate(
          (draft) => {
            draft.cells.C1 = Number(draft.cells.A1) + Number(draft.cells.B1);
          },
          { cell: 'C1', value: 310 }
        );
      });
      expect(writeExecutionCount).toBe(1);
      expect(runtime.pendingMutationCount).toBe(1);

      nextTransportOutcome = 'retry';
      const firstAttempt = await runtime.commit();
      expect(firstAttempt.status).toBe('retry');
      expect(firstAttempt.sessionId).toBe('sess-agent-01');
      expect(firstAttempt.reqId).toBeTruthy();
      expect(runtime.awaitingChangeset?.reqId).toBe(firstAttempt.reqId);
      expect(runtime.pendingMutationCount).toBe(1);

      nextTransportOutcome = 'confirmed';
      const retryAttempt = await runtime.commit();
      expect(retryAttempt.status).toBe('confirmed');
      expect(retryAttempt.sessionId).toBe('sess-agent-01');
      expect(retryAttempt.reqId).toBe(firstAttempt.reqId);
      expect(retryAttempt.confirmedRevision).toBe(5);
      // Write callback was NEVER re-executed during retry!
      expect(writeExecutionCount).toBe(1);
      expect(committedServerRequests).toEqual([
        { sessionId: 'sess-agent-01', reqId: firstAttempt.reqId!, baseRevision: 4 },
      ]);
      expect(runtime.baseRevision).toBe(5);
      expect(runtime.knownHeadRevision).toBe(5);
      expect(runtime.pendingMutationCount).toBe(0);
      expect(runtime.awaitingChangeset).toBeNull();

      // Immediate repeat commit is idempotent ('nothing-to-commit')
      expect((await runtime.commit()).status).toBe('nothing-to-commit');

      // 5. Concurrent server conflict -> 'conflict' and advances knownHeadRevision
      runtime.execute({ mode: 'write' }, (ctx) => {
        ctx.state.cells.B1 = 888;
      });
      serverRev = 6;
      nextTransportOutcome = 'conflict';
      const conflictRes = await runtime.commit();
      expect(conflictRes.status).toBe('conflict');
      expect(runtime.knownHeadRevision).toBe(6);
      expect(runtime.awaitingChangeset).toBeNull();
    });

    it('flags EMPTY_TABLE_HEADER, INVALID_BARCODE_PAYLOAD across strict symbologies, and DUPLICATE_FORM_FIELD_KEY on incompatible form types', () => {
      const pdf = createDefaultPdfUnitData({ id: 'pdf-r3-health', name: 'HealthCheckR3' });
      const pageId = pdf.document.pageOrder[0];

      // Table 1: showHead enabled (default) with a blank column header -> EMPTY_TABLE_HEADER
      const blankHeadTable: IPdfTableElement = {
        id: 'tbl-blank-header',
        type: PdfElementType.TABLE,
        transform: { left: 30, top: 30, width: 300, height: 80 },
        columns: [
          { id: 'c1', header: 'Item', field: 'item', widthRatio: 2 },
          { id: 'c2', header: '   ', field: 'amount', widthRatio: 1 },
        ],
        rows: [['Cloud', '500']],
      };

      // Table 2: showHead: false with blank column header -> MUST NOT trigger EMPTY_TABLE_HEADER
      const headlessTable = {
        id: 'tbl-headless-ok',
        type: PdfElementType.TABLE,
        showHead: false,
        transform: { left: 30, top: 130, width: 300, height: 60 },
        columns: [
          { id: 'c1', header: '', field: 'k', widthRatio: 1 },
          { id: 'c2', header: '', field: 'v', widthRatio: 1 },
        ],
        rows: [['Key', 'Value']],
      } as unknown as IPdfTableElement;

      // Barcodes: invalid EAN13 (bad check digit), invalid EAN8 (alpha), invalid UPCA, invalid UPCE, invalid ITF14, invalid NW7, plus valid EAN13 & NW7
      const validEan12 = '690123456789';
      const validEan13 = `${validEan12}${computeGs1Mod10CheckDigit(validEan12)}`;
      const badEan13 = `${validEan12}${(computeGs1Mod10CheckDigit(validEan12) + 1) % 10}`;

      const bcValidEan13 = createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-valid-ean13',
        barcodeFormat: 'EAN13',
        content: validEan13,
        transform: { left: 360, top: 30, width: 160, height: 40 },
      });
      const bcBadEan13 = createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-bad-ean13',
        barcodeFormat: 'EAN13',
        content: badEan13,
        transform: { left: 360, top: 80, width: 160, height: 40 },
      });
      const bcBadEan8 = createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-bad-ean8',
        barcodeFormat: 'EAN8',
        content: '12AB5678',
        transform: { left: 360, top: 130, width: 160, height: 40 },
      });
      const bcBadUpca = createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-bad-upca',
        barcodeFormat: 'UPCA',
        content: '12345',
        transform: { left: 360, top: 180, width: 160, height: 40 },
      });
      const bcBadUpce = createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-bad-upce',
        barcodeFormat: 'upce',
        content: '9123456', // invalid number system 9
        transform: { left: 360, top: 230, width: 160, height: 40 },
      });
      const bcBadItf14 = createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-bad-itf14',
        barcodeFormat: 'ITF14',
        content: '123456789012X4',
        transform: { left: 360, top: 280, width: 160, height: 40 },
      });
      const bcBadNw7 = createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-bad-nw7',
        barcodeFormat: 'codabar',
        content: 'A123#INVALID#B',
        transform: { left: 360, top: 330, width: 160, height: 40 },
      });
      const bcValidNw7 = createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-valid-nw7',
        barcodeFormat: 'nw7',
        content: 'A12345-67B',
        transform: { left: 360, top: 380, width: 160, height: 40 },
      });

      // Interactive form fields: incompatible TEXT vs CHECKBOX sharing 'agreeTerms', plus compatible TEXT + TEXT sharing 'mirrorCode'
      const formTextConflict = createDefaultElement(PdfElementType.TEXT, {
        id: 'fld-agree-text',
        fieldKey: 'agreeTerms',
        content: 'Yes',
        transform: { left: 30, top: 220, width: 140, height: 24 },
      });
      const formCheckboxConflict = createDefaultElement(PdfElementType.CHECKBOX, {
        id: 'fld-agree-check',
        formFieldName: 'agreeTerms',
        label: 'Agree',
        checked: true,
        transform: { left: 30, top: 260, width: 140, height: 24 },
      });
      const formTextMirror1 = createDefaultElement(PdfElementType.TEXT, {
        id: 'fld-mirror-1',
        fieldKey: 'mirrorCode',
        content: 'M-01',
        transform: { left: 30, top: 300, width: 140, height: 24 },
      });
      const formTextMirror2 = createDefaultElement(PdfElementType.TEXT, {
        id: 'fld-mirror-2',
        fieldKey: 'mirrorCode',
        content: 'M-01',
        transform: { left: 30, top: 340, width: 140, height: 24 },
      });

      pdf.editState.elementsByPage[pageId] = {
        [blankHeadTable.id]: blankHeadTable,
        [headlessTable.id]: headlessTable,
        [bcValidEan13.id]: bcValidEan13,
        [bcBadEan13.id]: bcBadEan13,
        [bcBadEan8.id]: bcBadEan8,
        [bcBadUpca.id]: bcBadUpca,
        [bcBadUpce.id]: bcBadUpce,
        [bcBadItf14.id]: bcBadItf14,
        [bcBadNw7.id]: bcBadNw7,
        [bcValidNw7.id]: bcValidNw7,
        [formTextConflict.id]: formTextConflict,
        [formCheckboxConflict.id]: formCheckboxConflict,
        [formTextMirror1.id]: formTextMirror1,
        [formTextMirror2.id]: formTextMirror2,
      };

      const report = inspectUnitVisualHealth('pdf', pdf);
      expect(report.healthy).toBe(false);

      const emptyHeaders = report.issues.filter((i) => i.code === 'EMPTY_TABLE_HEADER');
      expect(emptyHeaders.map((i) => i.location.elementId)).toEqual(['tbl-blank-header']);

      const barcodeIssues = report.issues.filter((i) => i.code === 'INVALID_BARCODE_PAYLOAD');
      expect(barcodeIssues.map((i) => i.location.elementId)).toEqual([
        'bc-bad-ean13',
        'bc-bad-ean8',
        'bc-bad-upca',
        'bc-bad-upce',
        'bc-bad-itf14',
        'bc-bad-nw7',
      ]);

      const dupFormIssues = report.issues.filter((i) => i.code === 'DUPLICATE_FORM_FIELD_KEY');
      expect(dupFormIssues).toHaveLength(1);
      expect(dupFormIssues[0].location).toMatchObject({
        pageId,
        elementId: 'fld-agree-check',
        otherElementId: 'fld-agree-text',
        fieldKey: 'agreeTerms',
      });
    });
  });

  describe('4. word-entry.ts Locale Hygiene, exportDocToMarkdown Delegation & Locked/TrackChanges Find-Replace', () => {
    it('eliminates duplicate @univerjs/docs-ui/locale/zh-CN import, merges zh-CN & en-US cleanly, and delegates Markdown export to exportDocToMarkdown', async () => {
      const wordEntrySrc = readFileSync(resolve(__dirname, '../word-entry.ts'), 'utf8');
      const zhCnImportMatches =
        wordEntrySrc.match(/from\s+['"]@univerjs\/docs-ui\/locale\/zh-CN['"]/g) ?? [];
      expect(zhCnImportMatches).toHaveLength(1);
      expect(wordEntrySrc).toContain('exportDocToMarkdown(rawSnapshot, data)');

      spyHeadlessRegisterPlugin();
      const fakeContainer = {} as HTMLElement;

      const baseDoc = buildStructuredDocData({
        id: 'doc-md-r3',
        title: 'SLA Document',
        blocks: [
          {
            kind: 'paragraph',
            segments: ['Service Level Schedule'],
            paragraphStyle: { namedStyleType: 2 },
          },
          {
            kind: 'paragraph',
            segments: ['Guaranteed ', { text: '99.99%', style: { bl: 1 } }, ' availability.'],
          },
        ],
      });
      const withCallout = insertCalloutIntoSnapshot(baseDoc, {
        preset: 'warning',
        title: 'SLA Notice',
        text: 'Scheduled maintenance windows require 48h notice.',
      });

      const zhHandle = mountDoc(fakeContainer, {
        snapshot: withCallout?.snapshot ?? baseDoc,
        locale: 'zh-CN',
      });
      const enHandle = mountDoc(fakeContainer, {
        snapshot: baseDoc,
        locale: 'en-US',
      });

      try {
        const zhLocaleSvc = zhHandle.univer.__getInjector().get(LocaleService);
        const enLocaleSvc = enHandle.univer.__getInjector().get(LocaleService);
        expect(zhLocaleSvc.getCurrentLocale()).toBe('zhCN');
        expect(enLocaleSvc.getCurrentLocale()).toBe('enUS');

        const md = (await zhHandle.exportFile({ format: 'markdown' })) as string;
        expect(md).toContain('## Service Level Schedule');
        expect(md).toContain('**99.99%**');
        expect(md).toContain('> [!WARNING]');
      } finally {
        zhHandle.dispose();
        enHandle.dispose();
      }
    });

    it('protects contentLocked SDT controls and records track-changes revisions in RuntimeDocsFindModel.replace', async () => {
      spyHeadlessRegisterPlugin();
      const fakeContainer = {} as HTMLElement;

      const contractDoc = buildStructuredDocData({
        id: 'doc-find-lock-track',
        title: 'Software Delivery Contract',
        paragraphs: [
          {
            segments: [
              'Locked Clause: ',
              {
                sdt: {
                  id: 'sdt-locked-party',
                  alias: 'Locked Party',
                  tag: 'lockedParty',
                  lock: 'contentLocked',
                },
                value: 'AcmeCorp',
              },
            ],
          },
          {
            segments: ['Editable Clause: AcmeCorp agrees to deliver software to Client.'],
          },
          {
            segments: ['Secondary Clause: AcmeCorp retains background IP.'],
          },
        ],
      });

      const handle = mountDoc(fakeContainer, {
        snapshot: contractDoc,
        locale: 'zh-CN',
      });

      try {
        const injector = handle.univer.__getInjector();
        const findReplaceService = injector.get(IFindReplaceService);
        const sdtService = injector.get(IDocSdtService);
        const provider = Array.from(findReplaceService.getProviders())[0];

        const query = {
          findString: 'AcmeCorp',
          caseSensitive: true,
          matchesTheWholeWord: true,
          matchesTheWholeCell: false,
          replaceRevealed: true,
          findBy: 'value' as any,
          findDirection: 'row' as any,
          findScope: 'unit' as any,
        };

        const [model] = await provider.find(query);
        const initialMatches = model.getMatches();
        expect(initialMatches).toHaveLength(3);
        expect(initialMatches[0].replaceable).toBe(false);
        expect(initialMatches[1].replaceable).toBe(true);
        expect(initialMatches[2].replaceable).toBe(true);

        // Match 0 is inside contentLocked SDT -> replace() MUST return false and preserve locked 'AcmeCorp'
        expect(await model.replace('NewVendor')).toBe(false);
        expect(handle.getSnapshot().body?.dataStream).toContain('Locked Clause: AcmeCorp');

        // Move to Match 1 (unlocked) -> single replace() updates ONLY Match 1, keeping Match 0 & Match 2 intact
        model.moveToNextMatch({ noFocus: true });
        expect(await model.replace('BetaCloud')).toBe(true);
        const streamAfterFirst = handle.getSnapshot().body?.dataStream ?? '';
        expect(streamAfterFirst).toContain('Locked Clause: AcmeCorp');
        expect(streamAfterFirst).toContain('Editable Clause: BetaCloud agrees');
        expect(streamAfterFirst).toContain('Secondary Clause: AcmeCorp retains');

        // Enable Track Changes -> replacing Match 2 MUST record delete + insert revisions instead of silent overwrite
        const prevMeta = sdtService.getTemplateMetadata(handle.unitId);
        sdtService.setTemplateMetadata(handle.unitId, {
          ...prevMeta,
          trackChangesEnabled: true,
          trackAuthor: 'LegalReviewer',
        });

        const [trackedModel] = await provider.find(query);
        expect(trackedModel.getMatches()).toHaveLength(2); // Match 0 (locked) + Match 2 (unlocked)
        trackedModel.moveToNextMatch({ noFocus: true });
        expect(await trackedModel.replace('GammaTech')).toBe(true);

        const trackedMeta = sdtService.getTemplateMetadata(handle.unitId);
        const snapMeta = readDocTemplateMetadataFromSnapshot(handle.getSnapshot());
        expect(trackedMeta.revisions?.length).toBeGreaterThanOrEqual(2);
        expect(snapMeta.revisions?.map((r) => r.type)).toEqual(
          expect.arrayContaining(['delete', 'insert'])
        );
        expect(
          snapMeta.revisions?.find((r) => r.type === 'delete')?.text
        ).toBe('AcmeCorp');
        expect(
          snapMeta.revisions?.find((r) => r.type === 'insert')?.text
        ).toBe('GammaTech');
      } finally {
        handle.dispose();
      }
    });
  });
});
