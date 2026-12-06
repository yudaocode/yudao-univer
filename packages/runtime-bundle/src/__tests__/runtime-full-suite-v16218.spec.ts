import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import {
  ICommandService,
  ILocalStorageService,
  UndoCommandId,
  Univer,
} from '@univerjs/core';
import { FindReplaceService, IFindReplaceService, UniverFindReplacePlugin } from '@univerjs/find-replace';
import { UniverUIPlugin } from '@univerjs/ui';
import {
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  createDefaultBaseUnitData,
  type IBaseUnitData,
} from '@yudaocode/univer-bases';
import { ToggleBaseInspectorOperation, UniverBasesUIPlugin } from '@yudaocode/univer-bases-ui';
import {
  AddBoardElementsCommand,
  createDefaultBoardElement,
  createDefaultBoardUnitData,
  type IBoardFrameElement,
  type IBoardStickyElement,
  type IBoardUnitData,
} from '@yudaocode/univer-boards';
import { ToggleBoardInspectorOperation, UniverBoardsUIPlugin } from '@yudaocode/univer-boards-ui';
import {
  IPdfsUIFeatureService,
  PdfsUIFeatureService,
  SetPdfInteractionModeOperation,
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
} from '@yudaocode/univer-pdfs-ui';
import {
  AddSlidePageCommand,
  createDefaultSlideElement,
  createDefaultSlideUnitData,
  type ISlideTextElement,
  type ISlideUnitData,
} from '@yudaocode/univer-slides';
import { ToggleSlidesInspectorOperation, UniverSlidesUIPlugin } from '@yudaocode/univer-slides-ui';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  applySelectedDiffEntries,
  BrowserSnapshotLoadError,
  compareUnitSnapshots,
  createInMemoryCollabHub,
  createRealtimeCollabClient,
  createRevisionHistoryStore,
  createWorktreeManager,
  deepCloneSnapshot,
  loadUniverRuntime,
  mountCollabPresenceBar,
  mountDesigner,
  mountWorktreeReviewDrawer,
} from '../index';
import { createVueDesignerController } from '../vue-bridge';

function spyHeadlessRegisterPlugin() {
  const originalRegister = Univer.prototype.registerPlugin;
  return vi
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
      if (plugin === UniverBasesUIPlugin) {
        const cmdSvc = this.__getInjector().get(ICommandService);
        cmdSvc.registerCommand(ToggleBaseInspectorOperation);
        return;
      }
      if (plugin === UniverSlidesUIPlugin) {
        const cmdSvc = this.__getInjector().get(ICommandService);
        cmdSvc.registerCommand(ToggleSlidesInspectorOperation);
        return;
      }
      if (plugin === UniverBoardsUIPlugin) {
        const cmdSvc = this.__getInjector().get(ICommandService);
        cmdSvc.registerCommand(ToggleBoardInspectorOperation);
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
                iterate: async () => undefined as any,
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
      return originalRegister.call(this, plugin, config);
    });
}

const pkgRoot = path.resolve(__dirname, '../..');
const browserDir = path.join(pkgRoot, 'browser');
const pkgJson = JSON.parse(fs.readFileSync(path.join(pkgRoot, 'package.json'), 'utf8'));
const EMOJI_CHAR_RE = /\p{Extended_Pictographic}/u;

describe('Runtime Bundle Full 6-Engine & 12-Surface Suite (v1.6.218)', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('dynamically loads and mounts bases, slides, and boards with full dirty-tracking, saveToken, export/import, and Vue bridge parity', async () => {
    spyHeadlessRegisterPlugin();
    const fakeContainer = {} as HTMLElement;

    const [basesEntry, slidesEntry, boardsEntry] = await Promise.all([
      loadUniverRuntime('bases'),
      loadUniverRuntime('slides'),
      loadUniverRuntime('boards'),
    ]);
    expect(typeof basesEntry.mountBases).toBe('function');
    expect(typeof slidesEntry.mountSlides).toBe('function');
    expect(typeof boardsEntry.mountBoards).toBe('function');

    // 1. Bases handle lifecycle
    let savedBasesSnap: IBaseUnitData | undefined;
    const basesDirtyEvents: boolean[] = [];
    const basesHandle = await mountDesigner(fakeContainer, {
      type: 'bases',
      mode: 'workbench',
      onSave: async (snap) => {
        savedBasesSnap = snap;
      },
    });
    expect(basesHandle.type).toBe('bases');
    expect(basesHandle.isDirty()).toBe(false);
    const unsubBasesDirty = basesHandle.onDirtyChange((d) => basesDirtyEvents.push(d));

    const basesCmdSvc = basesHandle.univer.__getInjector().get(ICommandService);
    const initialBasesSnap = basesHandle.getSnapshot() as IBaseUnitData;
    const activeTableId = initialBasesSnap.activeTableId;
    const primaryFieldId = initialBasesSnap.tables[activeTableId].primaryFieldId;

    basesCmdSvc.syncExecuteCommand(AddBaseRecordCommand.id, {
      unitId: basesHandle.unitId,
      tableId: activeTableId,
      recordId: 'rec_runtime_test_1',
      cells: { [primaryFieldId]: '季度经营指标核验单' },
    });
    expect(basesHandle.isDirty()).toBe(true);
    expect(basesDirtyEvents).toEqual([true]);

    // Undo returns handle to clean baseline
    await basesCmdSvc.executeCommand(UndoCommandId);
    expect(basesHandle.isDirty()).toBe(false);

    // Re-apply mutation, capture saveToken, verify stale vs current token semantics
    basesCmdSvc.syncExecuteCommand(AddBaseFieldCommand.id, {
      unitId: basesHandle.unitId,
      tableId: activeTableId,
      fieldId: 'fld_budget_amount',
      name: '预算额度',
      type: 'number',
    });
    expect(basesHandle.isDirty()).toBe(true);
    const { snapshot: basesSnapWithTok, saveToken: basesTok } =
      basesHandle.getSnapshotWithSaveToken();
    expect(
      (basesSnapWithTok as IBaseUnitData).tables[activeTableId].fields.fld_budget_amount?.name
    ).toBe('预算额度');

    basesCmdSvc.syncExecuteCommand(AddBaseRecordCommand.id, {
      unitId: basesHandle.unitId,
      tableId: activeTableId,
      recordId: 'rec_after_token',
      cells: { [primaryFieldId]: '并发新增项', fld_budget_amount: 12800 },
    });
    // Confirming earlier checkpoint leaves handle dirty because rec_after_token was added after basesTok
    expect(basesHandle.markSaved(basesTok, { persistedVersion: 1 })).toBe(true);
    expect(basesHandle.isDirty()).toBe(true);

    const freshBasesTok = basesHandle.captureSaveToken();
    expect(basesHandle.markSaved(freshBasesTok, { persistedVersion: 2 })).toBe(true);
    expect(basesHandle.isDirty()).toBe(false);
    // Out-of-order stale persistedVersion is rejected cleanly
    expect(basesHandle.markSaved(basesTok, { persistedVersion: 1 })).toBe(false);

    // Export .xlsx and .csv
    const xlsxBytes = (await basesHandle.exportFile({ format: 'xlsx' })) as Uint8Array;
    expect(xlsxBytes).toBeInstanceOf(Uint8Array);
    expect(xlsxBytes[0]).toBe(0x50); // 'P'
    expect(xlsxBytes[1]).toBe(0x4b); // 'K'
    const csvText = (await basesHandle.exportFile({ format: 'csv' })) as string;
    expect(typeof csvText).toBe('string');
    expect(csvText).toContain('预算额度');

    // Atomic loadSnapshot rejects invalid payload cleanly
    await expect(basesHandle.loadSnapshot({ invalid: true } as any)).rejects.toBeInstanceOf(
      BrowserSnapshotLoadError
    );
    expect(
      (basesHandle.getSnapshot() as IBaseUnitData).tables[activeTableId].records.rec_after_token
    ).toBeDefined();

    await basesHandle.save();
    expect(savedBasesSnap?.tables[activeTableId].records.rec_after_token).toBeDefined();
    await basesHandle.setMode('canvas');
    await basesHandle.setMode('workbench');
    unsubBasesDirty();
    await basesHandle.dispose();
    await basesHandle.dispose(); // idempotent

    // 2. Slides handle lifecycle
    const slidesHandle = await mountDesigner(fakeContainer, {
      type: 'slides',
      mode: 'workbench',
    });
    expect(slidesHandle.type).toBe('slides');
    expect(slidesHandle.isDirty()).toBe(false);

    const slidesCmdSvc = slidesHandle.univer.__getInjector().get(ICommandService);
    slidesCmdSvc.syncExecuteCommand(AddSlidePageCommand.id, {
      unitId: slidesHandle.unitId,
      title: '年度战略路线图',
    });
    expect(slidesHandle.isDirty()).toBe(true);

    const { saveToken: slidesTok } = slidesHandle.getSnapshotWithSaveToken();
    expect(slidesHandle.markSaved(slidesTok)).toBe(true);
    expect(slidesHandle.isDirty()).toBe(false);

    const pptxBytes = (await slidesHandle.exportFile({ format: 'pptx' })) as Uint8Array;
    expect(pptxBytes).toBeInstanceOf(Uint8Array);
    expect(pptxBytes[0]).toBe(0x50);
    expect(pptxBytes[1]).toBe(0x4b);

    const slidePdfBytes = (await slidesHandle.exportFile({ format: 'pdf' })) as Uint8Array;
    expect(slidePdfBytes).toBeInstanceOf(Uint8Array);
    expect(new TextDecoder().decode(slidePdfBytes.subarray(0, 5))).toBe('%PDF-');

    await expect(slidesHandle.loadSnapshot(null as any)).rejects.toBeInstanceOf(
      BrowserSnapshotLoadError
    );
    await slidesHandle.setMode('view');
    await slidesHandle.dispose();

    // 3. Boards handle lifecycle + Vue bridge controller
    const vueCtrl = createVueDesignerController<IBoardUnitData>();
    const boardsHandle = await vueCtrl.mount(fakeContainer, {
      type: 'boards',
      mode: 'workbench',
    });
    expect(boardsHandle.type).toBe('boards');
    expect(boardsHandle.isDirty()).toBe(false);

    const boardsCmdSvc = boardsHandle.univer.__getInjector().get(ICommandService);
    const sticky = createDefaultBoardElement('sticky', {
      id: 'el_board_sticky_1',
      x: 180,
      y: 140,
      text: '网关限流与熔断策略评审',
    } as Partial<IBoardStickyElement>);
    boardsCmdSvc.syncExecuteCommand(AddBoardElementsCommand.id, {
      unitId: boardsHandle.unitId,
      elements: [sticky],
    });
    expect(boardsHandle.isDirty()).toBe(true);

    const { saveToken: boardsTok } = boardsHandle.getSnapshotWithSaveToken();
    expect(boardsHandle.markSaved(boardsTok)).toBe(true);
    expect(boardsHandle.isDirty()).toBe(false);

    const svgOut = (await boardsHandle.exportFile({ format: 'svg' })) as string;
    expect(typeof svgOut).toBe('string');
    expect(svgOut).toContain('<svg');
    expect(svgOut).toContain('网关限流与熔断策略评审');

    const boardPdfBytes = (await boardsHandle.exportFile({ format: 'pdf' })) as Uint8Array;
    expect(new TextDecoder().decode(boardPdfBytes.subarray(0, 5))).toBe('%PDF-');

    const boardPptxBytes = (await boardsHandle.exportFile({ format: 'pptx' })) as Uint8Array;
    expect(boardPptxBytes[0]).toBe(0x50);
    expect(boardPptxBytes[1]).toBe(0x4b);

    const boardCsvText = (await boardsHandle.exportFile({ format: 'csv' })) as string;
    expect(boardCsvText).toContain('网关限流与熔断策略评审');

    const csvImportFile = new File(
      ['id,type,text,color\nel_csv_1,sticky,架构评审结论,yellow\n'],
      'notes.csv',
      { type: 'text/csv' }
    );
    const staged = await boardsHandle.stageImport!(csvImportFile);
    expect(
      staged.snapshot.elements.el_csv_1 ?? Object.keys(staged.snapshot.elements).length
    ).toBeTruthy();

    await vueCtrl.updateMode('canvas');
    vueCtrl.unmount();
    expect(vueCtrl.getHandle()).toBeNull();
  });

  it('computes structured diffs, revision history patches, 3-way merges, and selective patches across bases, slides, and boards', () => {
    const wt = createWorktreeManager();
    const revStore = createRevisionHistoryStore({ checkpointInterval: 3 });

    // 1. Bases diff + revision history store + 3-way merge + selective apply
    const baseBaseline = createDefaultBaseUnitData({ id: 'base-wt-1', name: '研发项目台账' });
    const tblId = baseBaseline.activeTableId;
    const tbl = baseBaseline.tables[tblId];
    const primaryFid = tbl.primaryFieldId;
    const firstRecId = tbl.recordOrder[0];

    const baseDraft = deepCloneSnapshot(baseBaseline);
    baseDraft.tables[tblId].fields.fld_priority_score = {
      id: 'fld_priority_score',
      name: '优先级评分',
      type: 'number',
      width: 140,
    };
    baseDraft.tables[tblId].fieldOrder.push('fld_priority_score');
    baseDraft.tables[tblId].records.rec_draft_new = {
      id: 'rec_draft_new',
      autoNumber: 99,
      createdTime: '2026-12-06 00:00:00',
      lastModifiedTime: '2026-12-06 00:00:00',
      cells: { [primaryFid]: '新增自动化巡检任务', fld_priority_score: 95 },
    };
    baseDraft.tables[tblId].recordOrder.push('rec_draft_new');
    baseDraft.tables[tblId].records[firstRecId].cells[primaryFid] = '草稿修订后的首条任务';

    const baseDiff = compareUnitSnapshots('bases', baseBaseline, baseDraft);
    expect(baseDiff.summary.total).toBeGreaterThanOrEqual(3);
    expect(
      baseDiff.entries.some((e) => e.targetType === 'base-field' && e.changeType === 'added')
    ).toBe(true);
    expect(
      baseDiff.entries.some((e) => e.targetType === 'base-record' && e.changeType === 'added')
    ).toBe(true);
    expect(
      baseDiff.entries.some((e) => e.targetType === 'base-record' && e.changeType === 'modified')
    ).toBe(true);

    // Revision store compact patch roundtrip (non-checkpoint delta replay)
    revStore.createUnitBaseline('base-wt-1', 'bases', baseBaseline, '张工');
    revStore.submitChangeset('base-wt-1', baseDraft, { author: '张工', label: '修订多维表' });
    const replayedBase = revStore.getSnapshotAtRevision<IBaseUnitData>('base-wt-1', 1);
    expect(compareUnitSnapshots('bases', baseDraft, replayedBase).summary.total).toBe(0);

    // Selective diff application: accept ONLY the added record, reject field addition & first-record edit
    const addRecordEntry = baseDiff.entries.find(
      (e) => e.targetType === 'base-record' && e.changeType === 'added'
    )!;
    const partialBase = applySelectedDiffEntries(
      baseBaseline,
      baseDraft,
      [addRecordEntry.key],
      'bases'
    );
    expect(partialBase.tables[tblId].records.rec_draft_new).toBeDefined();
    expect(partialBase.tables[tblId].fields.fld_priority_score).toBeUndefined();
    expect(partialBase.tables[tblId].records[firstRecId].cells[primaryFid]).toBe(
      baseBaseline.tables[tblId].records[firstRecId].cells[primaryFid]
    );

    // 3-way merge on Bases: concurrent non-conflicting record addition + conflicting cell strategy
    const baseWtClean = wt.createWorktree({
      unitId: 'base-wt-1',
      unitType: 'bases',
      baselineSnapshot: baseBaseline,
    });
    wt.commit(baseWtClean.id, baseDraft, '草稿更新');

    const baseTheirs = deepCloneSnapshot(baseBaseline);
    baseTheirs.tables[tblId].records.rec_trunk_peer = {
      id: 'rec_trunk_peer',
      autoNumber: 100,
      createdTime: '2026-12-06 00:01:00',
      lastModifiedTime: '2026-12-06 00:01:00',
      cells: { [primaryFid]: '主干并发录入记录' },
    };
    baseTheirs.tables[tblId].recordOrder.push('rec_trunk_peer');

    const evalClean = wt.evaluateUnitMerge(baseWtClean.id, baseTheirs);
    expect(evalClean.canAutoMerge).toBe(true);
    const cleanBaseMerge = wt.mergeWorktree(baseWtClean.id, baseTheirs, {
      conflictStrategy: 'fail',
    });
    expect(cleanBaseMerge.merged).toBe(true);
    expect(cleanBaseMerge.mergedSnapshot.tables[tblId].records.rec_draft_new).toBeDefined();
    expect(cleanBaseMerge.mergedSnapshot.tables[tblId].records.rec_trunk_peer).toBeDefined();

    // Conflicting edit on same cell
    const baseWtConflict = wt.createWorktree({
      unitId: 'base-wt-1',
      unitType: 'bases',
      baselineSnapshot: baseBaseline,
    });
    wt.commit(baseWtConflict.id, baseDraft, '草稿冲突提交');
    baseTheirs.tables[tblId].records[firstRecId].cells[primaryFid] = '主干冲突标题';

    const failConflict = wt.mergeWorktree(baseWtConflict.id, baseTheirs, {
      conflictStrategy: 'fail',
    });
    expect(failConflict.merged).toBe(false);
    expect(failConflict.conflicts.length).toBeGreaterThan(0);

    const oursResolved = wt.mergeWorktree(baseWtConflict.id, baseTheirs, {
      conflictStrategy: 'ours',
    });
    expect(oursResolved.merged).toBe(true);
    expect(oursResolved.mergedSnapshot.tables[tblId].records[firstRecId].cells[primaryFid]).toBe(
      '草稿修订后的首条任务'
    );

    // 2. Slides diff + 3-way merge + selective apply
    const slideBase = createDefaultSlideUnitData({ id: 'slide-wt-1', name: '季度汇报' });
    const firstSlideId = slideBase.slideOrder[0];
    const firstElId = slideBase.slides[firstSlideId].elementOrder[0];

    const slideOurs = deepCloneSnapshot(slideBase);
    (slideOurs.slides[firstSlideId].elements[firstElId] as ISlideTextElement).text =
      '草稿更新主标题';
    const badgeEl = createDefaultSlideElement('text', {
      id: 'el_slide_draft_badge',
      text: '草稿角标说明',
      x: 80,
      y: 420,
    });
    slideOurs.slides[firstSlideId].elements[badgeEl.id] = badgeEl;
    slideOurs.slides[firstSlideId].elementOrder.push(badgeEl.id);

    const slideDiff = compareUnitSnapshots('slides', slideBase, slideOurs);
    expect(
      slideDiff.entries.some((e) => e.targetType === 'slide-element' && e.changeType === 'added')
    ).toBe(true);
    expect(
      slideDiff.entries.some((e) => e.targetType === 'slide-element' && e.changeType === 'modified')
    ).toBe(true);

    const onlyAddedSlideEl = applySelectedDiffEntries(
      slideBase,
      slideOurs,
      [`slide:page:${firstSlideId}:element:${badgeEl.id}`],
      'slides'
    );
    expect(onlyAddedSlideEl.slides[firstSlideId].elements[badgeEl.id]).toBeDefined();
    expect((onlyAddedSlideEl.slides[firstSlideId].elements[firstElId] as ISlideTextElement).text).toBe(
      (slideBase.slides[firstSlideId].elements[firstElId] as ISlideTextElement).text
    );

    const slideBranch = wt.createWorktree({
      unitId: 'slide-wt-1',
      unitType: 'slides',
      baselineSnapshot: slideBase,
    });
    wt.commit(slideBranch.id, slideOurs, '演示稿润色分支');

    const slideTheirs = deepCloneSnapshot(slideBase);
    slideTheirs.slides.slide_peer_page = {
      ...deepCloneSnapshot(slideBase.slides[firstSlideId]),
      id: 'slide_peer_page',
      title: '同伴新增附录页',
    };
    slideTheirs.slideOrder.push('slide_peer_page');

    const mergedSlides = wt.mergeWorktree<ISlideUnitData>(slideBranch.id, slideTheirs, {
      conflictStrategy: 'ours',
    });
    expect(mergedSlides.merged).toBe(true);
    expect(mergedSlides.mergedSnapshot.slides.slide_peer_page).toBeDefined();
    expect(mergedSlides.mergedSnapshot.slides[firstSlideId].elements[badgeEl.id]).toBeDefined();

    // 3. Boards diff (ignoring transient viewport) + 3-way merge + selective apply
    const boardBase = createDefaultBoardUnitData({ id: 'board-wt-1', name: '系统拓扑白板' });
    const viewportMoved = deepCloneSnapshot(boardBase);
    viewportMoved.viewport = { panX: 420, panY: -180, zoom: 1.65 };
    expect(compareUnitSnapshots('boards', boardBase, viewportMoved).summary.total).toBe(0);

    const boardDraft = deepCloneSnapshot(boardBase);
    const frameEl = createDefaultBoardElement('frame', {
      id: 'frame_core_domain',
      title: '核心交易域边界',
      x: 60,
      y: 60,
      width: 600,
      height: 400,
    } as Partial<IBoardFrameElement>);
    const noteEl = createDefaultBoardElement('sticky', {
      id: 'sticky_audit_item',
      text: '补充幂等校验节点',
      x: 120,
      y: 120,
    } as Partial<IBoardStickyElement>);
    boardDraft.elements[frameEl.id] = frameEl;
    boardDraft.elements[noteEl.id] = noteEl;
    boardDraft.elementOrder.push(frameEl.id, noteEl.id);

    const boardDiff = compareUnitSnapshots('boards', boardBase, boardDraft);
    expect(
      boardDiff.entries.some((e) => e.targetType === 'board-frame' && e.changeType === 'added')
    ).toBe(true);
    expect(
      boardDiff.entries.some((e) => e.targetType === 'board-element' && e.changeType === 'added')
    ).toBe(true);

    const selectiveBoard = applySelectedDiffEntries(
      boardBase,
      boardDraft,
      [`board:frame:${frameEl.id}`],
      'boards'
    );
    expect(selectiveBoard.elements[frameEl.id]).toBeDefined();
    expect(selectiveBoard.elements[noteEl.id]).toBeUndefined();
  });

  it('renders Worktree Visual Diff Review UI cleanly via SSR and applies selective draft merges onto a live designer handle', async () => {
    spyHeadlessRegisterPlugin();
    const fakeContainer = {} as HTMLElement;

    const handle = await mountDesigner(fakeContainer, {
      type: 'boards',
      mode: 'workbench',
      enableWorktreeReview: true,
    });
    expect(handle.worktreeReview).toBeDefined();

    const drawer = mountWorktreeReviewDrawer<IBoardUnitData>(fakeContainer, handle as any, {
      defaultOpen: true,
    });
    expect(drawer.isOpen()).toBe(true);

    // Generate smart sample draft and verify diff cards + SSR output
    await drawer.generateSampleDraft();
    const stateAfterDraft = drawer.getState();
    expect(stateAfterDraft.activeWorktree).not.toBeNull();
    expect(stateAfterDraft.diffEntries.length).toBeGreaterThanOrEqual(2);
    expect(stateAfterDraft.acceptedKeys.length).toBe(stateAfterDraft.diffEntries.length);

    const html = renderToStaticMarkup(drawer.getElement());
    expect(html).toContain('分支审阅');
    expect(html).toContain('智能草稿工作树与可视化变更审阅');
    expect(html).toContain('主干视图');
    expect(html).toContain('草稿预览');
    expect(html).toContain('合并已选变更');
    expect(html).toContain('丢弃草稿');
    expect(html).toContain('<svg');
    expect(EMOJI_CHAR_RE.test(html)).toBe(false);

    // Preview draft then switch back to trunk
    await drawer.switchPreviewMode('draft');
    expect(drawer.getState().previewMode).toBe('draft');
    await drawer.switchPreviewMode('trunk');
    expect(drawer.getState().previewMode).toBe('trunk');

    // Reject one entry and merge only the remaining accepted entry onto live handle
    const [firstEntry, secondEntry] = stateAfterDraft.diffEntries;
    drawer.setAcceptedKeys([firstEntry.key]);
    expect(drawer.getState().acceptedKeys).toEqual([firstEntry.key]);

    drawer.setConflictStrategy('ours');
    const mergeRes = await drawer.mergeSelected();
    expect(mergeRes.merged).toBe(true);

    // Live handle snapshot reflects firstEntry while excluding rejected secondEntry
    const mergedLiveSnap = handle.getSnapshot() as IBoardUnitData;
    const checkDiffFromMerged = compareUnitSnapshots(
      'boards',
      mergedLiveSnap,
      stateAfterDraft.activeWorktree!.draftSnapshot
    );
    expect(checkDiffFromMerged.entries.some((e) => e.key === secondEntry.key)).toBe(true);
    expect(checkDiffFromMerged.entries.some((e) => e.key === firstEntry.key)).toBe(false);

    // Create another branch and discard it cleanly
    drawer.createBranch('临时推演草稿');
    expect(drawer.getState().activeWorktree).not.toBeNull();
    await drawer.discardDraft();
    expect(drawer.getState().activeWorktree).toBeNull();

    drawer.dispose();
    await handle.dispose();
  });

  it('synchronizes multi-user realtime collaboration, remote cursors, offline edit queue auto-resync, and Presence Bar UI', async () => {
    spyHeadlessRegisterPlugin();
    const hub = createInMemoryCollabHub();
    const wsFactory = hub.createWebSocketFactory();

    const initialBoard = createDefaultBoardUnitData({
      id: 'collab-board-room-1',
      name: '多端架构协同白板',
    });

    // Connect Zhang & Li over standard WebSocket transport backed by in-memory hub
    const clientA = createRealtimeCollabClient<IBoardUnitData>({
      unitId: 'collab-board-room-1',
      unitType: 'boards',
      user: { userId: 'u-zhang', userName: '张工', color: '#2563eb' },
      initialSnapshot: initialBoard,
      wsUrl: 'wss://collab.internal.test/rooms/collab-board-room-1',
      webSocketFactory: wsFactory,
      conflictStrategy: 'three-way-merge',
    });

    const remoteEventsOnB: Array<{ revision: number; authorName: string }> = [];
    const clientB = createRealtimeCollabClient<IBoardUnitData>({
      unitId: 'collab-board-room-1',
      unitType: 'boards',
      user: { userId: 'u-li', userName: '李工', color: '#059669' },
      initialSnapshot: initialBoard,
      wsUrl: 'wss://collab.internal.test/rooms/collab-board-room-1',
      webSocketFactory: wsFactory,
      conflictStrategy: 'three-way-merge',
    });
    clientB.onRemoteSnapshot((ev) => {
      remoteEventsOnB.push({ revision: ev.revision, authorName: ev.authorName });
    });

    // Allow async WebSocket open handshake microtask to settle
    await new Promise((r) => setTimeout(r, 15));

    expect(
      clientA
        .getOnlineCollaborators()
        .map((c) => c.userName)
        .sort()
    ).toEqual(['张工', '李工'].sort());
    expect(
      clientB
        .getOnlineCollaborators()
        .map((c) => c.userName)
        .sort()
    ).toEqual(['张工', '李工'].sort());

    // Cursor presence sync
    clientA.updateLocalCursor({ label: 'Sheet1!B4', unitPart: 'Sheet1', x: 240, y: 128 });
    const zhangOnB = clientB.getOnlineCollaborators().find((c) => c.userId === 'u-zhang');
    expect(zhangOnB?.cursor?.label).toBe('Sheet1!B4');

    // Live snapshot broadcast from Zhang -> Li
    const snapRev1 = deepCloneSnapshot(initialBoard);
    const zhangSticky = createDefaultBoardElement('sticky', {
      id: 'el_zhang_online',
      text: '张工在线新增节点',
      x: 100,
      y: 100,
    } as Partial<IBoardStickyElement>);
    snapRev1.elements[zhangSticky.id] = zhangSticky;
    snapRev1.elementOrder.push(zhangSticky.id);

    const pub1 = await clientA.publishLocalSnapshot(snapRev1, '新增在线便签');
    expect(pub1.queued).toBe(false);
    expect(pub1.revision).toBe(1);
    expect(clientB.getRevision()).toBe(1);
    expect(clientB.getSnapshot()?.elements.el_zhang_online).toBeDefined();
    expect(remoteEventsOnB).toEqual([{ revision: 1, authorName: '张工' }]);

    // Mount Presence Bar UI for Li and test offline queue + 3-way merge auto-resync
    const fakeContainer = {} as HTMLElement;
    const handleB = await mountDesigner(fakeContainer, {
      type: 'boards',
      mode: 'workbench',
      snapshot: clientB.getSnapshot(),
    });
    const presenceBar = mountCollabPresenceBar<IBoardUnitData>(fakeContainer, handleB as any, {
      client: clientB,
      autoSyncHandle: false,
    });

    const connectedHtml = renderToStaticMarkup(presenceBar.getElement());
    expect(connectedHtml).toContain('实时协同已连接');
    expect(connectedHtml).toContain('张工 · Sheet1!B4');
    expect(connectedHtml).toContain('<svg');
    expect(EMOJI_CHAR_RE.test(connectedHtml)).toBe(false);

    // Li goes offline and queues 2 local edits
    await presenceBar.setOffline(true);
    expect(clientB.isOffline()).toBe(true);

    const liOfflineSnap1 = deepCloneSnapshot(clientB.getSnapshot()!);
    const liNote1 = createDefaultBoardElement('sticky', {
      id: 'el_li_offline_1',
      text: '李工离线批注一',
      x: 320,
      y: 120,
    } as Partial<IBoardStickyElement>);
    liOfflineSnap1.elements[liNote1.id] = liNote1;
    liOfflineSnap1.elementOrder.push(liNote1.id);
    const q1 = await clientB.publishLocalSnapshot(liOfflineSnap1, '离线编辑1');
    expect(q1.queued).toBe(true);

    const liOfflineSnap2 = deepCloneSnapshot(liOfflineSnap1);
    const liNote2 = createDefaultBoardElement('sticky', {
      id: 'el_li_offline_2',
      text: '李工离线批注二',
      x: 320,
      y: 260,
    } as Partial<IBoardStickyElement>);
    liOfflineSnap2.elements[liNote2.id] = liNote2;
    liOfflineSnap2.elementOrder.push(liNote2.id);
    const q2 = await clientB.publishLocalSnapshot(liOfflineSnap2, '离线编辑2');
    expect(q2.queued).toBe(true);
    expect(clientB.getPendingCount()).toBe(2);

    const offlineHtml = renderToStaticMarkup(presenceBar.getElement());
    expect(offlineHtml).toContain('离线缓存 2 项');

    // Meanwhile Zhang (online) publishes a concurrent edit on a different element
    const zhangConcurrentSnap = deepCloneSnapshot(clientA.getSnapshot()!);
    const zhangFrame = createDefaultBoardElement('frame', {
      id: 'el_zhang_concurrent_frame',
      title: '张工并发新增分区框',
      x: 40,
      y: 40,
      width: 500,
      height: 360,
    } as Partial<IBoardFrameElement>);
    zhangConcurrentSnap.elements[zhangFrame.id] = zhangFrame;
    zhangConcurrentSnap.elementOrder.push(zhangFrame.id);
    await clientA.publishLocalSnapshot(zhangConcurrentSnap, '并发新增画框');
    expect(clientA.getRevision()).toBe(2);

    // Li reconnects -> offline queue auto-flushes and 3-way merges with Zhang's rev 2!
    const flushResult = await presenceBar.setOffline(false);
    expect(flushResult.flushedCount).toBe(2);
    expect(clientB.getPendingCount()).toBe(0);
    expect(clientB.getStatus()).toBe('resynced');

    const resyncedHtml = renderToStaticMarkup(presenceBar.getElement());
    expect(resyncedHtml).toContain('重连同步完成');

    // Both clients converge on all 3 added elements (Zhang online + Zhang concurrent + Li offline 1 & 2)
    expect(clientB.getSnapshot()?.elements.el_zhang_online).toBeDefined();
    expect(clientB.getSnapshot()?.elements.el_zhang_concurrent_frame).toBeDefined();
    expect(clientB.getSnapshot()?.elements.el_li_offline_1).toBeDefined();
    expect(clientB.getSnapshot()?.elements.el_li_offline_2).toBeDefined();

    expect(clientA.getSnapshot()?.elements.el_li_offline_1).toBeDefined();
    expect(clientA.getSnapshot()?.elements.el_li_offline_2).toBeDefined();
    expect(clientA.getSnapshot()?.elements.el_zhang_concurrent_frame).toBeDefined();

    presenceBar.dispose();
    clientA.dispose();
    clientB.dispose();
    await handleB.dispose();
  });

  it('emits all 12 self-contained browser CDN entries in browser/manifest.json, keeps browser/index.js < 15 KB, and runs bases/slides/boards browser io codecs', async () => {
    const manifestPath = path.join(browserDir, 'manifest.json');
    expect(fs.existsSync(manifestPath)).toBe(true);
    const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));

    const expected12Entries: Record<string, number> = {
      sheets: 3,
      'sheets-workbench': 2,
      docs: 1,
      'docs-workbench': 1,
      pdf: 1,
      'pdf-workbench': 1,
      bases: 1,
      'bases-workbench': 1,
      slides: 1,
      'slides-workbench': 1,
      boards: 1,
      'boards-workbench': 1,
    };

    expect(Object.keys(manifest.entries).sort()).toEqual(Object.keys(expected12Entries).sort());

    for (const [entryName, expectedApi] of Object.entries(expected12Entries)) {
      const entryMeta = manifest.entries[entryName];
      expect(entryMeta).toBeDefined();
      expect(entryMeta.api).toBe(expectedApi);
      expect(entryMeta.entry).toBe(`${entryName}.js`);
      expect(entryMeta.style).toBe(`${entryName}.css`);
      expect(fs.existsSync(path.join(browserDir, `${entryName}.js`))).toBe(true);
      expect(fs.existsSync(path.join(browserDir, `${entryName}.css`))).toBe(true);
      expect(fs.existsSync(path.join(browserDir, `${entryName}.d.ts`))).toBe(true);

      const jsBuf = fs.readFileSync(path.join(browserDir, `${entryName}.js`));
      const expectedDigest = `sha384-${crypto.createHash('sha384').update(jsBuf).digest('base64')}`;
      expect(manifest.files[`${entryName}.js`].integrity).toBe(expectedDigest);
    }

    // Verify browser/index.js < 15 KB, zero static imports, and 6-type entry mapping
    const indexPath = path.join(browserDir, 'index.js');
    const indexRaw = fs.readFileSync(indexPath, 'utf8');
    expect(Buffer.byteLength(indexRaw)).toBeLessThan(15 * 1024);
    expect(indexRaw).not.toMatch(/^\s*import\s+[\w*{]/m);

    const loaderMod: any = await import(pathToFileURL(indexPath).href);
    expect(loaderMod.resolveEntryForMount('bases', 'workbench')).toBe('bases-workbench');
    expect(loaderMod.resolveEntryForMount('bases', 'view')).toBe('bases');
    expect(loaderMod.resolveEntryForMount('slides', 'workbench')).toBe('slides-workbench');
    expect(loaderMod.resolveEntryForMount('slides', 'view')).toBe('slides');
    expect(loaderMod.resolveEntryForMount('boards', 'workbench')).toBe('boards-workbench');
    expect(loaderMod.resolveEntryForMount('boards', 'view')).toBe('boards');

    expect(loaderMod.shouldReleaseEntryStyle('bases-workbench', 'workbench')).toBe(true);
    expect(loaderMod.shouldReleaseEntryStyle('slides-workbench', 'workbench')).toBe(true);
    expect(loaderMod.shouldReleaseEntryStyle('boards-workbench', 'workbench')).toBe(true);
    expect(loaderMod.shouldReleaseEntryStyle('bases', 'workbench')).toBe(false);

    // Spot-check self-contained browser/{bases,slides,boards}.js codecs & RUNTIME metadata
    const [browserBases, browserSlides, browserBoards] = await Promise.all([
      import(pathToFileURL(path.join(browserDir, 'bases.js')).href),
      import(pathToFileURL(path.join(browserDir, 'slides.js')).href),
      import(pathToFileURL(path.join(browserDir, 'boards.js')).href),
    ]);

    expect(browserBases.RUNTIME).toEqual({
      univer: '1.6.3',
      version: pkgJson.version,
      api: 1,
      entry: 'bases',
    });
    const emptyBase = browserBases.createEmptySnapshot({ id: 'cdn-base-1', name: 'CDN 多维表' });
    const baseXlsx = await browserBases.io.encodeXlsx(emptyBase);
    expect(baseXlsx[0]).toBe(0x50);
    const decodedBase = await browserBases.io.decodeXlsx(baseXlsx, { name: '导入多维表' });
    expect(decodedBase.tableOrder.length).toBeGreaterThan(0);

    expect(browserSlides.RUNTIME).toEqual({
      univer: '1.6.3',
      version: pkgJson.version,
      api: 1,
      entry: 'slides',
    });
    const emptyDeck = browserSlides.createEmptySnapshot({ id: 'cdn-slide-1', name: 'CDN 演示稿' });
    const deckPptx = await browserSlides.io.encodePptx(emptyDeck);
    expect(deckPptx[0]).toBe(0x50);
    const decodedDeck = await browserSlides.io.decodePptx(deckPptx, { name: '还原演示稿' });
    expect(decodedDeck.slideOrder.length).toBeGreaterThan(0);

    expect(browserBoards.RUNTIME).toEqual({
      univer: '1.6.3',
      version: pkgJson.version,
      api: 1,
      entry: 'boards',
    });
    const parsedMermaid = browserBoards.io.parseMermaid('flowchart LR\n  A[网关] --> B[订单服务]');
    expect(parsedMermaid.length).toBeGreaterThanOrEqual(3);
    const emptyBoard = browserBoards.createEmptySnapshot({ id: 'cdn-board-1', name: 'CDN 白板' });
    const boardSvg = browserBoards.io.encodeSvg(emptyBoard);
    expect(boardSvg).toContain('<svg');
  });
});
