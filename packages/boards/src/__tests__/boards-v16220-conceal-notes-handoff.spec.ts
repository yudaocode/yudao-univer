import { LocaleType, RedoCommand, UndoCommand, Univer, ICommandService } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  exportBoardPrintHtml,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToSvg,
  type IBoardFrameElement,
  type IBoardPresenterHandoffEvent,
  IBoardSelectionService,
  isElementConcealedByFrame,
  SetBoardFrameConcealedCommand,
  SetBoardFramePresenterNotesCommand,
  UniverBoardsPlugin,
} from '../index';
import '../facade';

describe('@yudaocode/univer-boards v1.6.220 Wave 4E — Frame Presenter Notes, Progressive Reveal & Co-Presenter Spotlight Handoff', () => {
  it('stores Frame presenterNotes, masks child elements inside concealed frames across SVG/PDF/PPTX/Print exports, and progressively reveals with Undo/Redo', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const commandService = univer.__getInjector().get(ICommandService);

    const board = univerAPI.createBoard({
      id: 'board-progressive-reveal',
      name: '架构评审渐进式揭晓画布',
    });

    expect(
      board.addElements([
        {
          id: 'frame-intro',
          type: 'frame',
          title: '01 · 现状痛点总览',
          x: 60,
          y: 80,
          width: 640,
          height: 440,
          presenterNotes: '开场先对齐网关延迟现状，控制在 3 分钟内。',
          concealed: false,
        },
        {
          id: 'sticky-open',
          type: 'sticky',
          text: '公开可见便签：峰值 RT 偏高',
          color: 'yellow',
          frameId: 'frame-intro',
          x: 110,
          y: 160,
          width: 200,
          height: 140,
        },
        {
          id: 'frame-secret',
          type: 'frame',
          title: '02 · 终态多活架构揭晓',
          x: 780,
          y: 80,
          width: 680,
          height: 440,
          presenterNotes: '待第一轮讨论结束后再点击揭晓此画框方案！',
          concealed: true,
        },
        {
          id: 'sticky-concealed-ref',
          type: 'sticky',
          text: '机密方案A：异地双活单元化路由',
          color: 'blue',
          frameId: 'frame-secret',
          x: 830,
          y: 160,
          width: 220,
          height: 140,
        },
        {
          id: 'shape-concealed-geo',
          type: 'shape',
          shapeType: 'roundRect',
          text: '机密节点B：全局一致性协调器',
          x: 1100,
          y: 180,
          width: 220,
          height: 72,
        },
        {
          id: 'conn-to-secret',
          type: 'connector',
          routeType: 'orthogonal',
          from: { elementId: 'sticky-open', port: 'right' },
          to: { elementId: 'sticky-concealed-ref', port: 'left' },
          label: '秘密演进连线',
          stroke: '#2563EB',
          strokeWidth: 2,
          x: 310,
          y: 220,
          width: 520,
          height: 20,
        },
      ])
    ).toBe(true);

    // 1. Verify presenterNotes & concealed state getters
    expect(board.getFramePresenterNotes('frame-intro')).toBe(
      '开场先对齐网关延迟现状，控制在 3 分钟内。'
    );
    expect(board.getFramePresenterNotes('frame-secret')).toBe(
      '待第一轮讨论结束后再点击揭晓此画框方案！'
    );
    expect(board.isFrameConcealed('frame-intro')).toBe(false);
    expect(board.isFrameConcealed('frame-secret')).toBe(true);

    // Update presenterNotes via FBoard & SetBoardFramePresenterNotesCommand
    expect(
      board.setFramePresenterNotes('frame-secret', '更新讲稿：重点强调 RPO=0 与秒级切流指标。')
    ).toBe(true);
    expect(board.getFramePresenterNotes('frame-secret')).toBe(
      '更新讲稿：重点强调 RPO=0 与秒级切流指标。'
    );

    // 2. Verify isElementConcealedByFrame for frameId child, geometric child, and attached connector
    const snapConcealed = board.save();
    expect(
      isElementConcealedByFrame(snapConcealed.elements['frame-secret'], snapConcealed)
    ).toBe(false);
    expect(
      isElementConcealedByFrame(snapConcealed.elements['sticky-open'], snapConcealed)
    ).toBe(false);
    expect(
      isElementConcealedByFrame(snapConcealed.elements['sticky-concealed-ref'], snapConcealed)
    ).toBe(true);
    expect(
      isElementConcealedByFrame(snapConcealed.elements['shape-concealed-geo'], snapConcealed)
    ).toBe(true);
    expect(
      isElementConcealedByFrame(snapConcealed.elements['conn-to-secret'], snapConcealed)
    ).toBe(true);

    // 3. Export SVG / Print HTML / PDF / PPTX while frame-secret is concealed
    const maskedSvg = board.exportSvg();
    expect(maskedSvg).toContain('01 · 现状痛点总览');
    expect(maskedSvg).toContain('公开可见便签：峰值 RT 偏高');
    expect(maskedSvg).toContain('02 · 终态多活架构揭晓');
    expect(maskedSvg).toContain('data-frame-concealed="true"');
    expect(maskedSvg).toContain('board-frame-conceal-mask');
    // Masked children and private presenterNotes must NOT appear in audience SVG
    expect(maskedSvg).not.toContain('机密方案A：异地双活单元化路由');
    expect(maskedSvg).not.toContain('机密节点B：全局一致性协调器');
    expect(maskedSvg).not.toContain('秘密演进连线');
    expect(maskedSvg).not.toContain('更新讲稿：重点强调 RPO=0');

    const printHtml = exportBoardPrintHtml(snapConcealed, { scope: 'frames' });
    expect(printHtml).toContain('公开可见便签：峰值 RT 偏高');
    expect(printHtml).not.toContain('机密方案A：异地双活单元化路由');

    const pdfMaskedBytes = await exportBoardToPdfBytes(snapConcealed, { mode: 'frames' });
    const pdfMaskedDoc = await PDFDocument.load(pdfMaskedBytes);
    expect(pdfMaskedDoc.getPageCount()).toBe(2);

    const pptxMaskedBytes = exportBoardToPptxBytes(snapConcealed, { mode: 'frames' });
    const pptxMaskedText = new TextDecoder('utf-8', { fatal: false }).decode(pptxMaskedBytes);
    expect(pptxMaskedText).toContain('公开可见便签：峰值 RT 偏高');
    expect(pptxMaskedText).not.toContain('机密方案A：异地双活单元化路由');
    expect(pptxMaskedText).not.toContain('机密节点B：全局一致性协调器');
    // PPTX notesSlide carries presenterNotes for speaker view
    expect(pptxMaskedText).toContain('ppt/notesSlides/notesSlide2.xml');
    expect(pptxMaskedText).toContain('更新讲稿：重点强调 RPO=0 与秒级切流指标。');

    // 4. Progressive Reveal via FBoard.revealFrame(frameId) / SetBoardFrameConcealedCommand
    expect(board.revealFrame('frame-secret')).toBe(true);
    expect(board.isFrameConcealed('frame-secret')).toBe(false);

    const revealedSvg = exportBoardToSvg(board.save());
    expect(revealedSvg).not.toContain('data-frame-concealed="true"');
    expect(revealedSvg).toContain('机密方案A：异地双活单元化路由');
    expect(revealedSvg).toContain('机密节点B：全局一致性协调器');
    expect(revealedSvg).toContain('秘密演进连线');

    // Re-conceal via FBoard.concealFrame(frameId)
    expect(board.concealFrame('frame-secret')).toBe(true);
    expect(board.isFrameConcealed('frame-secret')).toBe(true);
    expect(board.exportSvg()).not.toContain('机密方案A：异地双活单元化路由');

    // 5. Undo / Redo across conceal -> reveal transitions
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true); // undo conceal -> revealed
    expect(board.isFrameConcealed('frame-secret')).toBe(false);
    expect(board.exportSvg()).toContain('机密方案A：异地双活单元化路由');

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true); // undo reveal -> concealed
    expect(board.isFrameConcealed('frame-secret')).toBe(true);

    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true); // redo reveal -> revealed
    expect(board.isFrameConcealed('frame-secret')).toBe(false);
    expect((board.getElementById('frame-secret') as IBoardFrameElement).concealed).toBe(false);

    void SetBoardFrameConcealedCommand;
    void SetBoardFramePresenterNotesCommand;
    univer.dispose();
  });

  it('transfers Spotlight facilitator ownership and presentation frameIndex via handoffPresenterControl & FBoard.handoffSpotlight', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const selectionService = univer.__getInjector().get(IBoardSelectionService);

    const board = univerAPI.createBoard({
      id: 'board-handoff',
      name: '联合主讲交接画布',
      viewport: { panX: 0, panY: 0, zoom: 1 },
    });

    board.addElements([
      { id: 'f-1', type: 'frame', title: 'Frame 1', x: 0, y: 0, width: 600, height: 400 },
      { id: 'f-2', type: 'frame', title: 'Frame 2', x: 700, y: 0, width: 600, height: 400 },
      { id: 'f-3', type: 'frame', title: 'Frame 3', x: 1400, y: 0, width: 600, height: 400 },
    ]);

    selectionService.setCurrentUserId('viewer-observer', '参会听众');
    selectionService.updateRemoteCollaborator({
      userId: 'host-alice',
      userName: '主讲人 Alice',
      color: '#2563EB',
      viewport: { panX: -700, panY: -20, zoom: 1.1 },
    });
    selectionService.updateRemoteCollaborator({
      userId: 'host-bob',
      userName: '联合主讲 Bob',
      color: '#7C3AED',
      viewport: { panX: -1400, panY: -40, zoom: 1.25 },
    });
    selectionService.updateRemoteCollaborator({
      userId: 'host-carol',
      userName: '安全专家 Carol',
      color: '#059669',
      viewport: { panX: -120, panY: 15, zoom: 0.95 },
    });

    const handoffEvents: IBoardPresenterHandoffEvent[] = [];
    const sub = selectionService.presenterHandoff$.subscribe((evt) => {
      if (evt) handoffEvents.push(evt);
    });

    // 1. Alice starts Spotlight & advances presentation to Frame index 2 (3rd slide)
    selectionService.setSpotlightHost('host-alice');
    selectionService.setPresentationState({ active: true, frameIndex: 2, laserActive: true });
    expect(board.getSnapshot().viewport).toEqual({ panX: -700, panY: -20, zoom: 1.1 });

    // 2. Unauthorized handoff attempt from non-host is rejected
    expect(selectionService.handoffPresenterControl('intruder-eve', 'host-bob')).toBe(false);
    expect(selectionService.getSpotlightState().spotlightHostId).toBe('host-alice');
    expect(handoffEvents).toHaveLength(0);

    // 3. Alice hands off Spotlight presenter control to Bob
    expect(selectionService.handoffPresenterControl('host-alice', 'host-bob')).toBe(true);
    expect(selectionService.getSpotlightState()).toEqual({
      spotlightHostId: 'host-bob',
      followingUserId: null,
    });
    expect(selectionService.getPresentationState()).toMatchObject({
      active: true,
      frameIndex: 2,
      laserActive: true,
      presenterId: 'host-bob',
    });
    // Observer viewport seamlessly switches to follow new Spotlight host Bob
    expect(board.getSnapshot().viewport).toEqual({ panX: -1400, panY: -40, zoom: 1.25 });
    expect(handoffEvents).toHaveLength(1);
    expect(handoffEvents[0]).toMatchObject({
      fromHostId: 'host-alice',
      nextHostId: 'host-bob',
      frameIndex: 2,
    });

    // 4. Handoff via FBoard.handoffSpotlight(nextHostUserId) from Bob -> Carol (clamping out-of-range frameIndex safely)
    selectionService.setPresentationState({ frameIndex: 99 });
    expect(board.handoffSpotlight('host-carol')).toBe(true);
    expect(selectionService.getSpotlightState()).toEqual({
      spotlightHostId: 'host-carol',
      followingUserId: null,
    });
    expect(selectionService.getPresentationState()).toMatchObject({
      active: true,
      frameIndex: 2, // Clamped to max index of 3 frames (0..2)
      presenterId: 'host-carol',
    });
    expect(board.getSnapshot().viewport).toEqual({ panX: -120, panY: 15, zoom: 0.95 });
    expect(selectionService.getLastPresenterHandoff()).toMatchObject({
      fromHostId: 'host-bob',
      nextHostId: 'host-carol',
      frameIndex: 2,
    });

    sub.unsubscribe();
    univer.dispose();
  });
});
