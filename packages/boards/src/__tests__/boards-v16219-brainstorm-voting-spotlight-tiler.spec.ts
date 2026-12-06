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
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  AddBoardElementsCommand,
  type BoardUnitModel,
  CastBoardSessionVoteCommand,
  computeBoardVotingLeaderboard,
  createDefaultBoardUnitData,
  createSampleArchitectureBoardData,
  EndBoardVotingSessionCommand,
  exportBoardToPptxBytes,
  type IBoardFrameElement,
  type IBoardImageElement,
  IBoardSelectionService,
  type IBoardShapeElement,
  type IBoardStickyElement,
  type IBoardTableElement,
  type IBoardTextElement,
  ImportDocumentPagesToBoardCommand,
  importDeckOrPdfToBoardFrames,
  importPdfBytesToBoardElements,
  importPptxBytesToBoardElements,
  isStickyMaskedForViewer,
  RevealPrivateBrainstormCommand,
  StartBoardVotingSessionCommand,
  StartPrivateBrainstormCommand,
  StopPrivateBrainstormCommand,
  UniverBoardsPlugin,
} from '../index';
import '../facade';

function rectsOverlap(
  a: { x: number; y: number; width: number; height: number },
  b: { x: number; y: number; width: number; height: number }
): boolean {
  return (
    a.x < b.x + b.width &&
    a.x + a.width > b.x &&
    a.y < b.y + b.height &&
    a.y + a.height > b.y
  );
}

function buildMinimalStoreZip(entries: Array<{ name: string; content: string | Uint8Array }>): Uint8Array {
  const enc = new TextEncoder();
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  const crc32 = (bytes: Uint8Array) => {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i += 1) {
      crc = table[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  };

  const prepared = entries.map((e) => {
    const nameBytes = enc.encode(e.name);
    const data = typeof e.content === 'string' ? enc.encode(e.content) : e.content;
    return { nameBytes, data, crc: crc32(data), offset: 0 };
  });

  let localSize = 0;
  for (const p of prepared) {
    p.offset = localSize;
    localSize += 30 + p.nameBytes.length + p.data.length;
  }
  const cdSize = prepared.reduce((acc, p) => acc + 46 + p.nameBytes.length, 0);
  const out = new Uint8Array(localSize + cdSize + 22);
  const view = new DataView(out.buffer);
  let pos = 0;

  for (const p of prepared) {
    view.setUint32(pos, 0x04034b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 0x0800, true);
    view.setUint16(pos + 8, 0, true);
    view.setUint32(pos + 14, p.crc, true);
    view.setUint32(pos + 18, p.data.length, true);
    view.setUint32(pos + 22, p.data.length, true);
    view.setUint16(pos + 26, p.nameBytes.length, true);
    pos += 30;
    out.set(p.nameBytes, pos);
    pos += p.nameBytes.length;
    out.set(p.data, pos);
    pos += p.data.length;
  }

  const cdStart = pos;
  for (const p of prepared) {
    view.setUint32(pos, 0x02014b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 20, true);
    view.setUint16(pos + 8, 0x0800, true);
    view.setUint16(pos + 10, 0, true);
    view.setUint32(pos + 16, p.crc, true);
    view.setUint32(pos + 20, p.data.length, true);
    view.setUint32(pos + 24, p.data.length, true);
    view.setUint16(pos + 28, p.nameBytes.length, true);
    view.setUint32(pos + 42, p.offset, true);
    pos += 46;
    out.set(p.nameBytes, pos);
    pos += p.nameBytes.length;
  }

  view.setUint32(pos, 0x06054b50, true);
  view.setUint16(pos + 8, prepared.length, true);
  view.setUint16(pos + 10, prepared.length, true);
  view.setUint32(pos + 12, cdSize, true);
  view.setUint32(pos + 16, cdStart, true);
  return out;
}

describe('@yudaocode/univer-boards v1.6.219 private brainstorm, viewport follow/spotlight, structured voting & PDF/PPTX tiler', () => {
  it('supports Private Brainstorming mode masking other collaborators stickies until Facilitator Reveal with full Undo/Redo', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const instanceService = injector.get(IUniverInstanceService);

    const unit = instanceService.createUnit<
      Partial<ReturnType<typeof createDefaultBoardUnitData>>,
      BoardUnitModel
    >(UniverInstanceType.UNIVER_BOARD, { id: 'board-brainstorm', name: 'Brainstorm Spec' });

    expect(
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        elements: [
          {
            id: 'sticky-alice',
            type: 'sticky',
            text: 'Alice 独立思考方案',
            author: 'Alice',
            authorId: 'user-alice',
            x: 120,
            y: 120,
          },
          {
            id: 'sticky-bob',
            type: 'sticky',
            text: 'Bob 未公开创意',
            author: 'Bob',
            authorId: 'user-bob',
            x: 340,
            y: 120,
          },
        ],
      })
    ).toBe(true);

    const aliceSticky = unit.getElement('sticky-alice') as IBoardStickyElement;
    const bobSticky = unit.getElement('sticky-bob') as IBoardStickyElement;

    // Before brainstorm starts, nobody is masked
    expect(isStickyMaskedForViewer(bobSticky, unit.getBrainstormConfig(), 'user-alice')).toBe(false);

    // 1. Start private brainstorm
    expect(
      commandService.syncExecuteCommand(StartPrivateBrainstormCommand.id, {
        hideAuthorNames: true,
        facilitatorId: 'user-alice',
      })
    ).toBe(true);
    expect(unit.getBrainstormConfig()).toEqual({
      active: true,
      hideAuthorNames: true,
      revealed: false,
      facilitatorId: 'user-alice',
    });

    // Alice sees her own sticky, while Bob's sticky is masked for Alice (and vice versa)
    expect(isStickyMaskedForViewer(aliceSticky, unit.getBrainstormConfig(), 'user-alice')).toBe(false);
    expect(isStickyMaskedForViewer(bobSticky, unit.getBrainstormConfig(), 'user-alice')).toBe(true);
    expect(isStickyMaskedForViewer(bobSticky, unit.getBrainstormConfig(), 'user-bob')).toBe(false);
    expect(isStickyMaskedForViewer(aliceSticky, unit.getBrainstormConfig(), 'user-bob')).toBe(true);

    // 2. Facilitator reveals all stickies simultaneously
    expect(commandService.syncExecuteCommand(RevealPrivateBrainstormCommand.id)).toBe(true);
    expect(unit.getBrainstormConfig()?.revealed).toBe(true);
    expect(isStickyMaskedForViewer(bobSticky, unit.getBrainstormConfig(), 'user-alice')).toBe(false);
    expect(isStickyMaskedForViewer(aliceSticky, unit.getBrainstormConfig(), 'user-bob')).toBe(false);

    // 3. Undo & Redo reveal
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(unit.getBrainstormConfig()?.revealed).toBe(false);
    expect(isStickyMaskedForViewer(bobSticky, unit.getBrainstormConfig(), 'user-alice')).toBe(true);

    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(unit.getBrainstormConfig()?.revealed).toBe(true);
    expect(isStickyMaskedForViewer(bobSticky, unit.getBrainstormConfig(), 'user-alice')).toBe(false);

    // 4. Stop private brainstorm
    expect(commandService.syncExecuteCommand(StopPrivateBrainstormCommand.id)).toBe(true);
    expect(unit.getBrainstormConfig()?.active).toBe(false);

    univer.dispose();
  });

  it('syncs viewport automatically during Collaborator Follow and Facilitator Spotlight', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const injector = univer.__getInjector();
    const instanceService = injector.get(IUniverInstanceService);
    const selectionService = injector.get(IBoardSelectionService);

    const unit = instanceService.createUnit<
      Partial<ReturnType<typeof createDefaultBoardUnitData>>,
      BoardUnitModel
    >(UniverInstanceType.UNIVER_BOARD, {
      id: 'board-spotlight',
      viewport: { panX: 20, panY: 30, zoom: 1 },
    });

    selectionService.setCurrentUserId('viewer-me', '王工');

    // 1. Follow a specific remote collaborator
    selectionService.updateRemoteCollaborator({
      userId: 'collab-lin',
      userName: '林工',
      color: '#2563EB',
      viewport: { panX: 360, panY: -140, zoom: 1.45 },
      cursor: { x: 420, y: 260 },
    });
    expect(selectionService.getCollaborators()).toHaveLength(1);

    selectionService.setFollowingUser('collab-lin');
    expect(unit.getViewport()).toEqual({ panX: 360, panY: -140, zoom: 1.45 });
    expect(selectionService.resolveEffectiveViewport({ panX: 0, panY: 0, zoom: 1 })).toEqual({
      panX: 360,
      panY: -140,
      zoom: 1.45,
    });

    // Followed user pans/zooms -> local viewport follows automatically
    selectionService.updateRemoteCollaborator({
      userId: 'collab-lin',
      userName: '林工',
      color: '#2563EB',
      viewport: { panX: 520, panY: -220, zoom: 1.8 },
    });
    expect(unit.getViewport()).toEqual({ panX: 520, panY: -220, zoom: 1.8 });

    // 2. Facilitator activates Spotlight -> overrides follow and tracks host viewport
    selectionService.updateRemoteCollaborator({
      userId: 'facilitator-host',
      userName: '主讲架构师',
      color: '#7C3AED',
      viewport: { panX: -180, panY: 95, zoom: 0.85 },
    });
    selectionService.setSpotlightHost('facilitator-host');
    expect(selectionService.getSpotlightState()).toEqual({
      spotlightHostId: 'facilitator-host',
      followingUserId: null,
    });
    expect(unit.getViewport()).toEqual({ panX: -180, panY: 95, zoom: 0.85 });

    selectionService.updateRemoteCollaborator({
      userId: 'facilitator-host',
      userName: '主讲架构师',
      color: '#7C3AED',
      viewport: { panX: -310, panY: 40, zoom: 1.15 },
    });
    expect(unit.getViewport()).toEqual({ panX: -310, panY: 40, zoom: 1.15 });

    // Removing remote host clears spotlight state cleanly
    selectionService.removeRemoteCollaborator('facilitator-host');
    expect(selectionService.getSpotlightState().spotlightHostId).toBeNull();
    expect(selectionService.resolveEffectiveViewport(unit.getViewport())).toEqual({
      panX: -310,
      panY: 40,
      zoom: 1.15,
    });

    univer.dispose();
  });

  it('enforces per-user vote quota in Structured Voting Sessions and computes ranked leaderboard accurately', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const univerAPI = FUniver.newAPI(univer);
    const board = univerAPI.createBoard({ id: 'board-voting', name: 'Workshop Voting' });
    const commandService = univer.__getInjector().get(ICommandService);

    board.addElements([
      {
        id: 'frame-retro-1',
        type: 'frame',
        title: '01 · 架构演进候选池',
        x: 80,
        y: 80,
        width: 800,
        height: 500,
      },
      {
        id: 'st-opt-a',
        type: 'sticky',
        text: '引入读写分离弹性连接池',
        color: 'yellow',
        frameId: 'frame-retro-1',
        x: 120,
        y: 160,
        votes: [],
      },
      {
        id: 'st-opt-b',
        type: 'sticky',
        text: '多活边缘网关就近路由',
        color: 'green',
        frameId: 'frame-retro-1',
        x: 340,
        y: 160,
        votes: [],
      },
      {
        id: 'st-opt-c',
        type: 'sticky',
        text: '全链路灰度流量染色',
        color: 'blue',
        frameId: 'frame-retro-1',
        x: 560,
        y: 160,
        votes: [],
      },
      {
        id: 'st-outside',
        type: 'sticky',
        text: '画框外杂项便签',
        color: 'pink',
        x: 1200,
        y: 160,
        votes: [],
      },
    ]);

    // Start voting session with maxVotesPerUser: 2 scoped to frame-retro-1
    expect(
      commandService.syncExecuteCommand(StartBoardVotingSessionCommand.id, {
        title: 'Q3 技术债治理优先级投票',
        maxVotesPerUser: 2,
        targetFrameId: 'frame-retro-1',
      })
    ).toBe(true);

    // Voter 1 casts 2 votes, 3rd vote is strictly rejected
    expect(
      commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
        elementId: 'st-opt-b',
        voterId: 'voter-1',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
        elementId: 'st-opt-a',
        voterId: 'voter-1',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
        elementId: 'st-opt-c',
        voterId: 'voter-1',
      })
    ).toBe(false);

    // Voting outside targetFrameId is rejected
    expect(
      commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
        elementId: 'st-outside',
        voterId: 'voter-2',
      })
    ).toBe(false);

    // Voter 2 puts both votes on st-opt-b, 3rd vote rejected
    expect(
      commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
        elementId: 'st-opt-b',
        voterId: 'voter-2',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
        elementId: 'st-opt-b',
        voterId: 'voter-2',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
        elementId: 'st-opt-a',
        voterId: 'voter-2',
      })
    ).toBe(false);

    // End session -> further votes rejected
    expect(commandService.syncExecuteCommand(EndBoardVotingSessionCommand.id)).toBe(true);
    expect(board.save().votingSession?.active).toBe(false);
    expect(board.save().votingSession?.endedAt).toBeTruthy();
    expect(
      commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
        elementId: 'st-opt-c',
        voterId: 'voter-3',
      })
    ).toBe(false);

    // Ranked leaderboard aggregation
    const ranked = computeBoardVotingLeaderboard(board.save());
    expect(ranked).toHaveLength(3);
    expect(ranked[0]).toMatchObject({
      rank: 1,
      elementId: 'st-opt-b',
      text: '多活边缘网关就近路由',
      voteCount: 3,
      frameTitle: '01 · 架构演进候选池',
      color: 'green',
    });
    expect(ranked[1]).toMatchObject({
      rank: 2,
      elementId: 'st-opt-a',
      voteCount: 1,
    });
    expect(ranked[2]).toMatchObject({
      rank: 3,
      elementId: 'st-opt-c',
      voteCount: 0,
    });

    univer.dispose();
  });

  it('round-trips exported .pptx slides (plus tables & media images) into tiled Frames & native elements via importPptxBytesToBoardElements', async () => {
    const sampleSnap = createSampleArchitectureBoardData();
    const pptxBytes = exportBoardToPptxBytes(sampleSnap);

    const imported = await importPptxBytesToBoardElements(pptxBytes, {
      originX: 100,
      originY: 100,
      columns: 2,
    });

    const frames = imported.filter((el): el is IBoardFrameElement => el.type === 'frame');
    const shapes = imported.filter((el): el is IBoardShapeElement => el.type === 'shape');

    expect(frames).toHaveLength(4);
    expect(frames[0].title).toContain('01 · 云原生微服务系统架构图');
    expect(frames[1].title).toContain('02 ·');
    expect(frames[2].title).toContain('03 ·');
    expect(frames[3].title).toContain('04 ·');
    expect(shapes.length).toBeGreaterThanOrEqual(12);

    // Verify 2x2 non-overlapping grid placement
    for (let i = 0; i < frames.length; i += 1) {
      for (let j = i + 1; j < frames.length; j += 1) {
        expect(rectsOverlap(frames[i], frames[j])).toBe(false);
      }
    }

    // Verify custom slide containing <a:tbl> table, <p:pic> media image, and <p:sp> text box
    const customSlideXml = [
      '<?xml version="1.0" encoding="UTF-8"?>',
      '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
      '<p:cSld><p:spTree>',
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr txBox="1"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="228600"/><a:ext cx="8000000" cy="500000"/></a:xfrm><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:p><a:r><a:rPr sz="2000" b="1"/><a:t>季度容量指标汇报</a:t></a:r></a:p></p:txBody></p:sp>',
      '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="容量矩阵"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="457200" y="1200000"/><a:ext cx="6000000" cy="2400000"/></p:xfrm><a:graphic><a:graphicData><a:tbl><a:tr><a:tc><a:txBody><a:p><a:r><a:t>服务</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:p><a:r><a:t>峰值 QPS</a:t></a:r></a:p></a:txBody></a:tc></a:tr><a:tr><a:tc><a:txBody><a:p><a:r><a:t>网关</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:p><a:r><a:t>85,000</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>',
      '<p:pic><p:nvPicPr><p:cNvPr id="4" name="Topology" descr="架构拓扑插图"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/></p:blipFill><p:spPr><a:xfrm><a:off x="7000000" y="1200000"/><a:ext cx="3600000" cy="2400000"/></a:xfrm></p:spPr></p:pic>',
      '</p:spTree></p:cSld></p:sld>',
    ].join('');

    const customDeckBytes = buildMinimalStoreZip([
      {
        name: 'ppt/presentation.xml',
        content:
          '<p:presentation xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>',
      },
      {
        name: 'ppt/_rels/presentation.xml.rels',
        content:
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="slides/slide1.xml"/></Relationships>',
      },
      { name: 'ppt/slides/slide1.xml', content: customSlideXml },
      {
        name: 'ppt/slides/_rels/slide1.xml.rels',
        content:
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Target="../media/diagram.svg"/></Relationships>',
      },
      {
        name: 'ppt/media/diagram.svg',
        content: '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="80"><rect width="120" height="80" fill="#DBEAFE"/></svg>',
      },
    ]);

    const richElements = await importDeckOrPdfToBoardFrames(customDeckBytes, 'deck.pptx');
    const richFrame = richElements.find((e): e is IBoardFrameElement => e.type === 'frame')!;
    const richText = richElements.find((e): e is IBoardTextElement => e.type === 'text')!;
    const richTable = richElements.find((e): e is IBoardTableElement => e.type === 'table')!;
    const richImage = richElements.find((e): e is IBoardImageElement => e.type === 'image')!;

    expect(richFrame.title).toBe('01 · 季度容量指标汇报');
    expect(richText.text).toBe('季度容量指标汇报');
    expect(richTable.headers).toEqual(['服务', '峰值 QPS']);
    expect(richTable.rows).toEqual([['网关', '85,000']]);
    expect(richImage.src.startsWith('data:image/svg+xml;base64,')).toBe(true);
  });

  it('tiles multi-page PDF documents into ordered board review Frames via importPdfBytesToBoardElements and ImportDocumentPagesToBoardCommand', async () => {
    const pdfDoc = await PDFDocument.create();
    pdfDoc.setTitle('Architecture Review Spec');
    const page1 = pdfDoc.addPage([595, 842]);
    page1.drawText('Gateway Failover Checklist', { x: 48, y: 780, size: 16 });
    const page2 = pdfDoc.addPage([595, 842]);
    page2.drawText('Database Sharding Plan', { x: 48, y: 780, size: 16 });
    const page3 = pdfDoc.addPage([842, 595]);
    page3.drawText('Load Test Summary', { x: 48, y: 520, size: 16 });

    const pdfBytes = await pdfDoc.save();
    const elements = await importPdfBytesToBoardElements(pdfBytes, {
      originX: 60,
      originY: 60,
      columns: 2,
    });

    const frames = elements.filter((e): e is IBoardFrameElement => e.type === 'frame');
    expect(frames).toHaveLength(3);
    expect(frames[0].title).toBe('PDF 第 1 页 (595×842)');
    expect(frames[1].title).toBe('PDF 第 2 页 (595×842)');
    expect(frames[2].title).toBe('PDF 第 3 页 (842×595)');

    for (let i = 0; i < frames.length; i += 1) {
      for (let j = i + 1; j < frames.length; j += 1) {
        expect(rectsOverlap(frames[i], frames[j])).toBe(false);
      }
    }

    const extractedTexts = elements
      .filter((e): e is IBoardTextElement => e.type === 'text')
      .map((t) => t.text);
    expect(extractedTexts.some((t) => t.includes('Gateway Failover Checklist'))).toBe(true);
    expect(extractedTexts.some((t) => t.includes('Database Sharding Plan'))).toBe(true);

    // Execute via ImportDocumentPagesToBoardCommand + Undo/Redo
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const instanceService = injector.get(IUniverInstanceService);
    const unit = instanceService.createUnit<
      Partial<ReturnType<typeof createDefaultBoardUnitData>>,
      BoardUnitModel
    >(UniverInstanceType.UNIVER_BOARD, { id: 'board-pdf-cmd' });

    expect(
      await commandService.executeCommand(ImportDocumentPagesToBoardCommand.id, {
        fileBytes: pdfBytes,
        fileName: 'review.pdf',
        columns: 3,
      })
    ).toBe(true);
    expect(unit.getFramesOrdered()).toHaveLength(3);

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(unit.getFramesOrdered()).toHaveLength(0);

    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(unit.getFramesOrdered()).toHaveLength(3);

    univer.dispose();
  });
});
