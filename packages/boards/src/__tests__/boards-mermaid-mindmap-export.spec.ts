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
  AddBoardCommentCommand,
  AddBoardElementsCommand,
  AddMindmapChildCommand,
  AddMindmapSiblingCommand,
  AlignBoardElementsCommand,
  type BoardUnitModel,
  computeBoardConnectorPath,
  createDefaultBoardUnitData,
  createSampleArchitectureBoardData,
  DeleteBoardElementsCommand,
  exportBoardToCsv,
  exportBoardToMermaid,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToRasterDataUrl,
  exportBoardToSvg,
  GroupBoardElementsInFrameCommand,
  type IBoardConnectorElement,
  type IBoardEntityCardElement,
  type IBoardFrameElement,
  type IBoardMindmapElement,
  type IBoardShapeElement,
  type IBoardStickyElement,
  importCsvToBoardStickies,
  ImportMermaidToBoardCommand,
  LayoutBoardMindmapCommand,
  layoutBoardMindmap,
  MERMAID_PRESET_TEMPLATES,
  parseMermaidToBoardElements,
  ReplaceBoardSnapshotCommand,
  SetBoardViewportCommand,
  UniverBoardsPlugin,
  UpdateBoardElementsCommand,
  VoteBoardStickyCommand,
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

describe('@yudaocode/univer-boards core unit model, Mermaid engine, mindmap, router & exporters', () => {
  it('registers BoardUnitModel on UniverInstanceType.UNIVER_BOARD (6) and builds rich architecture showcase preset', () => {
    expect(UniverInstanceType.UNIVER_BOARD).toBe(6);

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const instanceService = univer.__getInjector().get(IUniverInstanceService);
    const preset = createSampleArchitectureBoardData();
    const unit = instanceService.createUnit<typeof preset, BoardUnitModel>(
      UniverInstanceType.UNIVER_BOARD,
      preset
    );

    expect(unit.type).toBe(UniverInstanceType.UNIVER_BOARD);
    expect(unit.getFramesOrdered()).toHaveLength(4);
    expect(unit.getElementsOrdered().some((e) => e.type === 'swimlane')).toBe(true);
    expect(unit.getElementsOrdered().some((e) => e.type === 'sticky')).toBe(true);
    expect(unit.getElementsOrdered().some((e) => e.type === 'entityCard')).toBe(true);
    expect(unit.getElementsOrdered().some((e) => e.type === 'mindmap')).toBe(true);
    expect(unit.getElementsOrdered().some((e) => e.type === 'chart')).toBe(true);
    expect(unit.getElementsOrdered().some((e) => e.type === 'table')).toBe(true);
    expect(unit.getComments()).toHaveLength(1);

    univer.dispose();
  });

  it('parses Mermaid flowchart with subgraph, node shapes, and edge labels into editable elements and round-trips back to Mermaid', () => {
    const code = `flowchart TD
      subgraph GatewayLayer [接入网关层]
        A([客户端请求]) -->|HTTPS| B{{流量网关}}
      end
      B -- 鉴权通过 --> C[订单服务]
      B -.->|鉴权失败| D{风控拦截}
      C ==> E[(订单主库)]`;

    const elements = parseMermaidToBoardElements(code, { originX: 60, originY: 60 });
    const frames = elements.filter((e): e is IBoardFrameElement => e.type === 'frame');
    const shapes = elements.filter((e): e is IBoardShapeElement => e.type === 'shape');
    const connectors = elements.filter((e): e is IBoardConnectorElement => e.type === 'connector');

    expect(frames).toHaveLength(1);
    expect(frames[0].title).toBe('接入网关层');
    expect(shapes).toHaveLength(5);

    const byText = new Map(shapes.map((s) => [s.text, s]));
    expect(byText.get('客户端请求')?.shapeType).toBe('roundRect');
    expect(byText.get('流量网关')?.shapeType).toBe('hexagon');
    expect(byText.get('订单服务')?.shapeType).toBe('rect');
    expect(byText.get('风控拦截')?.shapeType).toBe('diamond');
    expect(byText.get('订单主库')?.shapeType).toBe('cylinder');

    // Frame encloses subgraph child shapes
    const gwShape = byText.get('流量网关')!;
    expect(gwShape.frameId).toBe(frames[0].id);
    expect(gwShape.x).toBeGreaterThanOrEqual(frames[0].x);
    expect(gwShape.x + gwShape.width).toBeLessThanOrEqual(frames[0].x + frames[0].width);

    expect(connectors).toHaveLength(4);
    expect(connectors.some((c) => c.label === '鉴权通过')).toBe(true);
    expect(connectors.some((c) => c.label === '鉴权失败' && c.dashed === true)).toBe(true);
    expect(connectors.some((c) => c.strokeWidth === 3)).toBe(true);

    // Reverse compile back to Mermaid and verify re-parse round-trip
    const snap = createDefaultBoardUnitData({
      elements: Object.fromEntries(elements.map((e) => [e.id, e])),
      elementOrder: elements.map((e) => e.id),
      frameOrder: frames.map((f) => f.id),
    });
    const emitted = exportBoardToMermaid(snap);
    expect(emitted).toContain('flowchart TD');
    expect(emitted).toContain('subgraph');
    expect(emitted).toContain('接入网关层');
    expect(emitted).toContain('|鉴权通过|');

    const reparsed = parseMermaidToBoardElements(emitted);
    expect(reparsed.filter((e) => e.type === 'shape')).toHaveLength(5);
    expect(reparsed.filter((e) => e.type === 'frame')).toHaveLength(1);
    expect(reparsed.filter((e) => e.type === 'connector')).toHaveLength(4);
  });

  it('parses Mermaid sequenceDiagram into participant/actor headers, lifelines, step-ordered vertical messages, and Note stickies', () => {
    const seqCode = MERMAID_PRESET_TEMPLATES.find((t) => t.diagramType === 'sequenceDiagram')!.code;
    const elements = parseMermaidToBoardElements(seqCode);

    const headers = elements.filter((e): e is IBoardShapeElement => e.type === 'shape');
    expect(headers).toHaveLength(4);
    expect(headers[0].shapeType).toBe('actor');
    expect(headers[1].shapeType).toBe('roundRect');

    const notes = elements.filter((e): e is IBoardStickyElement => e.type === 'sticky');
    expect(notes).toHaveLength(1);
    expect(notes[0].text).toContain('分布式锁');

    const messages = elements.filter(
      (e): e is IBoardConnectorElement =>
        e.type === 'connector' && e.metadata?.mermaidRole === 'message'
    );
    expect(messages).toHaveLength(5);
    for (let i = 1; i < messages.length; i += 1) {
      expect(messages[i].y).toBeGreaterThan(messages[i - 1].y);
    }

    const snap = createDefaultBoardUnitData({
      elements: Object.fromEntries(elements.map((e) => [e.id, e])),
      elementOrder: elements.map((e) => e.id),
    });
    const reverseSeq = exportBoardToMermaid(snap);
    expect(reverseSeq).toContain('sequenceDiagram');
    expect(reverseSeq).toContain('actor User');
  });

  it('parses Mermaid classDiagram into UML entityCards and proper UML markers, and round-trips cleanly', () => {
    const clsCode = MERMAID_PRESET_TEMPLATES.find((t) => t.diagramType === 'classDiagram')!.code;
    const elements = parseMermaidToBoardElements(clsCode);

    const cards = elements.filter(
      (e): e is IBoardEntityCardElement => e.type === 'entityCard' && e.cardKind === 'uml'
    );
    const rels = elements.filter((e): e is IBoardConnectorElement => e.type === 'connector');

    expect(cards).toHaveLength(4);
    const repoCard = cards.find((c) => c.title === 'OrderRepository');
    expect(repoCard?.stereotype).toBe('interface');
    expect(repoCard?.methods?.length).toBeGreaterThanOrEqual(2);

    expect(rels.some((r) => r.startMarker === 'triangle')).toBe(true);
    expect(rels.some((r) => r.endMarker === 'arrow' && r.dashed === true)).toBe(true);

    const snap = createDefaultBoardUnitData({
      elements: Object.fromEntries(elements.map((e) => [e.id, e])),
      elementOrder: elements.map((e) => e.id),
    });
    const reverseClass = exportBoardToMermaid(snap);
    expect(reverseClass).toContain('classDiagram');
    expect(reverseClass).toContain('<<interface>>');
    expect(reverseClass).toContain('<|--');

    const reparsed = parseMermaidToBoardElements(reverseClass);
    expect(reparsed.filter((e) => e.type === 'entityCard')).toHaveLength(4);
  });

  it('parses Mermaid erDiagram into ERD entityCards with PK/FK fields and Crows Foot connectors, and round-trips cleanly', () => {
    const erCode = MERMAID_PRESET_TEMPLATES.find((t) => t.diagramType === 'erDiagram')!.code;
    const elements = parseMermaidToBoardElements(erCode);

    const cards = elements.filter(
      (e): e is IBoardEntityCardElement => e.type === 'entityCard' && e.cardKind === 'erd'
    );
    const conns = elements.filter((e): e is IBoardConnectorElement => e.type === 'connector');

    expect(cards).toHaveLength(4);
    const orderCard = cards.find((c) => c.title === 'ORDER')!;
    expect(orderCard.fields.find((f) => f.name === 'id')?.pk).toBe(true);
    expect(orderCard.fields.find((f) => f.name === 'customer_id')?.fk).toBe(true);

    expect(conns).toHaveLength(3);
    expect(
      conns.every(
        (c) => c.startMarker === 'crowsFootOne' && c.endMarker === 'crowsFootMany'
      )
    ).toBe(true);

    const snap = createDefaultBoardUnitData({
      elements: Object.fromEntries(elements.map((e) => [e.id, e])),
      elementOrder: elements.map((e) => e.id),
    });
    const reverseEr = exportBoardToMermaid(snap);
    expect(reverseEr).toContain('erDiagram');
    expect(reverseEr).toContain('||--o{');
    expect(reverseEr).toContain('PK');
    expect(reverseEr).toContain('FK');

    const reparsed = parseMermaidToBoardElements(reverseEr);
    expect(reparsed.filter((e) => e.type === 'entityCard')).toHaveLength(4);
    expect(reparsed.filter((e) => e.type === 'connector')).toHaveLength(3);
  });

  it('parses Mermaid mindmap and lays out hierarchical mindmap trees with zero overlapping nodes', () => {
    const mmCode = MERMAID_PRESET_TEMPLATES.find((t) => t.diagramType === 'mindmap')!.code;
    const elements = parseMermaidToBoardElements(mmCode);

    const nodes = elements.filter((e): e is IBoardMindmapElement => e.type === 'mindmap');
    expect(nodes.length).toBeGreaterThanOrEqual(12);

    // Pairwise check: zero bounding-box overlap between any two mindmap nodes!
    for (let i = 0; i < nodes.length; i += 1) {
      for (let j = i + 1; j < nodes.length; j += 1) {
        expect(rectsOverlap(nodes[i], nodes[j])).toBe(false);
      }
    }

    const snap = createDefaultBoardUnitData({
      elements: Object.fromEntries(nodes.map((n) => [n.id, n])),
      elementOrder: nodes.map((n) => n.id),
    });
    const reverseMm = exportBoardToMermaid(snap);
    expect(reverseMm).toContain('mindmap');
    expect(reverseMm).toContain('root((智能白板路线图))');

    const reparsed = parseMermaidToBoardElements(reverseMm);
    expect(reparsed.length).toBe(nodes.length);

    // Map-based overload test
    const laidMap = layoutBoardMindmap(snap.elements);
    expect(Object.keys(laidMap)).toHaveLength(nodes.length);
  });

  it('computes strictly axis-aligned Manhattan segments for orthogonal smart connectors including obstacle detours', () => {
    const elements = {
      src: {
        id: 'src',
        type: 'shape' as const,
        shapeType: 'rect' as const,
        text: 'Source',
        fill: '#EFF6FF',
        stroke: '#2563EB',
        strokeWidth: 2,
        textColor: '#1E293B',
        x: 400,
        y: 200,
        width: 140,
        height: 60,
      },
      dst: {
        id: 'dst',
        type: 'shape' as const,
        shapeType: 'rect' as const,
        text: 'Target Behind Source',
        fill: '#EFF6FF',
        stroke: '#2563EB',
        strokeWidth: 2,
        textColor: '#1E293B',
        x: 120,
        y: 210,
        width: 140,
        height: 60,
      },
    };

    const orthoConn: IBoardConnectorElement = {
      id: 'c1',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'src', port: 'right' },
      to: { elementId: 'dst', port: 'left' },
      stroke: '#334155',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 120,
      y: 200,
      width: 420,
      height: 70,
    };

    const routed = computeBoardConnectorPath(orthoConn, elements);
    expect(routed.points.length).toBeGreaterThanOrEqual(4);
    for (let i = 0; i < routed.points.length - 1; i += 1) {
      const a = routed.points[i];
      const b = routed.points[i + 1];
      const isHorizontal = Math.abs(a.y - b.y) < 1e-4;
      const isVertical = Math.abs(a.x - b.x) < 1e-4;
      expect(isHorizontal || isVertical).toBe(true);
    }

    const curved = computeBoardConnectorPath({ ...orthoConn, routeType: 'curved' }, elements);
    expect(curved.svgPath).toContain(' C ');
  });

  it('executes board editing commands, sticky voting, frame grouping, mindmap expansion, alignment, and full Undo/Redo', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const instanceService = injector.get(IUniverInstanceService);

    const unit = instanceService.createUnit<Partial<ReturnType<typeof createDefaultBoardUnitData>>, BoardUnitModel>(
      UniverInstanceType.UNIVER_BOARD,
      { id: 'board-cmd-spec', name: 'Command Test Board' }
    );

    // 1. Add sticky notes & mindmap root
    expect(
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        elements: [
          { id: 'st-1', type: 'sticky', text: '方案 A', x: 100, y: 120, votes: [] },
          { id: 'st-2', type: 'sticky', text: '方案 B', x: 340, y: 180, votes: [] },
          { id: 'st-3', type: 'sticky', text: '方案 C', x: 580, y: 240, votes: [] },
          { id: 'mm-1', type: 'mindmap', text: '核心目标', x: 200, y: 460 },
        ],
      })
    ).toBe(true);
    expect(unit.getElementsOrdered()).toHaveLength(4);

    // 2. Sticky voting + Undo/Redo
    expect(
      commandService.syncExecuteCommand(VoteBoardStickyCommand.id, {
        elementId: 'st-1',
        voterId: 'alice',
      })
    ).toBe(true);
    expect((unit.getElement('st-1') as IBoardStickyElement).votes).toEqual(['alice']);

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect((unit.getElement('st-1') as IBoardStickyElement).votes).toEqual([]);

    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect((unit.getElement('st-1') as IBoardStickyElement).votes).toEqual(['alice']);

    // 3. Align & group elements inside Frame + Undo/Redo
    expect(
      commandService.syncExecuteCommand(AlignBoardElementsCommand.id, {
        elementIds: ['st-1', 'st-2', 'st-3'],
        alignment: 'top',
      })
    ).toBe(true);
    expect(unit.getElement('st-2')?.y).toBe(120);
    expect(unit.getElement('st-3')?.y).toBe(120);

    expect(
      commandService.syncExecuteCommand(GroupBoardElementsInFrameCommand.id, {
        elementIds: ['st-1', 'st-2', 'st-3'],
        frameId: 'frame-grouped',
        title: '共创投票分组',
      })
    ).toBe(true);
    expect(unit.getFramesOrdered().map((f) => f.id)).toEqual(['frame-grouped']);
    expect(unit.getElement('st-1')?.frameId).toBe('frame-grouped');

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(unit.getFramesOrdered()).toHaveLength(0);
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(unit.getFramesOrdered()).toHaveLength(1);

    // 4. Mindmap child + sibling commands + non-overlapping auto-layout
    expect(
      commandService.syncExecuteCommand(AddMindmapChildCommand.id, {
        parentId: 'mm-1',
        id: 'mm-child-1',
        text: '子阶段一',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(AddMindmapSiblingCommand.id, {
        nodeId: 'mm-child-1',
        id: 'mm-child-2',
        text: '子阶段二',
      })
    ).toBe(true);
    expect(commandService.syncExecuteCommand(LayoutBoardMindmapCommand.id, { rootId: 'mm-1' })).toBe(true);
    expect(rectsOverlap(unit.getElement('mm-child-1')!, unit.getElement('mm-child-2')!)).toBe(false);

    // 5. Update, Viewport, Comment, ImportMermaid, Delete, ReplaceSnapshot
    expect(
      commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        updates: [{ id: 'st-2', patch: { text: '方案 B（已评审）' } }],
      })
    ).toBe(true);
    expect((unit.getElement('st-2') as IBoardStickyElement).text).toBe('方案 B（已评审）');

    expect(
      commandService.syncExecuteCommand(SetBoardViewportCommand.id, {
        panX: 120,
        panY: 80,
        zoom: 1.25,
      })
    ).toBe(true);
    expect(unit.getViewport()).toEqual({ panX: 120, panY: 80, zoom: 1.25 });

    expect(
      commandService.syncExecuteCommand(AddBoardCommentCommand.id, {
        x: 200,
        y: 160,
        text: '确认排期优先级',
        author: 'PM',
      })
    ).toBe(true);
    expect(unit.getComments()).toHaveLength(1);

    expect(
      commandService.syncExecuteCommand(ImportMermaidToBoardCommand.id, {
        mermaidCode: 'flowchart LR\n  S1[网关] --> S2[(缓存)]',
        originX: 800,
        originY: 120,
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
        elementIds: ['st-3'],
      })
    ).toBe(true);
    expect(unit.getElement('st-3')).toBeUndefined();

    const freshSnap = createDefaultBoardUnitData({ id: unit.getUnitId(), name: 'Replaced' });
    expect(
      commandService.syncExecuteCommand(ReplaceBoardSnapshotCommand.id, {
        snapshot: freshSnap,
      })
    ).toBe(true);
    expect(unit.getName()).toBe('Replaced');

    univer.dispose();
  });

  it('exports valid SVG, single & multi-page per-Frame PDF, ZIP OpenXML PPTX with slide XMLs, RFC-4180 CSV, and Facade API', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const univerAPI = FUniver.newAPI(univer);
    const exportedEvents: string[] = [];
    univerAPI.addEvent(univerAPI.Event.BoardExported, (params) => {
      exportedEvents.push(params.format);
    });

    const board = univerAPI.createBoard(createSampleArchitectureBoardData());
    expect(univerAPI.getActiveBoard()?.getId()).toBe(board.getId());

    // 1. Standalone SVG (full board & per-frame)
    const fullSvg = univerAPI.exportBoardSvg();
    expect(fullSvg.startsWith('<svg ')).toBe(true);
    expect(fullSvg).toContain('board-marker-crowsFootMany');
    expect(fullSvg).toContain('01 · 云原生微服务系统架构图');

    const frameSvg = exportBoardToSvg(board.save(), { frameId: 'frame-erd' });
    expect(frameSvg).toContain('CUSTOMER');
    expect(frameSvg).not.toContain('Sprint 24 敏捷共创看板');

    // 2. PDF export: single full-board bounds page vs 4-page per-Frame PDF
    const singlePdfBytes = await exportBoardToPdfBytes(board.save(), { mode: 'full' });
    const singleDoc = await PDFDocument.load(singlePdfBytes);
    expect(singleDoc.getPageCount()).toBe(1);

    const multiFramePdfBytes = await univerAPI.exportBoardPdf({ mode: 'frames' });
    const multiDoc = await PDFDocument.load(multiFramePdfBytes);
    expect(multiDoc.getPageCount()).toBe(4);

    // 3. Pure-TS OpenXML PPTX export
    const pptxBytes = univerAPI.exportBoardPptx();
    expect(pptxBytes[0]).toBe(0x50); // 'P'
    expect(pptxBytes[1]).toBe(0x4b); // 'K'
    expect(pptxBytes[2]).toBe(0x03);
    expect(pptxBytes[3]).toBe(0x04);

    const pptxText = new TextDecoder('utf-8', { fatal: false }).decode(pptxBytes);
    expect(pptxText).toContain('[Content_Types].xml');
    expect(pptxText).toContain('ppt/presentation.xml');
    expect(pptxText).toContain('ppt/slides/slide1.xml');
    expect(pptxText).toContain('ppt/slides/slide4.xml');
    expect(pptxText).toContain('<p:sp>');
    expect(pptxText).toContain('<p:cxnSp>');

    // 4. CSV export & import round-trip
    const csv = board.exportCsv();
    expect(csv).toContain('id,type,frame,text,color,author,votes,tags_or_details');
    expect(csv).toContain('网关灰度自动化发布零故障完成');

    const csvImported = importCsvToBoardStickies(
      'text,color,author,votes\n"支持多行与,逗号便签",pink,周工,4\n压测通过,mint,王工,2'
    );
    expect(csvImported[0].type).toBe('frame');
    expect(csvImported.filter((e) => e.type === 'sticky')).toHaveLength(2);
    expect((csvImported[1] as IBoardStickyElement).text).toBe('支持多行与,逗号便签');

    // 5. Raster Data URL helper & Facade importBoardMermaid
    const dataUrl = await exportBoardToRasterDataUrl(board.save(), 'png', 1);
    expect(dataUrl.startsWith('data:image/')).toBe(true);

    expect(
      univerAPI.importBoardMermaid('flowchart TD\n  N1[新增节点] --> N2[下游服务]', {
        originX: 1800,
        originY: 120,
      })
    ).toBe(true);
    expect(exportedEvents).toEqual(['svg', 'pdf', 'pptx', 'csv']);

    univer.dispose();
  });
});
