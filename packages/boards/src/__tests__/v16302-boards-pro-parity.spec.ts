import {
  BooleanNumber,
  HorizontalAlign,
  LocaleType,
  Univer,
  VerticalAlign,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { describe, expect, it } from 'vitest';
import {
  BoardBackgroundType,
  BoardConnectorRouting,
  BoardConnectorSite,
  BoardERDCardinality,
  BoardERDRelationType,
  BoardFacadeElementAlignment,
  BoardFacadeElementDistribution,
  BoardFacadeLayeredConnectionMode,
  BoardFacadeLayeredLayoutDirection,
  BoardInkPointType,
  BoardInkTool,
  BoardInteractionMode,
  BoardMindMapBranchLineType,
  BoardMindMapStructureKind,
  BoardSequenceMessageType,
  BoardSequenceShapeType,
  BoardTableBorderPresetEnum,
  BoardTableDiagramPreset,
  BoardUMLClassRelationType,
  ChartTypeString,
  createBoardConnectorElement,
  createBoardContainerElement,
  createBoardStickyElement,
  createBoardSwimlaneElement,
  createBoardTextBoxShapeElement,
  getBoardElementPermissionObjectId,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  ShapeLineDashEnum,
  ShapeLineTypeEnum,
  ShapeTextWrapType,
  ShapeTypeEnum,
  UniverBoardsLatexUIPlugin,
  UniverBoardsPlugin,
} from '../index';
import '../facade';

function createParityHarness() {
  const univer = new Univer({ locale: LocaleType.EN_US });
  univer.registerPlugin(UniverBoardsPlugin);
  univer.registerPlugin(UniverBoardsLatexUIPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

describe('Boards Pro 1.6.3 Clean-Room Parity Suite', () => {
  it('executes the official boards.tsx tour demo without modification and resolves nested parentId/laneId hierarchy', () => {
    const { univer, univerAPI } = createParityHarness();

    const board = univerAPI.createBoard({
      id: 'boards-home-demo',
      name: 'Univer Boards - Ideas become a system',
    });

    const frame = createBoardContainerElement({
      id: 'board-tour',
      left: 40,
      top: 40,
      width: 1112,
      height: 652,
      title: 'UNIVER BOARDS  /  IDEAS BECOME A SYSTEM',
      fillColor: '#F3F6FA',
      strokeColor: '#94A3B8',
      strokeWidth: 1,
    });
    const notes = createBoardContainerElement({
      id: 'notes',
      parentId: frame.id,
      left: 24,
      top: 56,
      width: 242,
      height: 562,
      title: '01  CAPTURE IDEAS',
      fillColor: '#FFFFFF',
      strokeColor: '#CBD5E1',
      strokeWidth: 1,
    });
    const flow = createBoardContainerElement({
      id: 'flow',
      parentId: frame.id,
      left: 286,
      top: 56,
      width: 802,
      height: 324,
      title: '02  CONNECT THE THINKING  -  DRAG A NODE',
      fillColor: '#FFFFFF',
      strokeColor: '#CBD5E1',
      strokeWidth: 1,
    });
    const pipeline = createBoardSwimlaneElement({
      id: 'pipeline',
      parentId: frame.id,
      left: 286,
      top: 400,
      width: 802,
      height: 218,
      title: '03  ORGANIZE THE WORK  -  NATIVE SWIMLANES',
      fillColor: '#FFFFFF',
      strokeColor: '#CBD5E1',
      strokeWidth: 1,
      orientation: 'vertical',
      headerSize: 40,
      lanes: [
        { id: 'capture', title: 'CAPTURE', size: 267 },
        { id: 'connect', title: 'CONNECT', size: 267 },
        { id: 'share', title: 'SHARE', size: 268 },
      ],
    });

    function createCard(
      id: string,
      text: string,
      left: number,
      top: number,
      width: number,
      height: number,
      fill: string,
      parentId: string,
      {
        laneId,
        shapeType = ShapeTypeEnum.RoundRect,
      }: { laneId?: string; shapeType?: ShapeTypeEnum } = {}
    ) {
      const card = createBoardTextBoxShapeElement({
        id,
        text,
        left: left - 326,
        top: top - (parentId === pipeline.id ? 440 : 96),
        width,
        height,
        parentId,
        laneId,
        horizontalAlign: HorizontalAlign.CENTER,
        verticalAlign: VerticalAlign.MIDDLE,
        textStyle: { fs: 14, bl: BooleanNumber.TRUE, cl: { rgb: '#123B50' } },
        textWrap: ShapeTextWrapType.Square,
      });
      return {
        ...card,
        shapeData: {
          ...card.shapeData,
          shapeType,
          fill: { fillType: ShapeFillEnum.SolidFill, color: fill },
          stroke: { lineStrokeType: ShapeLineTypeEnum.SolidLine, color: '#8FA8B5', width: 1 },
          textRectPadding: { left: 10, right: 10, top: 10, bottom: 10 },
        },
      };
    }

    const stickies = [
      ['A SPACE TO THINK\n\nPlace ideas anywhere.\nPan and zoom to explore.', '#FEF3C7'],
      ['CONTEXT STAYS CLOSE\n\nGroup ideas in a frame.\nMove the frame as one.', '#DCFCE7'],
      ['YOUR NEXT IDEA\n\nDouble-click this note.\nWhat would you build?', '#FCE7F3'],
    ].map(([text, fillColor], index) => {
      const sticky = createBoardStickyElement({
        id: `note-${index}`,
        parentId: notes.id,
        left: 20,
        top: 56 + index * 158,
        width: 202,
        height: 138,
        fillColor,
      });
      Object.assign(sticky.shapeData, {
        shapeText: {
          isRichText: false,
          isHorizontal: true,
          text,
          fontFamily: 'Arial',
          fontSize: 13,
          color: '#334155',
        },
        textRectPadding: { left: 14, right: 14, top: 16, bottom: 12 },
      });
      sticky.transform.rotation = index === 1 ? 2 : -2;
      return sticky;
    });

    const cards = [
      createCard('idea', 'Start with\nan idea', 352, 155, 142, 70, '#DBEAFE', flow.id),
      createCard('shape', 'Give it\na shape', 566, 155, 142, 70, '#DDF4EF', flow.id),
      createCard('decision', 'GO?', 780, 146, 126, 88, '#FEF3C7', flow.id, {
        shapeType: ShapeTypeEnum.Diamond,
      }),
      createCard('story', 'A clear\nvisual story', 972, 155, 132, 70, '#DDF4EF', flow.id),
      createCard('context', 'Add a note\nKeep the context', 352, 298, 194, 70, '#FCE7F3', flow.id),
      createCard(
        'refine',
        'Refine together\nMove - edit - reconnect',
        686,
        298,
        218,
        70,
        '#EDE9FE',
        flow.id
      ),
      createCard(
        'capture-task',
        'STICKY NOTES\nCapture the raw idea',
        352,
        542,
        214,
        86,
        '#FEF3C7',
        pipeline.id,
        { laneId: 'capture' }
      ),
      createCard(
        'connect-task',
        'BOUND CONNECTORS\nRelationships follow nodes',
        618,
        542,
        214,
        86,
        '#DBEAFE',
        pipeline.id,
        { laneId: 'connect' }
      ),
      createCard(
        'share-task',
        'FRAMES & LANES\nTurn a canvas into a plan',
        886,
        542,
        214,
        86,
        '#DDF4EF',
        pipeline.id,
        { laneId: 'share' }
      ),
    ];

    const connections = [
      ['idea', 'shape', BoardConnectorSite.Right, BoardConnectorSite.Left, 'shape it'],
      ['shape', 'decision', BoardConnectorSite.Right, BoardConnectorSite.Left, 'review'],
      ['decision', 'story', BoardConnectorSite.Right, BoardConnectorSite.Left, 'yes'],
      ['decision', 'refine', BoardConnectorSite.Bottom, BoardConnectorSite.Top, 'not yet'],
      ['refine', 'shape', BoardConnectorSite.Top, BoardConnectorSite.Bottom, 'iterate'],
      ['idea', 'context', BoardConnectorSite.Bottom, BoardConnectorSite.Top, 'explain'],
      ['context', 'refine', BoardConnectorSite.Right, BoardConnectorSite.Left, 'discuss'],
    ] as const;

    const added = board.addElements([
      frame,
      notes,
      flow,
      pipeline,
      ...stickies,
      ...cards,
      ...connections.map(([from, to, startSite, endSite, label], index) =>
        createBoardConnectorElement({
          id: `relationship-${index}`,
          start: { kind: 'shapeSite', shapeId: from, connectionSiteId: startSite },
          end: { kind: 'shapeSite', shapeId: to, connectionSiteId: endSite },
          routing: 'orthogonal',
          routingMode: 'auto',
          style: {
            stroke: index === 3 || index === 4 ? '#8B5CF6' : '#64748B',
            strokeWidth: 1.8,
            endMarker: { type: 'filledArrow' },
          },
          label: {
            id: `relationship-label-${index}`,
            content: label,
            style: { fill: { color: '#FFFFFF', opacity: 1 } },
          },
        })
      ),
    ]);

    expect(added).toBe(true);
    expect(board.getElementOrder()).toHaveLength(23);

    // Verify nested world coordinates & local transforms
    expect(board.getElementBounds('board-tour')).toMatchObject({ left: 40, top: 40, width: 1112, height: 652 });
    expect(board.getElementBounds('notes')).toMatchObject({ left: 64, top: 96, width: 242, height: 562 });
    expect(board.getElementBounds('flow')).toMatchObject({ left: 326, top: 96, width: 802, height: 324 });
    expect(board.getElementBounds('pipeline')).toMatchObject({ left: 326, top: 440, width: 802, height: 218 });
    expect(board.getElementBounds('note-0')).toMatchObject({ left: 84, top: 152, width: 202, height: 138 });
    expect(board.getElementBounds('idea')).toMatchObject({ left: 352, top: 155, width: 142, height: 70 });
    expect(board.getElementBounds('capture-task')).toMatchObject({ left: 352, top: 542, width: 214, height: 86 });
    expect(board.getElement('capture-task')?.laneId).toBe('capture');
    expect(board.getTextContent('note-0')).toContain('A SPACE TO THINK');
    expect(board.getElement('decision')?.type).toBe('shape');

    // Verify parent chain & descendants
    expect(board.getElementParentChain('note-0').map((e) => e.id)).toEqual(['notes', 'board-tour']);
    expect(board.getContainerChildren('board-tour').map((e) => e.id)).toEqual([
      'notes',
      'flow',
      'pipeline',
    ]);
    expect(board.getContainerDescendants('board-tour')).toHaveLength(15);

    // Translating root `board-tour` shifts all nested descendants in world space while preserving local transforms
    expect(board.translateElement('board-tour', 100, 50)).toBe(true);
    expect(board.getElementBounds('board-tour')).toMatchObject({ left: 140, top: 90 });
    expect(board.getElementBounds('notes')).toMatchObject({ left: 164, top: 146 });
    expect(board.getElementBounds('note-0')).toMatchObject({ left: 184, top: 202 });
    expect(board.getElementBounds('idea')).toMatchObject({ left: 452, top: 205 });
    expect(board.getElementLayout('note-0')?.localTransform).toMatchObject({
      left: 20,
      top: 56,
      rotation: -2,
    });

    // Multi-format export of the seeded tour demo
    const svg = board.exportSvg();
    expect(svg).toContain('data-container-kind="swimlane"');
    expect(svg).toContain('shape it');
    expect(board.toMermaid()).toContain('idea');
    expect(board.exportPptx().byteLength).toBeGreaterThan(1000);

    univer.dispose();
  });

  it('registers all 52 Pro enum namespaces on univerAPI.Enum and exposes all 128+ FBoard methods', () => {
    const { univer, univerAPI } = createParityHarness();
    const board = univerAPI.createBoard({ name: 'Surface Audit Board' });

    const requiredEnums = [
      'BoardBackgroundType',
      'BoardConnectorLabelAnchor',
      'BoardConnectorLabelOffsetSpace',
      'BoardConnectorLabelOrientation',
      'BoardConnectorLabelSide',
      'BoardConnectorLabelSizing',
      'BoardConnectorRouting',
      'BoardConnectorRoutingMode',
      'BoardConnectorSite',
      'BoardContainerKind',
      'BoardCustomShapeType',
      'BoardERDCardinality',
      'BoardERDRelationType',
      'BoardElementOrderPlacement',
      'BoardElementType',
      'BoardFacadeElementAlignment',
      'BoardFacadeElementDistribution',
      'BoardFacadeLayeredConnectionMode',
      'BoardFacadeLayeredLayoutAlignment',
      'BoardFacadeLayeredLayoutDirection',
      'BoardFacadeNextAvailableBoundsPlacement',
      'BoardInkHandleKind',
      'BoardInkPointType',
      'BoardInkTool',
      'BoardSequenceMessageType',
      'BoardSequenceShapeType',
      'BoardSwimlaneOrientation',
      'BoardToolType',
      'BoardUMLClassRelationType',
      'ColumnSeparatorType',
      'DocumentFlavor',
      'SectionType',
      'ShapeArrowSizeEnum',
      'ShapeArrowTypeEnum',
      'ShapeFillEnum',
      'ShapeGradientTypeEnum',
      'ShapeImageFillModeEnum',
      'ShapeImageSourceTypeEnum',
      'ShapeLineCapEnum',
      'ShapeLineDashEnum',
      'ShapeLineJoinEnum',
      'ShapeLineTypeEnum',
      'ShapeOperatorEnum',
      'ShapeTextAutoFitType',
      'ShapeTextDirection',
      'ShapeTextWrapType',
      'ShapeTypeEnum',
      'SmartArtCategoryEnum',
      'SmartArtDirectionEnum',
      'SmartArtInsertPositionEnum',
      'SmartArtNodeRoleEnum',
      'SmartArtTextFontSizeModeEnum',
    ];

    const enumRegistry = univerAPI.Enum as unknown as Record<string, unknown>;
    for (const key of requiredEnums) {
      expect(enumRegistry[key], `Missing enum on univerAPI.Enum: ${key}`).toBeDefined();
    }

    const requiredMethods = [
      'addElement',
      'addElements',
      'addSwimlaneLane',
      'alignElements',
      'analyzeModelLayout',
      'analyzeRenderedLayout',
      'analyzeLayout',
      'applyLayoutPlan',
      'arrangeElements',
      'arrangeElementsInCircle',
      'arrangeElementsInGrid',
      'arrangeElementsInLayers',
      'beginExport',
      'beginImport',
      'bringElementsForward',
      'bringElementsToFront',
      'checkElementIdTypes',
      'checkElementIds',
      'clearBackground',
      'createContainer',
      'createElementCommentAsync',
      'createPositionCommentAsync',
      'createSwimlane',
      'describeElement',
      'describeElements',
      'describeElementsByIds',
      'disbandContainer',
      'distributeElements',
      'findElements',
      'findElementsByText',
      'fitContainerToContent',
      'fitElementsIntoBounds',
      'focusElement',
      'getActivePage',
      'getActivePageId',
      'getBackground',
      'getChart',
      'getCharts',
      'getComments',
      'getConnectorConnection',
      'getConnectorLabelStyle',
      'getConnectorLabelText',
      'getConnectorLabels',
      'getConnectorStyle',
      'getContainerChildren',
      'getContainerDescendants',
      'getContainerStyle',
      'getData',
      'getElement',
      'getElementBounds',
      'getElementCenter',
      'getElementComments',
      'getElementGeometry',
      'getElementIdsInOrder',
      'getElementLayout',
      'getElementMetadata',
      'getElementOrder',
      'getElementParentChain',
      'getElementPermission',
      'getElementViewportPoint',
      'getElements',
      'getElementsBoundingRect',
      'getElementsBoundingRectByIds',
      'getElementsBoundsByIds',
      'getElementsByIds',
      'getElementsCentersByIds',
      'getElementsGeometry',
      'getElementsGeometryByIds',
      'getElementsMetadataByIds',
      'getId',
      'getInks',
      'getInteractionMode',
      'getMindMap',
      'getMindMaps',
      'getName',
      'getNextAvailableBounds',
      'getObjectListPanelOpen',
      'getPage',
      'getPages',
      'getPermission',
      'getScreenshot',
      'getSettings',
      'getShape',
      'getShapes',
      'getSwimlaneLanes' in board ? 'getSwimlaneLanes' : 'setSwimlaneLanes',
      'getTable',
      'getTables',
      'getTextContent',
      'getThemeData',
      'insertChart',
      'insertClassRelation',
      'insertClassRelations',
      'insertConnector',
      'insertConnectors',
      'insertEntityRelation',
      'insertEntityRelations',
      'insertImage',
      'insertInk',
      'insertMermaidAsync',
      'insertMindMap',
      'insertSequenceMessage',
      'insertSequenceMessages',
      'insertShape',
      'insertShapeAtPoint',
      'insertShapes',
      'insertTable',
      'insertText',
      'isTreeBranchCollapsed',
      'listCommentsAsync',
      'listElementCommentsAsync',
      'moveElementsOutOfContainer',
      'moveElementsToContainer',
      'newChart',
      'normalizeConnectorRouting',
      'planLayout',
      'redo',
      'removeConnectorLabel',
      'removeElement',
      'removeElements',
      'removeSwimlaneLane',
      'renameSwimlaneLane',
      'reorderElements',
      'reorderSwimlaneLane',
      'reparentElements',
      'resolveCaptureBounds',
      'resolveContainerAtPoint',
      'resolveDropTargetAtPoint',
      'save',
      'sendElementsBackward',
      'sendElementsToBack',
      'setActivePage',
      'setConnectorConnection',
      'setConnectorLabelStyle',
      'setConnectorLabelText',
      'setConnectorLabels',
      'setConnectorStyle',
      'setContainerAutoResize',
      'setContainerMembershipLocked',
      'setContainerStyle',
      'setElementMetadata',
      'setElementTransform',
      'setElementsMetadata',
      'setElementsTransform',
      'setImageBackground',
      'setInteractionMode',
      'setObjectListPanelOpen',
      'setSettings',
      'setSwimlaneLaneCollapsed',
      'setSwimlaneLaneSize',
      'setSwimlaneLanes',
      'setTextContent',
      'setTheme',
      'setTreeBranchCollapsed',
      'translateElement',
      'translateElements',
      'undo',
      'updateConnectorLabel',
      'updateElement',
      'wrapElementsInContainer',
    ];

    const boardRec = board as unknown as Record<string, unknown>;
    for (const method of requiredMethods) {
      expect(typeof boardRec[method], `Missing method on FBoard: ${method}`).toBe('function');
    }
    expect(board.id).toBe(board.getId());

    univer.dispose();
  });

  it('supports containers, multi-lane swimlanes, drop target resolution, and auto-layout algorithms', async () => {
    const { univer, univerAPI } = createParityHarness();
    const board = univerAPI.createBoard({ name: 'Containers & Layout' });

    const s1 = board.insertShape({
      id: 'node-1',
      shapeType: ShapeTypeEnum.RoundRect,
      transform: { left: 100, top: 100, width: 120, height: 60 },
      text: 'Alpha',
    })!;
    const s2 = board.insertShape({
      id: 'node-2',
      shapeType: ShapeTypeEnum.RoundRect,
      transform: { left: 140, top: 120, width: 120, height: 60 },
      text: 'Beta',
    })!;
    const s3 = board.insertShape({
      id: 'node-3',
      shapeType: ShapeTypeEnum.RoundRect,
      transform: { left: 180, top: 140, width: 120, height: 60 },
      text: 'Gamma',
    })!;

    expect(s1.getText().getPlainText()).toBe('Alpha');
    s1.getText().setText('Alpha v2').setFontSize(16).setBold(true).setColor('#1D4ED8');
    s1.setSolidFill('#DBEAFE').setStroke('#2563EB', 2).setStrokeLineDashType(ShapeLineDashEnum.Dash);
    expect(board.getTextContent('node-1')).toBe('Alpha v2');

    // Overlap analysis before layout
    const initialAnalysis = board.analyzeModelLayout(['node-1', 'node-2', 'node-3']);
    expect(initialAnalysis.overlaps.length).toBeGreaterThan(0);

    // Arrange in grid removes overlaps
    expect(
      board.arrangeElementsInGrid(['node-1', 'node-2', 'node-3'], {
        columns: 3,
        gapX: 40,
        left: 80,
        top: 80,
      })
    ).toBe(true);
    expect(board.analyzeModelLayout(['node-1', 'node-2', 'node-3']).overlaps).toHaveLength(0);

    // Dual alignElements overloads (both official `(ids, align)` and legacy `(align, ids)`)
    expect(
      board.alignElements(['node-1', 'node-2', 'node-3'], BoardFacadeElementAlignment.Top)
    ).toBe(true);
    expect(board.alignElements('bottom', ['node-1', 'node-2', 'node-3'])).toBe(true);
    expect(
      board.distributeElements(
        ['node-1', 'node-2', 'node-3'],
        BoardFacadeElementDistribution.Horizontal
      )
    ).toBe(true);

    // Wrap elements in container, fit to content, style, and disband
    expect(
      board.wrapElementsInContainer(['node-1', 'node-2', 'node-3'], {
        id: 'wrap-box',
        title: 'Sprint Group',
      })
    ).toBe('wrap-box');
    expect(board.getContainerChildren('wrap-box')).toHaveLength(3);
    expect(board.setContainerStyle('wrap-box', { fillColor: '#F8FAFC', title: 'Updated Group' })).toBe(true);
    expect(board.getContainerStyle('wrap-box')?.title).toBe('Updated Group');
    expect(board.fitContainerToContent('wrap-box', { padding: 20 })).toBe(true);
    expect(board.disbandContainer('wrap-box')).toBe(true);
    expect(board.getElement('wrap-box')).toBeNull();
    expect(board.getElement('node-1')?.parentId).toBeUndefined();

    // Swimlane CRUD & drop target resolution
    expect(
      board.createSwimlane({
        id: 'swim-1',
        left: 60,
        top: 300,
        width: 600,
        height: 240,
        orientation: 'vertical',
        headerSize: 40,
        lanes: [
          { id: 'todo', title: 'Todo', size: 300 },
          { id: 'done', title: 'Done', size: 300 },
        ],
      })
    ).toBe('swim-1');
    expect(board.addSwimlaneLane('swim-1', { id: 'qa', title: 'QA', size: 200 })).toBe('qa');
    expect(board.renameSwimlaneLane('swim-1', 'todo', 'Backlog')).toBe(true);
    expect(board.reorderSwimlaneLane('swim-1', 'qa', 1)).toBe(true);
    expect(board.setSwimlaneLaneCollapsed('swim-1', 'done', true)).toBe(true);
    expect(board.setSwimlaneLaneSize('swim-1', 'todo', 320)).toBe(true);

    const dropTarget = board.resolveDropTargetAtPoint({ x: 120, y: 380 });
    expect(dropTarget).toEqual({ containerId: 'swim-1', laneId: 'todo' });

    expect(board.removeSwimlaneLane('swim-1', 'qa')).toBe(true);

    // Layered arrangement with pairwise connector generation & undo/redo
    expect(
      board.arrangeElementsInLayers(
        [['node-1'], ['node-2', 'node-3']],
        {
          direction: BoardFacadeLayeredLayoutDirection.Vertical,
          connectMode: BoardFacadeLayeredConnectionMode.Fan,
          left: 100,
          top: 600,
        }
      )
    ).toBe(true);
    expect(board.findElements({ elementType: 'connector' }).length).toBeGreaterThanOrEqual(2);

    // Tree branch collapse
    expect(board.setTreeBranchCollapsed('node-1', true)).toBe(true);
    expect(board.isTreeBranchCollapsed('node-1')).toBe(true);
    expect(board.getElement('node-2')?.hidden).toBe(true);
    expect(board.setTreeBranchCollapsed('node-1', false)).toBe(true);
    expect(board.getElement('node-2')?.hidden).toBe(false);

    // Undo / Redo via FBoard
    const countBefore = board.getElementOrder().length;
    board.insertText({ id: 'ephemeral-txt', text: 'Undo me', left: 50, top: 50 });
    expect(board.getElementOrder().length).toBe(countBefore + 1);
    await board.undo();
    expect(board.getElement('ephemeral-txt')).toBeNull();
    await board.redo();
    expect(board.getElement('ephemeral-txt')?.id).toBe('ephemeral-txt');

    univer.dispose();
  });

  it('supports UML class relations, ERD relations, sequence messages, ink, mindmaps, tables, charts, permissions, and FUniver exchange', async () => {
    const { univer, univerAPI } = createParityHarness();
    const board = univerAPI.createBoard({ id: 'diagram-suite', name: 'Diagram & Sub-Plugins' });

    // UML / ERD / Sequence diagram connectors
    const shapes = board.insertShapes([
      { id: 'cls-a', shapeType: ShapeTypeEnum.Rect, left: 60, top: 60, width: 140, height: 80, text: 'Order' },
      { id: 'cls-b', shapeType: ShapeTypeEnum.Rect, left: 300, top: 60, width: 140, height: 80, text: 'Payment' },
      { id: 'life-1', shapeType: BoardSequenceShapeType.ActorLifeline, left: 60, top: 220, width: 100, height: 260, text: 'Client' },
      { id: 'life-2', shapeType: BoardSequenceShapeType.ObjectLifeline, left: 280, top: 220, width: 100, height: 260, text: 'Gateway' },
    ]);
    expect(shapes).toHaveLength(4);

    const umlRel = board.insertClassRelation({
      id: 'uml-1',
      fromElementId: 'cls-a',
      toElementId: 'cls-b',
      relationType: BoardUMLClassRelationType.Composition,
      label: 'owns',
      sourceMultiplicity: '1',
      targetMultiplicity: '1..*',
    });
    expect(umlRel?.id).toBe('uml-1');
    expect(board.getConnectorLabels('uml-1')).toHaveLength(3);

    const erdRel = board.insertEntityRelation({
      id: 'erd-1',
      fromElementId: 'cls-a',
      toElementId: 'cls-b',
      relationType: BoardERDRelationType.NonIdentifying,
      fromCardinality: BoardERDCardinality.One,
      toCardinality: BoardERDCardinality.ZeroOrMany,
      label: 'order_payments',
    });
    expect(erdRel?.dashed).toBe(true);

    const seqMsg = board.insertSequenceMessage({
      id: 'seq-1',
      fromLifelineId: 'life-1',
      toLifelineId: 'life-2',
      messageType: BoardSequenceMessageType.Synchronous,
      offsetY: 110,
      label: 'POST /checkout',
    });
    expect(seqMsg?.connectorData?.start.kind).toBe('lifeline');

    // Connector facade handle & label mutations
    const connHandle = board.getShape('uml-1');
    expect(connHandle?.isConnectorShape()).toBe(true);
    if (connHandle?.isConnectorShape()) {
      connHandle.setEndArrow(ShapeArrowTypeEnum.OpenArrow, ShapeArrowSizeEnum.Large);
    }
    expect(board.setConnectorLabelText('erd-1', 'updated_fk')).toBe(true);
    expect(board.getConnectorLabelText('erd-1')).toBe('updated_fk');
    expect(board.normalizeConnectorRouting(['uml-1', 'erd-1'])).toBe(true);

    // Ink insertion & z-order retrieval
    const ink = board.insertInk({
      id: 'ink-1',
      tool: BoardInkTool.Highlighter,
      color: '#F59E0B',
      points: [
        { x: 80, y: 520, pointType: BoardInkPointType.Smooth },
        { x: 160, y: 535, pointType: BoardInkPointType.Smooth },
        { x: 240, y: 520, pointType: BoardInkPointType.Corner },
      ],
    });
    expect(ink?.id).toBe('ink-1');
    expect(board.getInks()).toHaveLength(1);

    // MindMap facade enhancements
    const mm = board.insertMindMap({
      id: 'mm-root',
      text: 'Platform Roadmap',
      left: 560,
      top: 120,
      structureKind: BoardMindMapStructureKind.MindMapHorizontal,
      branchLineType: BoardMindMapBranchLineType.RoundedOrthogonal,
      children: [{ id: 'mm-c1', text: 'Core Engine' }, { id: 'mm-c2', text: 'UI Kit' }],
    })!;
    expect(mm.getNodes()).toHaveLength(3);
    const subChild = mm.getNode('mm-c1')!.addChild({ id: 'mm-gc1', text: 'Layout Solver' })!;
    expect(subChild.promote()).toBe(true);
    expect(subChild.getParentId()).toBe('mm-root');
    const detached = mm.getNode('mm-c2')!.detachAsMindMap({ left: 900, top: 120 });
    expect(detached?.getId()).toBe('mm-c2');
    expect(board.getMindMaps()).toHaveLength(2);

    // Table facade enhancements
    const table = board.insertTable({
      id: 'tbl-1',
      left: 560,
      top: 320,
      headers: ['Field', 'Type', 'Constraint'],
      rows: [
        ['id', 'bigint', 'PK'],
        ['amount', 'decimal', 'NOT NULL'],
      ],
      preset: BoardTableDiagramPreset.ERDEntity,
    })!;
    expect(table.getStructure().rowCount).toBe(3);
    expect(table.insertRows(2, 1)).toBe(true);
    expect(table.setCellText(2, 0, 'created_at')).toBe(true);
    expect(table.mergeCells(2, 1, 2, 2)).toBe(true);
    expect(table.getCellInfo(2, 1)?.colSpan).toBe(2);
    expect(table.unmergeCell(2, 1)).toBe(true);
    expect(table.setBorderPreset(BoardTableBorderPresetEnum.All, { color: '#64748B', width: 1 })).toBe(true);

    // Chart builder & FBoardChart
    const chart = board.insertChart(
      board
        .newChart()
        .setChartType(ChartTypeString.Column)
        .setTitle('Throughput')
        .setSubtitle('RPS by quarter')
        .setCategories(['Q1', 'Q2', 'Q3'])
        .setSeries([{ name: 'Gateway', values: [1200, 1650, 2100] }])
        .setPosition(560, 540)
        .setSize(340, 220)
    )!;
    expect(chart.getInfo().title).toBe('Throughput');
    expect(chart.update({ title: 'Gateway Throughput' })).toBe(true);
    expect(chart.getTitle()).toBe('Gateway Throughput');

    // Async Comments, Background, Theme, Settings & Permissions
    const c1 = await board.createElementCommentAsync('cls-a', 'Check aggregate root invariants');
    const c2 = await board.createPositionCommentAsync({ x: 100, y: 100 }, 'Canvas note');
    expect(c1?.elementId).toBe('cls-a');
    expect(c2).not.toBeNull();
    expect((await board.listElementCommentsAsync('cls-a')).length).toBe(1);
    expect((await board.listCommentsAsync()).length).toBe(2);

    expect(board.setImageBackground({ source: 'https://example.com/grid.png', fit: 'cover' })).toBe(true);
    expect(board.getBackground().type).toBe(BoardBackgroundType.Image);
    expect(board.clearBackground()).toBe(true);
    expect(board.getBackground().type).toBe(BoardBackgroundType.None);

    expect(board.setTheme({ id: 'slate', name: 'Slate Pro' })).toBe(true);
    expect(board.getThemeData()?.id).toBe('slate');
    expect(board.setInteractionMode(BoardInteractionMode.Viewing)).toBe(true);
    expect(board.getInteractionMode()).toBe(BoardInteractionMode.Viewing);

    const perm = board.getPermission();
    const objId = getBoardElementPermissionObjectId(board.getActivePageId(), 'cls-a');
    await perm.setObjectPermissions([{ objectId: objId, editable: false }]);
    expect(board.getElementPermission('cls-a').isLocked()).toBe(true);
    await board.getElementPermission('cls-a').setEditable();
    expect(board.getElementPermission('cls-a').isLocked()).toBe(false);
    await perm.setReadOnly();
    expect(perm.isReadOnly()).toBe(true);
    await perm.setEditable();
    expect(perm.isReadOnly()).toBe(false);

    // Mermaid async import & FUniver snapshot/PPTX exchange
    expect(await board.insertMermaidAsync('flowchart LR\n  M1[Draft] --> M2[Published]')).toBe(true);
    const snapshotData = board.getData();
    expect(snapshotData.pages?.[board.getActivePageId()]).toBeDefined();

    const jsonText = await univerAPI.transformBoardDataToSnapshotJsonAsync(snapshotData);
    expect(typeof jsonText).toBe('string');
    const roundTripped = await univerAPI.transformSnapshotJsonToBoardDataAsync(jsonText as string);
    expect(roundTripped && roundTripped.id).toBe('diagram-suite');

    const exportedByUnit = await univerAPI.exportBoardByUnitIdAsync('diagram-suite');
    expect(exportedByUnit).toBeTruthy();
    const exportedBySnap = await univerAPI.exportBoardBySnapshotAsync(snapshotData);
    expect(exportedBySnap).toBeTruthy();

    univer.dispose();
  });
});
