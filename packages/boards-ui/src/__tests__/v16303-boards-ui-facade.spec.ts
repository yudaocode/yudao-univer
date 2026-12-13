import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { connectInjector } from '@univerjs/ui';
import {
  BoardInteractionMode as BoardsCoreInteractionMode,
  type BoardUnitModel,
  createBoardConnectorElement,
  createBoardSwimlaneElement,
  createBoardTextBoxShapeElement,
  IBoardSelectionService,
  UniverBoardsLatexUIPlugin,
  UniverBoardsPlugin,
  UpdateBoardElementsCommand,
} from '@yudaocode/univer-boards';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  BoardInteractionMode,
  BoardsInfiniteCanvas,
  BoardsInspectorPanel,
  BoardsLeftSidebar,
  BoardsMainView,
  buildDropReparentElementUpdates,
  computeResizedSwimlaneContainer,
  deleteBoardUIRuntime,
  enUS,
  getOrCreateBoardUIRuntime,
  InsertBoardContainerOperation,
  InsertBoardSwimlaneOperation,
  zhCN,
} from '../index';
import {
  BoardInteractionMode as FacadeBoardInteractionMode,
  FBoardCaptureUIMixin,
  FBoardLayoutUIMixin,
  FBoardUIMixin,
  FBoardsUIEnumMixin,
} from '../facade';

function decodeBase64ToBytes(b64: string): Uint8Array {
  const BufferCtor = (
    globalThis as unknown as { Buffer?: { from(s: string, enc: string): Uint8Array } }
  ).Buffer;
  if (BufferCtor) {
    return new Uint8Array(BufferCtor.from(b64, 'base64'));
  }
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function collectLocaleKeyPaths(obj: Record<string, unknown>, prefix = ''): string[] {
  const keys: string[] = [];
  for (const [k, v] of Object.entries(obj)) {
    const path = prefix ? `${prefix}.${k}` : k;
    if (v && typeof v === 'object' && !Array.isArray(v)) {
      keys.push(...collectLocaleKeyPaths(v as Record<string, unknown>, path));
    } else {
      keys.push(path);
    }
  }
  return keys.sort();
}

describe('@yudaocode/univer-boards-ui/facade v1.6.303 60-facade parity, live UI runtime & multi-lane swimlane UI', () => {
  it('unifies BoardInteractionMode across boards, boards-ui, boards-ui/facade, and univerAPI.Enum', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);
    univer.registerPlugin(UniverBoardsLatexUIPlugin);
    const univerAPI = FUniver.newAPI(univer);

    expect(BoardInteractionMode).toBe(BoardsCoreInteractionMode);
    expect(FacadeBoardInteractionMode).toBe(BoardsCoreInteractionMode);
    expect(univerAPI.Enum.BoardInteractionMode).toBe(BoardsCoreInteractionMode);
    expect(univerAPI.Enum.BoardInteractionMode.Editing).toBe('editing');
    expect(univerAPI.Enum.BoardInteractionMode.Viewing).toBe('viewing');

    expect(FBoardsUIEnumMixin).toBeDefined();
    expect(FBoardUIMixin).toBeDefined();
    expect(FBoardLayoutUIMixin).toBeDefined();
    expect(FBoardCaptureUIMixin).toBeDefined();

    // Verify symmetric zh-CN and en-US locale dictionaries
    expect(collectLocaleKeyPaths(zhCN)).toEqual(collectLocaleKeyPaths(enUS));

    univer.dispose();
  });

  it('syncs getInteractionMode/setInteractionMode, getSettings/setSettings, getObjectListPanelOpen/setObjectListPanelOpen, findElementsByText, focusElement, getElementViewportPoint, analyzeRenderedLayout, and getScreenshot with live UI runtime', async () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (
        typeof args[0] === 'string' &&
        args[0].includes('useLayoutEffect does nothing on the server')
      ) {
        return;
      }
      origError(...args);
    });

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const injector = univer.__getInjector();

    const board = univerAPI.createBoard({
      id: 'ui-facade-live-board',
      name: 'Live UI Facade Board',
    });

    const swimlane = createBoardSwimlaneElement({
      id: 'sw-orders',
      left: 100,
      top: 80,
      width: 720,
      height: 340,
      title: 'Order Fulfillment Pipeline',
      orientation: 'vertical',
      lanes: [
        { id: 'lane-api', title: 'API Gateway Lane', size: 240 },
        { id: 'lane-core', title: 'Core Domain Lane', size: 240 },
        { id: 'lane-settle', title: 'Settlement Lane', size: 240 },
      ],
    });
    const nodeA = createBoardTextBoxShapeElement({
      id: 'node-alpha',
      parentId: swimlane.id,
      laneId: 'lane-api',
      left: 30,
      top: 90,
      width: 160,
      height: 60,
      text: 'Validate JWT Token',
    });
    const nodeB = createBoardTextBoxShapeElement({
      id: 'node-beta',
      parentId: swimlane.id,
      laneId: 'lane-settle',
      left: 510,
      top: 210,
      width: 160,
      height: 60,
      text: 'Commit Ledger Entry',
    });
    const nodeC = createBoardTextBoxShapeElement({
      id: 'node-gamma',
      left: 130,
      top: 310,
      width: 160,
      height: 60,
      text: 'Emit Audit Event',
    });
    const nodeD = createBoardTextBoxShapeElement({
      id: 'node-delta',
      left: 610,
      top: 170,
      width: 160,
      height: 60,
      text: 'Archive Webhook',
    });

    // Two crossing connectors + label overlapping an obstacle node
    const conn1 = createBoardConnectorElement({
      id: 'conn-cross-1',
      start: { kind: 'free', x: 180, y: 180 },
      end: { kind: 'free', x: 680, y: 340 },
      routing: 'straight',
      label: { content: 'Primary Flow' },
    });
    const conn2 = createBoardConnectorElement({
      id: 'conn-cross-2',
      start: { kind: 'free', x: 180, y: 340 },
      end: { kind: 'free', x: 680, y: 180 },
      routing: 'straight',
    });
    const midBlocker = createBoardTextBoxShapeElement({
      id: 'node-blocker',
      left: 390,
      top: 235,
      width: 80,
      height: 50,
      text: 'Mid Obstacle',
    });

    expect(
      board.addElements([swimlane, nodeA, nodeB, nodeC, nodeD, midBlocker, conn1, conn2])
    ).toBe(true);

    // Mount live UI runtime simulating BoardsMainView / BoardsInfiniteCanvas
    const runtime = getOrCreateBoardUIRuntime(board.getId());
    runtime.setMounted(true);
    runtime.setViewport({ panX: 40, panY: 30, zoom: 1.25, width: 1000, height: 640 });

    let inlineEditCommittedCount = 0;
    const selService = injector.get(IBoardSelectionService);
    selService.setEditingElement('node-alpha');
    runtime.setCommitActiveEditHandler(() => {
      inlineEditCommittedCount += 1;
      selService.setEditingElement(null);
    });

    // 1. getInteractionMode / setInteractionMode commits active inline text edit before switching
    expect(board.getInteractionMode()).toBe(BoardInteractionMode.Editing);
    expect(board.setInteractionMode(BoardInteractionMode.Viewing)).toBe(true);
    expect(inlineEditCommittedCount).toBe(1);
    expect(selService.getEditingElementId()).toBeNull();
    expect(board.getInteractionMode()).toBe(BoardInteractionMode.Viewing);

    const ConnectedMainView = connectInjector(BoardsMainView, injector);
    const viewingMarkup = renderToStaticMarkup(React.createElement(ConnectedMainView));
    expect(viewingMarkup).toContain('data-testid="boards-main-view"');
    expect(viewingMarkup).toContain('data-interaction-mode="viewing"');
    expect(viewingMarkup).toContain('data-object-list-open="true"');

    // Switch back to Editing mode
    expect(board.setInteractionMode(BoardInteractionMode.Editing)).toBe(true);
    expect(board.getInteractionMode()).toBe(BoardInteractionMode.Editing);

    // 2. getObjectListPanelOpen / setObjectListPanelOpen opens & closes left sidebar live
    expect(board.getObjectListPanelOpen()).toBe(true);
    expect(board.setObjectListPanelOpen(false)).toBe(true);
    expect(board.getObjectListPanelOpen()).toBe(false);
    const closedPanelMarkup = renderToStaticMarkup(React.createElement(ConnectedMainView));
    expect(closedPanelMarkup).toContain('data-object-list-open="false"');

    expect(board.setObjectListPanelOpen(true)).toBe(true);
    expect(board.getObjectListPanelOpen()).toBe(true);

    // 3. getSettings / setSettings syncs gridVisible, snapToGrid, darkCanvas, minimapVisible, rulerVisible live
    expect(
      board.setSettings({
        gridVisible: false,
        snapToGrid: false,
        darkCanvas: true,
        minimapVisible: false,
        rulerVisible: true,
      })
    ).toBe(true);
    const liveSettings = board.getSettings();
    expect(liveSettings.gridVisible).toBe(false);
    expect(liveSettings.snapToGrid).toBe(false);
    expect(liveSettings.darkCanvas).toBe(true);
    expect(liveSettings.minimapVisible).toBe(false);
    expect(liveSettings.rulerVisible).toBe(true);

    const settingsMarkup = renderToStaticMarkup(React.createElement(ConnectedMainView));
    expect(settingsMarkup).toContain('is-grid-none');
    expect(settingsMarkup).toContain('is-dark-canvas');
    expect(settingsMarkup).toContain('data-testid="boards-canvas-rulers"');
    expect(settingsMarkup).not.toContain('data-testid="boards-minimap"');

    // 4. findElementsByText searches active page using shared normalized text index
    const tokenHits = board.findElementsByText('  jwt   token ');
    expect(tokenHits).toHaveLength(1);
    expect(tokenHits[0].elementId).toBe('node-alpha');
    expect(tokenHits[0].type).toBe('shape');
    expect(tokenHits[0].bounds.left).toBe(130); // resolved world left (100 + 30)

    const laneTitleHits = board.findElementsByText('Settlement Lane');
    expect(laneTitleHits.some((h) => h.elementId === 'sw-orders')).toBe(true);
    expect(board.findElementsByText('   ')).toEqual([]);

    // 5. focusElement + getElementViewportPoint
    // Default viewport center is (width / 2, height / 2) = (500, 320)
    expect(board.focusElement('node-alpha')).toBe(true);
    expect(selService.getSelectedIds()).toEqual(['node-alpha']);
    const centeredPt = board.getElementViewportPoint('node-alpha');
    expect(centeredPt).not.toBeNull();
    expect(centeredPt!.x).toBeCloseTo(500, 5);
    expect(centeredPt!.y).toBeCloseTo(320, 5);

    // Custom viewportPoint target
    expect(board.focusElement('node-beta', { x: 260, y: 180 })).toBe(true);
    expect(selService.getSelectedIds()).toEqual(['node-beta']);
    const customPt = board.getElementViewportPoint('node-beta');
    expect(customPt).not.toBeNull();
    expect(customPt!.x).toBeCloseTo(260, 5);
    expect(customPt!.y).toBeCloseTo(180, 5);

    // 6. analyzeRenderedLayout inspects connector crossings & label overlaps (plus headless & missing page fallback)
    const renderedAnalysis = board.analyzeRenderedLayout(16);
    expect(renderedAnalysis).not.toBe(false);
    if (renderedAnalysis) {
      expect(renderedAnalysis.rendered).toBe(true);
      expect(renderedAnalysis.connectorPaths?.length).toBe(2);
      expect(renderedAnalysis.issues.some((iss) => iss.kind === 'crossingConnector')).toBe(true);
      expect(
        renderedAnalysis.issues.some(
          (iss) => iss.kind === 'overlap' && iss.elementIds.includes('conn-cross-1')
        )
      ).toBe(true);
    }

    runtime.setMounted(false);
    const headlessAnalysis = board.analyzeRenderedLayout(0);
    expect(headlessAnalysis).not.toBe(false);
    if (headlessAnalysis) {
      expect(headlessAnalysis.rendered).toBe(false);
    }

    // 7. getScreenshot returns valid PNG dataUrl, width, height, and bounds
    const screenshot = await board.getScreenshot({
      bounds: { left: 80, top: 60, width: 300, height: 200 },
      scale: 2,
    });
    expect(screenshot.width).toBe(600);
    expect(screenshot.height).toBe(400);
    expect(screenshot.bounds).toEqual({
      left: 80,
      top: 60,
      width: 300,
      height: 200,
      right: 380,
      bottom: 260,
    });
    expect(screenshot.dataUrl.startsWith('data:image/png;base64,')).toBe(true);

    const pngBytes = decodeBase64ToBytes(screenshot.dataUrl.slice('data:image/png;base64,'.length));
    // Verify PNG magic signature 89 50 4E 47 0D 0A 1A 0A and IHDR dimensions
    expect(Array.from(pngBytes.subarray(0, 8))).toEqual([137, 80, 78, 71, 13, 10, 26, 10]);
    const pngView = new DataView(pngBytes.buffer, pngBytes.byteOffset, pngBytes.byteLength);
    expect(pngView.getUint32(16, false)).toBe(600);
    expect(pngView.getUint32(20, false)).toBe(400);

    // Missing active page returns false from analyzeRenderedLayout
    const snapRef = board.getModel().getSnapshot();
    const savedPages = snapRef.pages;
    snapRef.pages = {};
    expect(board.analyzeRenderedLayout()).toBe(false);
    snapRef.pages = savedPages;

    deleteBoardUIRuntime(board.getId());
    errSpy.mockRestore();
    univer.dispose();
  });

  it('unifies multi-lane container swimlane creation, interactive lane-divider resize, drop-to-nest reparenting, and container inspector', () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (
        typeof args[0] === 'string' &&
        args[0].includes('useLayoutEffect does nothing on the server')
      ) {
        return;
      }
      origError(...args);
    });

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    commandService.registerCommand(InsertBoardContainerOperation);
    commandService.registerCommand(InsertBoardSwimlaneOperation);

    const instanceService = injector.get(IUniverInstanceService);
    const unit = instanceService.createUnit<Record<string, unknown>, BoardUnitModel>(
      UniverInstanceType.UNIVER_BOARD,
      { id: 'ui-swimlane-unify', name: 'Swimlane Unification Board' }
    );
    const selService = injector.get(IBoardSelectionService);

    // 1. InsertBoardContainerOperation & InsertBoardSwimlaneOperation create standard type === 'container'
    expect(
      commandService.syncExecuteCommand(InsertBoardContainerOperation.id, {
        left: 60,
        top: 60,
        width: 320,
        height: 240,
        title: '微服务分组容器',
      })
    ).toBe(true);
    const genericContainer = unit
      .getElementsOrdered()
      .find((el) => el.type === 'container' && el.containerData?.kind === 'generic');
    expect(genericContainer).toBeDefined();

    expect(
      commandService.syncExecuteCommand(InsertBoardSwimlaneOperation.id, {
        left: 420,
        top: 60,
        width: 720,
        height: 360,
        title: '标准三泳道容器',
      })
    ).toBe(true);
    const swimlaneContainer = unit
      .getElementsOrdered()
      .find((el) => el.type === 'container' && el.containerData?.kind === 'swimlane');
    expect(swimlaneContainer).toBeDefined();
    expect(swimlaneContainer?.type).toBe('container');
    expect(swimlaneContainer?.type === 'container' && swimlaneContainer.containerData.swimlane?.lanes).toHaveLength(3);

    // 2. Canvas renders interactive lane-divider handles + container dock tool
    const ConnectedCanvas = connectInjector(BoardsInfiniteCanvas, injector);
    const canvasHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(canvasHtml).toContain('data-testid="boards-dock-container"');
    expect(canvasHtml).toContain(`data-testid="swimlane-divider-${swimlaneContainer!.id}-1"`);
    expect(canvasHtml).toContain(`data-testid="swimlane-divider-${swimlaneContainer!.id}-2"`);

    // 3. Dragging internal lane divider resizes adjacent lanes accurately
    if (swimlaneContainer?.type === 'container') {
      const resized = computeResizedSwimlaneContainer(swimlaneContainer, 1, 60);
      expect(resized).not.toBeNull();
      const lanesAfter = resized!.containerData.swimlane!.lanes;
      expect(lanesAfter[0].size).toBe(300);
      expect(lanesAfter[1].size).toBe(180);
      expect(lanesAfter[2].size).toBe(240);
      expect(
        commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
          unitId: unit.getUnitId(),
          updates: [{ id: swimlaneContainer.id, element: resized! }],
        })
      ).toBe(true);
    }

    // 4. Drop-to-reparent: drop root shape into lane 2, then drag outside to root canvas
    const freeCard = createBoardTextBoxShapeElement({
      id: 'drag-card-1',
      left: 20,
      top: 460,
      width: 140,
      height: 60,
      text: 'Draggable Task',
    });
    expect(
      commandService.syncExecuteCommand('boards.command.add-elements', {
        unitId: unit.getUnitId(),
        elements: [freeCard],
      })
    ).toBe(true);

    // Swimlane is at x=420, y=60; lane 0 width=300 (420..720), lane 1 width=180 (720..900)
    const dropInLane2Updates = buildDropReparentElementUpdates(
      unit.getSnapshot(),
      ['drag-card-1'],
      new Map([['drag-card-1', { x: 740, y: 180 }]])
    );
    expect(
      commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        unitId: unit.getUnitId(),
        updates: dropInLane2Updates,
      })
    ).toBe(true);

    const nestedAfterDrop = unit.getElement('drag-card-1')!;
    const secondLaneId =
      swimlaneContainer?.type === 'container'
        ? swimlaneContainer.containerData.swimlane!.lanes[1].id
        : '';
    expect(nestedAfterDrop.parentId).toBe(swimlaneContainer!.id);
    expect(nestedAfterDrop.laneId).toBe(secondLaneId);
    expect(nestedAfterDrop.transform?.left).toBe(740 - 420);
    expect(nestedAfterDrop.transform?.top).toBe(180 - 60);
    expect(nestedAfterDrop.x).toBe(740);
    expect(nestedAfterDrop.y).toBe(180);

    // Drag back outside onto root canvas -> clears parentId and laneId
    const dropOutUpdates = buildDropReparentElementUpdates(
      unit.getSnapshot(),
      ['drag-card-1'],
      new Map([['drag-card-1', { x: 20, y: 500 }]])
    );
    expect(
      commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        unitId: unit.getUnitId(),
        updates: dropOutUpdates,
      })
    ).toBe(true);
    const unparented = unit.getElement('drag-card-1')!;
    expect(unparented.parentId).toBeUndefined();
    expect(unparented.laneId).toBeUndefined();
    expect(unparented.x).toBe(20);
    expect(unparented.y).toBe(500);

    // 5. Rich Container & Multi-Lane Swimlane Inspector SSR
    selService.selectElements([swimlaneContainer!.id]);
    const ConnectedInspector = connectInjector(BoardsInspectorPanel, injector);
    const inspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(inspectorHtml).toContain('data-testid="boards-container-inspector"');
    expect(inspectorHtml).toContain('data-testid="boards-container-title-input"');
    expect(inspectorHtml).toContain('data-testid="boards-container-collapse-toggle"');
    expect(inspectorHtml).toContain('data-testid="boards-swimlane-orientation"');
    expect(inspectorHtml).toContain('data-testid="boards-swimlane-add-lane"');
    expect(inspectorHtml).toContain('data-testid="boards-swimlane-distribute-lanes"');
    expect(inspectorHtml).toContain('新增泳道');

    // Left sidebar elements tab search input & container/swimlane buttons
    const ConnectedSidebar = connectInjector(BoardsLeftSidebar, injector);
    const sidebarElementsHtml = renderToStaticMarkup(
      React.createElement(ConnectedSidebar, { defaultTab: 'elements' })
    );
    expect(sidebarElementsHtml).toContain('data-testid="boards-elements-search-input"');
    expect(sidebarElementsHtml).toContain('data-testid="boards-sidebar-add-container"');
    expect(sidebarElementsHtml).toContain('data-testid="boards-sidebar-add-swimlane"');

    // Verify compiled facade bundle artifacts & zero createIdentifier in facade CJS bundle
    const facadeCjs = resolve(__dirname, '../../lib/cjs/facade/index.js');
    const facadeEsm = resolve(__dirname, '../../lib/es/facade/index.js');
    const facadeDts = resolve(__dirname, '../../lib/types/facade/index.d.ts');
    if (existsSync(facadeCjs)) {
      expect(existsSync(facadeEsm)).toBe(true);
      expect(existsSync(facadeDts)).toBe(true);
      expect(readFileSync(facadeCjs, 'utf8')).not.toContain('createIdentifier(');
    }

    errSpy.mockRestore();
    univer.dispose();
  });
});
