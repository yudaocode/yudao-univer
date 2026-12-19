import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { join, resolve } from 'node:path';
import {
  ICommandService,
  Injector,
  IUniverInstanceService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { connectInjector } from '@univerjs/ui';
import {
  AddBoardElementsCommand,
  AssignBoardBreakoutFrameCommand,
  BoardSelectionService,
  type BoardUnitModel,
  buildPenSvgPath,
  CastBoardSessionVoteCommand,
  convertBrushModelToPenModel,
  createBoardContainerElement,
  createBoardSwimlaneElement,
  createBoardTextBoxShapeElement,
  createSampleArchitectureBoardData,
  getInkModelBounds,
  IBoardSelectionService,
  RevealPrivateBrainstormCommand,
  StartBoardVotingSessionCommand,
  StartPrivateBrainstormCommand,
  UniverBoardsPlugin,
  UpdateBoardElementsCommand,
} from '@yudaocode/univer-boards';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  BOARD_ICON_MAP,
  BoardsDocImportModal,
  BoardsInfiniteCanvas,
  BoardsInspectorPanel,
  BoardsLeftSidebar,
  BoardsMermaidModal,
  BoardsModalsHost,
  BoardsPrintExportModal,
  BoardsResourceModal,
  BoardsStatusBar,
  BoardsVotingModal,
  ExportBoardFileOperation,
  ExportBoardImageOperation,
  FitBoardToScreenOperation,
  OpenBoardDocImportModalOperation,
  OpenBoardMermaidModalOperation,
  OpenBoardPrintModalOperation,
  OpenBoardResourceModalOperation,
  OpenBoardVotingModalOperation,
  PrintBoardOperation,
  SetBoardToolOperation,
  StartBoardPresentationOperation,
  UNIVER_BOARDS_UI_PLUGIN_NAME,
  UniverBoardsLatexUIPlugin,
  UniverBoardsUIPlugin,
} from '../index';

function collectAllSourceFiles(dir: string): string[] {
  const results: string[] = [];
  if (!existsSync(dir)) return results;
  for (const entry of readdirSync(dir)) {
    const full = join(dir, entry);
    const st = statSync(full);
    if (st.isDirectory()) {
      results.push(...collectAllSourceFiles(full));
    } else if (/\.(ts|tsx|css|md)$/.test(entry)) {
      results.push(full);
    }
  }
  return results;
}

describe('@yudaocode/univer-boards-ui workbench plugin, SSR views, Mermaid studio & hygiene', () => {
  it('verifies plugin metadata, icon map, and multi-instance DI isolation', () => {
    expect(UniverBoardsUIPlugin.pluginName).toBe(UNIVER_BOARDS_UI_PLUGIN_NAME);
    expect(UniverBoardsUIPlugin.type).toBe(UniverInstanceType.UNIVER_BOARD);
    expect(Object.keys(BOARD_ICON_MAP).length).toBeGreaterThanOrEqual(20);

    const injectorA = new Injector([[IBoardSelectionService, { useClass: BoardSelectionService }]]);
    const injectorB = new Injector([[IBoardSelectionService, { useClass: BoardSelectionService }]]);

    const selA = injectorA.get(IBoardSelectionService);
    const selB = injectorB.get(IBoardSelectionService);

    selA.setActiveTool('mindmap');
    selA.setMermaidModalOpen(true);

    expect(selA.getActiveTool()).toBe('mindmap');
    expect(selA.isMermaidModalOpen()).toBe(true);
    expect(selB.getActiveTool()).toBe('select');
    expect(selB.isMermaidModalOpen()).toBe(false);

    injectorA.dispose();
    injectorB.dispose();
  });

  it('SSR-renders BoardsInfiniteCanvas, BoardsMermaidModal, BoardsInspectorPanel, BoardsLeftSidebar, and BoardsStatusBar cleanly', async () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect does nothing on the server')) {
        return;
      }
      origError(...args);
    });

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    commandService.registerCommand(OpenBoardMermaidModalOperation);
    commandService.registerCommand(StartBoardPresentationOperation);
    commandService.registerCommand(FitBoardToScreenOperation);
    commandService.registerCommand(SetBoardToolOperation);
    commandService.registerCommand(ExportBoardFileOperation);

    const instanceService = injector.get(IUniverInstanceService);
    const unit = instanceService.createUnit<
      ReturnType<typeof createSampleArchitectureBoardData>,
      BoardUnitModel
    >(UniverInstanceType.UNIVER_BOARD, createSampleArchitectureBoardData());

    // 1. Infinite Canvas SSR (frames, swimlanes, stickies, ER cards, mindmap, connectors, minimap, dock, top bar)
    const ConnectedCanvas = connectInjector(BoardsInfiniteCanvas, injector);
    const canvasHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(canvasHtml).toContain('data-testid="boards-infinite-canvas"');
    expect(canvasHtml).toContain('data-testid="boards-creation-dock"');
    expect(canvasHtml).toContain('data-testid="boards-top-bar"');
    expect(canvasHtml).toContain('data-testid="boards-minimap"');
    expect(canvasHtml).toContain('流程图代码互转 (Mermaid)');
    expect(canvasHtml).toContain('画框演示放映');
    expect(canvasHtml).toContain('激光笔');
    expect(canvasHtml).toContain('鹰眼小地图');
    expect(canvasHtml).toContain('01 · 云原生微服务系统架构图');
    expect(canvasHtml).toContain('CUSTOMER');
    expect(canvasHtml).toContain('无限白板引擎 2.0');
    expect(canvasHtml).toContain('Sprint 24 敏捷共创看板');

    // 2. Mermaid Studio Modal SSR
    expect(
      commandService.syncExecuteCommand(OpenBoardMermaidModalOperation.id, { open: true })
    ).toBe(true);
    const ConnectedMermaidModal = connectInjector(BoardsMermaidModal, injector);
    const modalHtml = renderToStaticMarkup(React.createElement(ConnectedMermaidModal));
    expect(modalHtml).toContain('data-testid="boards-mermaid-modal"');
    expect(modalHtml).toContain('微服务架构图');
    expect(modalHtml).toContain('接口时序图');
    expect(modalHtml).toContain('订单领域类图');
    expect(modalHtml).toContain('电商实体关系图');
    expect(modalHtml).toContain('产品规划脑图');
    expect(modalHtml).toContain('解析并插入画布');
    expect(modalHtml).toContain('从当前画布反向生成代码');

    // 3. Right Inspector SSR (unselected canvas props & selected ER EntityCard field editor)
    const ConnectedInspector = connectInjector(BoardsInspectorPanel, injector);
    const canvasPropsHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(canvasPropsHtml).toContain('画布全局设置');

    const selService = injector.get(IBoardSelectionService);
    selService.selectElements(['erd-customer', 'erd-order']);
    const selectedInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(selectedInspectorHtml).toContain('data-testid="boards-align-bar"');
    expect(selectedInspectorHtml).toContain('data-testid="boards-entity-card-editor"');

    // 4. Left Sidebar & Status Bar SSR + Operations execution
    const ConnectedLeft = connectInjector(BoardsLeftSidebar, injector);
    expect(renderToStaticMarkup(React.createElement(ConnectedLeft))).toContain(
      'data-testid="boards-left-sidebar"'
    );

    const ConnectedFooter = connectInjector(BoardsStatusBar, injector);
    expect(renderToStaticMarkup(React.createElement(ConnectedFooter))).toContain(
      'data-testid="boards-status-bar"'
    );

    expect(
      commandService.syncExecuteCommand(StartBoardPresentationOperation.id, {
        active: true,
        frameIndex: 1,
      })
    ).toBe(true);
    expect(selService.getPresentationState().active).toBe(true);
    expect(commandService.syncExecuteCommand(FitBoardToScreenOperation.id)).toBe(true);
    expect(await commandService.executeCommand(ExportBoardFileOperation.id, { format: 'svg' })).toBe(
      true
    );
    expect(unit.getFramesOrdered()).toHaveLength(4);

    errSpy.mockRestore();
    univer.dispose();
  });

  it('SSR-renders Private Brainstorm privacy mask, Collaborator Follow & Spotlight pills, Voting Leaderboard modal, and PDF/PPTX Doc Tiler modal', () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect does nothing on the server')) {
        return;
      }
      origError(...args);
    });

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    commandService.registerCommand(OpenBoardVotingModalOperation);
    commandService.registerCommand(OpenBoardDocImportModalOperation);

    const instanceService = injector.get(IUniverInstanceService);
    instanceService.createUnit<
      ReturnType<typeof createSampleArchitectureBoardData>,
      BoardUnitModel
    >(UniverInstanceType.UNIVER_BOARD, createSampleArchitectureBoardData());

    const selService = injector.get(IBoardSelectionService);
    selService.setCurrentUserId('user-lin', '林工');
    selService.updateRemoteCollaborator({
      userId: 'user-chen',
      userName: '陈工',
      color: '#059669',
      viewport: { panX: 160, panY: 120, zoom: 1.2 },
    });

    // 1. Private Brainstorm Mode masks non-author stickies with frosted overlay until revealed
    expect(commandService.syncExecuteCommand(StartPrivateBrainstormCommand.id)).toBe(true);
    const ConnectedCanvas = connectInjector(BoardsInfiniteCanvas, injector);
    const maskedHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));

    expect(maskedHtml).toContain('统一揭示');
    expect(maskedHtml).toContain('思考输入中 · 待揭示');
    // user-lin sees own sticky-1, while sticky-2 (user-chen) is masked
    expect(maskedHtml).toContain('网关灰度自动化发布零故障完成');
    expect(maskedHtml).not.toContain('大促压测慢 SQL 需提前一周巡检');
    // Collaborator pill & Spotlight button rendered in top bar
    expect(maskedHtml).toContain('data-testid="boards-collab-pill-user-chen"');
    expect(maskedHtml).toContain('跟随视角');
    expect(maskedHtml).toContain('全员聚焦我');

    expect(commandService.syncExecuteCommand(RevealPrivateBrainstormCommand.id)).toBe(true);
    const revealedHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(revealedHtml).toContain('大促压测慢 SQL 需提前一周巡检');
    expect(revealedHtml).not.toContain('思考输入中 · 待揭示');

    // 2. Voting Session & Leaderboard Modal SSR
    expect(
      commandService.syncExecuteCommand(StartBoardVotingSessionCommand.id, {
        title: '迭代行动项限额投票',
        maxVotesPerUser: 3,
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
        elementId: 'sticky-3',
        voterId: 'user-lin',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(OpenBoardVotingModalOperation.id, { open: true })
    ).toBe(true);

    const ConnectedVotingModal = connectInjector(BoardsVotingModal, injector);
    const votingHtml = renderToStaticMarkup(React.createElement(ConnectedVotingModal));
    expect(votingHtml).toContain('data-testid="boards-voting-modal"');
    expect(votingHtml).toContain('得票排行榜汇总面板');
    expect(votingHtml).toContain('剩余可投 2 / 3 票');
    expect(votingHtml).toContain('定位便签');

    // 3. Doc Tiler Modal & ModalsHost & LeftSidebar tab SSR
    expect(
      commandService.syncExecuteCommand(OpenBoardDocImportModalOperation.id, { open: true })
    ).toBe(true);
    const ConnectedDocModal = connectInjector(BoardsDocImportModal, injector);
    const docHtml = renderToStaticMarkup(React.createElement(ConnectedDocModal));
    expect(docHtml).toContain('导入 PDF / PPTX 拆页上墙工作台');

    const ConnectedHost = connectInjector(BoardsModalsHost, injector);
    const hostHtml = renderToStaticMarkup(React.createElement(ConnectedHost));
    expect(hostHtml).toContain('data-testid="boards-voting-modal"');
    expect(hostHtml).toContain('data-testid="boards-doc-import-modal"');

    const ConnectedSidebar = connectInjector(BoardsLeftSidebar, injector);
    expect(renderToStaticMarkup(React.createElement(ConnectedSidebar))).toContain('模板/导入');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('SSR-renders LaTeX formula cards & inline math, Resource Stencil & Template modal, Print & High-DPI Export modal, Breakout badges, and Laser strokes', async () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect does nothing on the server')) {
        return;
      }
      origError(...args);
    });

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    commandService.registerCommand(OpenBoardResourceModalOperation);
    commandService.registerCommand(OpenBoardPrintModalOperation);
    commandService.registerCommand(ExportBoardFileOperation);
    commandService.registerCommand(FitBoardToScreenOperation);

    const instanceService = injector.get(IUniverInstanceService);
    instanceService.createUnit<
      ReturnType<typeof createSampleArchitectureBoardData>,
      BoardUnitModel
    >(UniverInstanceType.UNIVER_BOARD, createSampleArchitectureBoardData());

    const selService = injector.get(IBoardSelectionService);

    // 1. Add LaTeX element, inline $...$ sticky, resource URI image, breakout frame, and laser stroke
    expect(
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        elements: [
          {
            id: 'ui-latex-card',
            type: 'latex',
            latex: '\\frac{-b \\pm \\sqrt{b^{2} - 4ac}}{2a}',
            x: 160,
            y: 160,
          },
          {
            id: 'ui-inline-math-sticky',
            type: 'sticky',
            text: '响应延迟模型 $T = \\frac{1}{\\mu - \\lambda}$',
            x: 440,
            y: 160,
          },
          {
            id: 'ui-stencil-img',
            type: 'image',
            src: '#resource=cloud-arch/api-gateway',
            x: 680,
            y: 160,
          },
        ],
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(AssignBoardBreakoutFrameCommand.id, {
        frameId: 'frame-arch',
        breakoutGroup: {
          groupName: '核心网关讨论组',
          assigneeNames: ['张工', '李工'],
          durationSeconds: 900,
        },
      })
    ).toBe(true);

    selService.setActiveTool('laser');
    const laserStroke = selService.pushLaserPoint(
      { x: 220, y: 260 },
      { authorId: 'user-local', color: '#EF4444' }
    );
    selService.pushLaserPoint({ x: 300, y: 310 }, { strokeId: laserStroke.id });

    const ConnectedCanvas = connectInjector(BoardsInfiniteCanvas, injector);
    const canvasHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(canvasHtml).toContain('data-testid="latex-card-ui-latex-card"');
    expect(canvasHtml).toContain('board-latex-frac-bar');
    expect(canvasHtml).toContain('board-inline-latex-block');
    expect(canvasHtml).toContain('data-testid="frame-breakout-frame-arch"');
    expect(canvasHtml).toContain('核心网关讨论组');
    expect(canvasHtml).toContain(`data-testid="laser-stroke-${laserStroke.id}"`);
    expect(canvasHtml).toContain('数学公式 (LaTeX)');

    // 2. Inspector panels for LaTeX, Frame Breakout, and 16 Chart Types
    const ConnectedInspector = connectInjector(BoardsInspectorPanel, injector);
    selService.selectElements(['ui-latex-card']);
    expect(renderToStaticMarkup(React.createElement(ConnectedInspector))).toContain(
      'data-testid="boards-latex-inspector"'
    );

    selService.selectElements(['frame-arch']);
    expect(renderToStaticMarkup(React.createElement(ConnectedInspector))).toContain(
      'data-testid="boards-breakout-inspector"'
    );

    selService.selectElements(['chart-velocity']);
    const chartInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(chartInspectorHtml).toContain('data-testid="boards-chart-inspector"');
    expect(chartInspectorHtml).toContain('流量桑基图 (Sankey)');

    // 3. Resource Stencil & Whole-Board Scene Template Modal + Sidebar tab
    expect(
      commandService.syncExecuteCommand(OpenBoardResourceModalOperation.id, { open: true })
    ).toBe(true);
    const ConnectedResourceModal = connectInjector(BoardsResourceModal, injector);
    const resourceHtml = renderToStaticMarkup(React.createElement(ConnectedResourceModal));
    expect(resourceHtml).toContain('data-testid="boards-resource-modal"');
    expect(resourceHtml).toContain('云原生与架构图标');
    expect(resourceHtml).toContain('业务流程模具');
    expect(resourceHtml).toContain('界面线框组件');
    expect(resourceHtml).toContain('协作与状态徽章');
    expect(resourceHtml).toContain('系统架构设计');
    expect(resourceHtml).toContain('商业模式九宫格画布');
    expect(resourceHtml).toContain('故障根因分析画布');

    // 4. Print & High-DPI Export Modal + Print Operation
    expect(
      commandService.syncExecuteCommand(OpenBoardPrintModalOperation.id, { open: true })
    ).toBe(true);
    const ConnectedPrintModal = connectInjector(BoardsPrintExportModal, injector);
    const printHtml = renderToStaticMarkup(React.createElement(ConnectedPrintModal));
    expect(printHtml).toContain('data-testid="boards-print-export-modal"');
    expect(printHtml).toContain('整张画布');
    expect(printHtml).toContain('仅选中元素');
    expect(printHtml).toContain('按画框分页导出每页一框');
    expect(printHtml).toContain('4x');
    expect(printHtml).toContain('包含网格背景');
    expect(printHtml).toContain('纯白底');
    expect(printHtml).toContain('透明底');
    expect(printHtml).toContain('多页矢量 PDF');
    expect(printHtml).toContain('打印预览');

    const ConnectedHost = connectInjector(BoardsModalsHost, injector);
    const hostHtml = renderToStaticMarkup(React.createElement(ConnectedHost));
    expect(hostHtml).toContain('data-testid="boards-resource-modal"');
    expect(hostHtml).toContain('data-testid="boards-print-export-modal"');

    const ConnectedSidebar = connectInjector(BoardsLeftSidebar, injector);
    expect(renderToStaticMarkup(React.createElement(ConnectedSidebar))).toContain('模具库');

    expect(
      await commandService.executeCommand(ExportBoardFileOperation.id, {
        format: 'print',
        scope: 'frames',
        orientation: 'landscape',
        dpiScale: 3,
        background: 'white',
      })
    ).toBe(true);

    errSpy.mockRestore();
    univer.dispose();
  });

  it('SSR-renders Pro containers, multi-lane swimlanes with collapsed lanes, and executes PrintBoardOperation & ExportBoardImageOperation', async () => {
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

    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBoardsPlugin);
    univer.registerPlugin(UniverBoardsLatexUIPlugin);

    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    commandService.registerCommand(ExportBoardFileOperation);
    commandService.registerCommand(PrintBoardOperation);
    commandService.registerCommand(ExportBoardImageOperation);

    const instanceService = injector.get(IUniverInstanceService);
    const unit = instanceService.createUnit<Record<string, unknown>, BoardUnitModel>(
      UniverInstanceType.UNIVER_BOARD,
      { id: 'ui-container-board', name: 'UI Container Board' }
    );

    const outer = createBoardContainerElement({
      id: 'outer-frame',
      left: 40,
      top: 40,
      width: 900,
      height: 500,
      title: 'OUTER SYSTEM FRAME',
    });
    const swimlane = createBoardSwimlaneElement({
      id: 'swim-lanes',
      parentId: 'outer-frame',
      left: 30,
      top: 60,
      width: 820,
      height: 260,
      title: 'DELIVERY PIPELINE',
      orientation: 'vertical',
      lanes: [
        { id: 'capture', title: 'CAPTURE', size: 280 },
        { id: 'archive', title: 'ARCHIVE', size: 280, collapsed: true },
      ],
    });
    const visibleTask = createBoardTextBoxShapeElement({
      id: 'task-visible',
      parentId: 'swim-lanes',
      laneId: 'capture',
      left: 24,
      top: 80,
      width: 180,
      height: 60,
      text: 'Visible Capture Card',
    });
    const collapsedTask = createBoardTextBoxShapeElement({
      id: 'task-collapsed',
      parentId: 'swim-lanes',
      laneId: 'archive',
      left: 320,
      top: 80,
      width: 180,
      height: 60,
      text: 'Hidden Archived Card',
    });

    expect(
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        unitId: unit.getUnitId(),
        elements: [outer, swimlane, visibleTask, collapsedTask],
      })
    ).toBe(true);

    const ConnectedCanvas = connectInjector(BoardsInfiniteCanvas, injector);
    const html = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(html).toContain('OUTER SYSTEM FRAME');
    expect(html).toContain('DELIVERY PIPELINE');
    expect(html).toContain('swimlane-collapse-swim-lanes-capture');
    expect(html).toContain('Visible Capture Card');
    expect(html).not.toContain('Hidden Archived Card');

    expect(await commandService.executeCommand(PrintBoardOperation.id)).toBe(true);
    expect(
      await commandService.executeCommand(ExportBoardImageOperation.id, { format: 'svg' })
    ).toBe(true);

    errSpy.mockRestore();
    univer.dispose();
  });

  it('renders Vector Ink Convert-to-Pen, Edit Anchors, and Bezier tangent handles on BoardsInspectorPanel and BoardsInfiniteCanvas', () => {
    const errSpy = vi.spyOn(console, 'error').mockImplementation(() => {});
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverBoardsPlugin);

    const injector = univer.__getInjector();
    if (!injector.has(IBoardSelectionService)) {
      injector.add([IBoardSelectionService, { useClass: BoardSelectionService }]);
    }

    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);
    const selectionService = injector.get(IBoardSelectionService);

    const unit = instanceService.createUnit<Record<string, unknown>, BoardUnitModel>(
      UniverInstanceType.UNIVER_BOARD,
      createSampleArchitectureBoardData({ id: 'board-ink-ui-test' }) as unknown as Record<string, unknown>
    );

    const rawPoints = [
      { x: 40, y: 120, pressure: 0.5 },
      { x: 100, y: 60, pressure: 0.7 },
      { x: 180, y: 140, pressure: 0.6 },
      { x: 260, y: 90, pressure: 0.5 },
    ];
    expect(
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        unitId: unit.getUnitId(),
        elements: [
          {
            id: 'ink-wave-1',
            type: 'ink',
            points: rawPoints,
            stroke: '#2563EB',
            strokeWidth: 4,
            opacity: 1,
            x: 40,
            y: 60,
            width: 220,
            height: 80,
          },
        ],
      })
    ).toBe(true);

    selectionService.selectElements(['ink-wave-1']);

    const ConnectedInspector = connectInjector(BoardsInspectorPanel, injector);
    const ConnectedCanvas = connectInjector(BoardsInfiniteCanvas, injector);

    const initialInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(initialInspectorHtml).toContain('data-testid="boards-ink-inspector"');
    expect(initialInspectorHtml).toContain('data-testid="board-ink-convert-to-pen"');
    expect(initialInspectorHtml).toContain('转为贝塞尔钢笔路径');
    expect(initialInspectorHtml).toContain('data-testid="board-ink-toggle-anchor-edit"');
    expect(initialInspectorHtml).toContain('编辑锚点');

    const penModel = convertBrushModelToPenModel({
      kind: 'brush',
      points: rawPoints.map((p, idx) => ({ ...p, t: idx })),
      color: '#2563EB',
      width: 4,
      opacity: 1,
    });
    const pathData = buildPenSvgPath(penModel, { x: 0, y: 0 });
    const bounds = getInkModelBounds(penModel);

    expect(
      commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        unitId: unit.getUnitId(),
        updates: [
          {
            id: 'ink-wave-1',
            patch: {
              penModel,
              pathData,
              x: bounds.left,
              y: bounds.top,
              width: Math.max(4, bounds.width),
              height: Math.max(4, bounds.height),
            },
          },
        ],
      })
    ).toBe(true);

    selectionService.setInkAnchorEditElementId('ink-wave-1');
    selectionService.setInkActiveAnchorIndex(1);

    const editInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(editInspectorHtml).toContain('data-testid="board-ink-cycle-anchor-type"');
    expect(editInspectorHtml).toContain('data-testid="board-ink-delete-anchor"');

    const editCanvasHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(editCanvasHtml).toContain('data-testid="board-ink-anchor-overlay"');
    expect(editCanvasHtml).toContain('data-testid="board-ink-anchor-handle"');
    expect(editCanvasHtml).toContain('data-testid="board-ink-tangent-line"');
    expect(editCanvasHtml).toContain(' C ');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('enforces zero raw emojis in source code and zero Node fs/zlib/crypto shims in compiled bundles', () => {
    const emojiRegex = /\p{Extended_Pictographic}/u;
    const srcDirs = [
      resolve(__dirname, '..'),
      resolve(__dirname, '../../../boards/src'),
    ];

    for (const dir of srcDirs) {
      for (const file of collectAllSourceFiles(dir)) {
        const text = readFileSync(file, 'utf8');
        expect(emojiRegex.test(text), `Unexpected emoji found in ${file}`).toBe(false);
      }
    }

    for (const rel of [
      '../../lib/es/index.js',
      '../../lib/cjs/index.js',
      '../../../boards/lib/es/index.js',
      '../../../boards/lib/cjs/index.js',
    ]) {
      const bundlePath = resolve(__dirname, rel);
      if (existsSync(bundlePath)) {
        const bundleCode = readFileSync(bundlePath, 'utf8');
        expect(bundleCode).not.toContain('__require("fs")');
        expect(bundleCode).not.toContain('__require("zlib")');
        expect(bundleCode).not.toContain('__require("crypto")');
      }
    }

    const boardsFacadeCjs = resolve(__dirname, '../../../boards/lib/cjs/facade/index.js');
    if (existsSync(boardsFacadeCjs)) {
      const facadeCode = readFileSync(boardsFacadeCjs, 'utf8');
      expect(facadeCode).not.toContain('createIdentifier(');
    }
  });
});
