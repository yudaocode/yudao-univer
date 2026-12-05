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
  BoardSelectionService,
  type BoardUnitModel,
  createSampleArchitectureBoardData,
  IBoardSelectionService,
  UniverBoardsPlugin,
} from '@yudaocode/univer-boards';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  BOARD_ICON_MAP,
  BoardsInfiniteCanvas,
  BoardsInspectorPanel,
  BoardsLeftSidebar,
  BoardsMermaidModal,
  BoardsStatusBar,
  ExportBoardFileOperation,
  FitBoardToScreenOperation,
  OpenBoardMermaidModalOperation,
  SetBoardToolOperation,
  StartBoardPresentationOperation,
  UNIVER_BOARDS_UI_PLUGIN_NAME,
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
