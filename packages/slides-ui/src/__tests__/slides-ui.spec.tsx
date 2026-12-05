import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { join, resolve } from 'node:path';
import {
  ICommandService,
  IUniverInstanceService,
  LocaleService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import {
  BuiltInUIPart,
  ComponentManager,
  connectInjector,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
} from '@univerjs/ui';
import {
  createSampleExecutiveDeckData,
  exportPptxBytes,
  ISlideSelectionService,
  type ISlideUnitData,
  SetActiveSlidePageCommand,
  type SlideUnitModel,
  UniverSlidesPlugin,
} from '@yudaocode/univer-slides';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { BehaviorSubject } from 'rxjs';
import { describe, expect, it, vi } from 'vitest';
import enUS from '../locale/en-US';
import zhCN from '../locale/zh-CN';
import {
  AdjustSlidesZoomOperation,
  ExportSlidesPdfOperation,
  ExportSlidesPptxOperation,
  ImportSlidesPptxOperation,
  SLIDES_INSPECTOR_COMPONENT_KEY,
  SLIDES_INSPECTOR_SIDEBAR_ID,
  SlidesCanvasStage,
  SlidesInspectorPanel,
  SlidesLeftSidebar,
  SlidesPresenterModal,
  SlidesStatusBar,
  SlidesUIController,
  StartSlideShowOperation,
  ToggleSlidesFindReplaceOperation,
  ToggleSlidesGridOperation,
  ToggleSlidesInspectorOperation,
  UniverSlidesUIPlugin,
} from '../index';

function collectSourceFiles(dir: string): string[] {
  const result: string[] = [];
  if (!existsSync(dir)) return result;
  for (const entry of readdirSync(dir)) {
    if (entry === 'node_modules' || entry === 'lib' || entry === '__tests__') continue;
    const full = join(dir, entry);
    const st = statSync(full);
    if (st.isDirectory()) {
      result.push(...collectSourceFiles(full));
    } else if (/\.(ts|tsx|css|md)$/.test(entry)) {
      result.push(full);
    }
  }
  return result;
}

describe('@yudaocode/univer-slides-ui workbench registration, SSR views & hygiene', () => {
  it('registers UniverSlidesUIPlugin (UNIVER_SLIDE), UI parts, Inspector sidebar, Ribbon menus, and UI operations', async () => {
    expect(UniverSlidesUIPlugin.type).toBe(UniverInstanceType.UNIVER_SLIDE);

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverSlidesPlugin);
    const injector = univer.__getInjector();

    injector.get(LocaleService).load({
      [LocaleType.ZH_CN]: zhCN,
      [LocaleType.EN_US]: enUS,
    });

    const registeredParts = new Map<string, unknown>();
    const mockUiPartsService = {
      registerComponent: vi.fn((part: string, fn: unknown) => {
        registeredParts.set(part, fn);
        return { dispose: vi.fn() };
      }),
    };
    const mockMenuManager = {
      appendRootMenu: vi.fn(),
      mergeMenu: vi.fn(),
    };
    const sidebarState: { visible: boolean; options: { id?: string } | null } = {
      visible: false,
      options: null,
    };
    const mockSidebarService = {
      get visible() {
        return sidebarState.visible;
      },
      get options() {
        return sidebarState.options;
      },
      open: vi.fn((opts: { id?: string }) => {
        sidebarState.visible = true;
        sidebarState.options = opts;
      }),
      close: vi.fn(() => {
        sidebarState.visible = false;
        sidebarState.options = null;
      }),
      sidebarOptions$: new BehaviorSubject({}),
    };

    const componentManager = injector.createInstance(ComponentManager);
    const iconManager = injector.createInstance(IconManager);

    injector.add([IUIPartsService, { useValue: mockUiPartsService as unknown as IUIPartsService }]);
    injector.add([IMenuManagerService, { useValue: mockMenuManager as unknown as IMenuManagerService }]);
    injector.add([ISidebarService, { useValue: mockSidebarService as unknown as ISidebarService }]);
    injector.add([ComponentManager, { useValue: componentManager }]);
    injector.add([IconManager, { useValue: iconManager }]);

    const controller = injector.createInstance(SlidesUIController, {
      defaultOpenInspector: false,
    });

    expect(registeredParts.has(BuiltInUIPart.LEFT_SIDEBAR)).toBe(true);
    expect(registeredParts.has(BuiltInUIPart.CONTENT)).toBe(true);
    expect(registeredParts.has(BuiltInUIPart.FOOTER)).toBe(true);
    expect(registeredParts.has(BuiltInUIPart.GLOBAL)).toBe(true);
    expect(componentManager.get(SLIDES_INSPECTOR_COMPONENT_KEY)).toBe(SlidesInspectorPanel);
    expect(mockMenuManager.appendRootMenu).toHaveBeenCalledTimes(1);
    expect(mockMenuManager.mergeMenu).toHaveBeenCalledTimes(1);

    const instanceService = injector.get(IUniverInstanceService);
    const unit = instanceService.createUnit<Partial<ISlideUnitData>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      createSampleExecutiveDeckData({ id: 'ui-deck-1', name: 'UI 集成验证文稿' })
    );

    const commandService = injector.get(ICommandService);
    const selService = injector.get(ISlideSelectionService);

    // Toggle Inspector Sidebar open & close
    await commandService.executeCommand(ToggleSlidesInspectorOperation.id);
    expect(sidebarState.visible).toBe(true);
    expect(sidebarState.options?.id).toBe(SLIDES_INSPECTOR_SIDEBAR_ID);
    await commandService.executeCommand(ToggleSlidesInspectorOperation.id);
    expect(sidebarState.visible).toBe(false);

    // Toggle Grid, FindReplace, Zoom, and StartSlideShow
    await commandService.executeCommand(ToggleSlidesGridOperation.id);
    expect(selService.getState().showGrid).toBe(true);
    await commandService.executeCommand(ToggleSlidesFindReplaceOperation.id);
    expect(selService.getState().findReplaceOpen).toBe(true);
    await commandService.executeCommand(AdjustSlidesZoomOperation.id, { zoom: 1.2 });
    expect(selService.getState().zoom).toBe(1.2);
    await commandService.executeCommand(StartSlideShowOperation.id, {
      mode: 'presenter',
      fromStart: true,
    });
    expect(selService.getState().presenterOpen).toBe(true);
    expect(selService.getState().presenterMode).toBe('presenter');

    // Import & Export PPTX/PDF operations in headless Node
    const exportedBytes = await exportPptxBytes(unit.save());
    expect(
      await commandService.executeCommand(ImportSlidesPptxOperation.id, {
        unitId: 'ui-deck-1',
        bytes: exportedBytes,
      })
    ).toBe(true);
    expect(await commandService.executeCommand(ExportSlidesPptxOperation.id, { unitId: 'ui-deck-1' })).toBe(true);
    expect(
      await commandService.executeCommand(ExportSlidesPdfOperation.id, {
        unitId: 'ui-deck-1',
        handoutNotesMode: true,
      })
    ).toBe(true);

    controller.dispose();
    univer.dispose();
  });

  it('SSR-renders Sorter, Stage (shapes/charts/SmartArt/tables/notes), Inspector (all 3 tabs), StatusBar, and Presenter View cleanly', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverSlidesPlugin);
    const injector = univer.__getInjector();
    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);
    const selService = injector.get(ISlideSelectionService);

    instanceService.createUnit<Partial<ISlideUnitData>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      createSampleExecutiveDeckData({ id: 'ssr-deck-1', name: 'SSR 渲染测试文稿' })
    );

    const ConnectedSorter = connectInjector(SlidesLeftSidebar, injector);
    const ConnectedStage = connectInjector(SlidesCanvasStage, injector);
    const ConnectedInspector = connectInjector(SlidesInspectorPanel, injector);
    const ConnectedStatus = connectInjector(SlidesStatusBar, injector);
    const ConnectedPresenter = connectInjector(SlidesPresenterModal, injector);

    // 1. Left Sorter
    const sorterHtml = renderToStaticMarkup(React.createElement(ConnectedSorter));
    expect(sorterHtml).toContain('新建幻灯片');
    expect(sorterHtml).toContain('章节分组');
    expect(sorterHtml).toContain('一、经营总览');
    expect(sorterHtml).toContain('<svg');

    // 2. Stage across KPI+Chart slide, SmartArt slide, and Table slide + Speaker Notes
    commandService.syncExecuteCommand(SetActiveSlidePageCommand.id, {
      unitId: 'ssr-deck-1',
      slideId: 'slide-kpi-chart',
    });
    const stageChartHtml = renderToStaticMarkup(React.createElement(ConnectedStage));
    expect(stageChartHtml).toContain('智能图示 SmartArt');
    expect(stageChartHtml).toContain('演讲者备注');
    expect(stageChartHtml).toContain('分季度营业收入与毛利额对比');
    expect(stageChartHtml).toContain('重点解读华东与华南大区营收增长曲线');

    commandService.syncExecuteCommand(SetActiveSlidePageCommand.id, {
      unitId: 'ssr-deck-1',
      slideId: 'slide-smartart',
    });
    const stageSmartArtHtml = renderToStaticMarkup(React.createElement(ConnectedStage));
    expect(stageSmartArtHtml).toContain('四步高增长执行引擎');

    commandService.syncExecuteCommand(SetActiveSlidePageCommand.id, {
      unitId: 'ssr-deck-1',
      slideId: 'slide-table',
    });
    const stageTableHtml = renderToStaticMarkup(React.createElement(ConnectedStage));
    expect(stageTableHtml).toContain('华东大区');
    expect(stageTableHtml).toContain('<table');

    // 3. Right Inspector across Page, Element (selected chart), and Animation tabs
    selService.setInspectorTab('page');
    const inspectorPageHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(inspectorPageHtml).toContain('页面与母版');
    expect(inspectorPageHtml).toContain('主题配色方案');

    commandService.syncExecuteCommand(SetActiveSlidePageCommand.id, {
      unitId: 'ssr-deck-1',
      slideId: 'slide-kpi-chart',
    });
    selService.selectElements(['el-s2-chart']);
    selService.setInspectorTab('element');
    const inspectorElementHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(inspectorElementHtml).toContain('图表类型与数据集绑定');
    expect(inspectorElementHtml).toContain('动态报告引擎');

    selService.setInspectorTab('animation');
    const inspectorAnimHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(inspectorAnimHtml).toContain('元素动画时间轴');
    expect(inspectorAnimHtml).toContain('flyIn');

    // 4. Status Bar
    const statusHtml = renderToStaticMarkup(React.createElement(ConnectedStatus));
    expect(statusHtml).toContain('16:9');
    expect(statusHtml).toContain('演讲者视图');

    // 5. Dual-Pane Presenter Overlay
    selService.openPresenter('presenter', 0);
    const presenterHtml = renderToStaticMarkup(React.createElement(ConnectedPresenter));
    expect(presenterHtml).toContain('下一页预览');
    expect(presenterHtml).toContain('演讲者备注提词器');
    expect(presenterHtml).toContain('激光笔');
    expect(presenterHtml).toContain('画笔批注');
    expect(presenterHtml).toContain('00:00:00');

    univer.dispose();
  });

  it('enforces zero raw emojis and zero Node fs/zlib shims across slides and slides-ui', () => {
    const slidesRoot = resolve(__dirname, '../../../slides');
    const slidesUiRoot = resolve(__dirname, '../..');
    const allFiles = [
      ...collectSourceFiles(join(slidesRoot, 'src')),
      join(slidesRoot, 'README.md'),
      ...collectSourceFiles(join(slidesUiRoot, 'src')),
      join(slidesUiRoot, 'README.md'),
    ];

    // Emoji codepoint regex (excluding standard ASCII/Latin punctuation)
    const emojiRe = /[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/u;

    for (const filePath of allFiles) {
      if (!existsSync(filePath)) continue;
      const content = readFileSync(filePath, 'utf8');
      expect(emojiRe.test(content), `Found raw emoji in ${filePath}`).toBe(false);
    }

    for (const rel of ['../../lib/es/index.js', '../../lib/cjs/index.js']) {
      const target = resolve(__dirname, rel);
      if (existsSync(target)) {
        const bundle = readFileSync(target, 'utf8');
        expect(bundle).not.toContain('require("fs")');
        expect(bundle).not.toContain('require("zlib")');
      }
    }
  });
});
