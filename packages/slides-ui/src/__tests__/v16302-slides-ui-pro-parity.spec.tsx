import { ICommandService, LocaleType, Univer, UniverInstanceType } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  ComponentManager,
  connectInjector,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
} from '@univerjs/ui';
import {
  AddSlideElementCommand,
  ISlideSelectionService,
  type SlideUnitModel,
  UniverSlidesPlugin,
} from '@yudaocode/univer-slides';
import '@yudaocode/univer-slides/facade';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  GoToSlidePresentationOperation,
  MergeSlideShapesCommand,
  NextSlidePresentationOperation,
  PreviousSlidePresentationOperation,
  SLIDE_CHART_FORMAT_RIBBON_TAB,
  SLIDE_MENU_INSERT_SHAPE_ID,
  SLIDE_MENU_INSERT_TEXT_ID,
  SLIDE_SHAPE_FORMAT_RIBBON_GROUP_ADVANCED,
  SLIDE_SHAPE_FORMAT_RIBBON_TAB,
  SlidesCanvasStage,
  SlidesInspectorPanel,
  SlidesLeftSidebar,
  StartSlidePresentationOperation,
  StopSlidePresentationOperation,
  UniverSlidesChartUIPlugin,
  UniverSlidesMobileUIPlugin,
  UniverSlidesTableUIPlugin,
  UniverSlidesUIPlugin,
} from '../index';

function registerHeadlessUIDeps(univer: Univer) {
  const injector = univer.__getInjector();
  const mockMenuManager = {
    appendRootMenu: vi.fn(),
    mergeMenu: vi.fn(),
  };
  const mockUiPartsService = {
    registerComponent: vi.fn(() => ({ dispose: vi.fn() })),
  };
  const mockSidebarService = {
    visible: false,
    options: null,
    open: vi.fn(),
    close: vi.fn(),
  };
  injector.add([ComponentManager]);
  injector.add([IconManager]);
  injector.add([IMenuManagerService, { useValue: mockMenuManager as unknown as IMenuManagerService }]);
  injector.add([IUIPartsService, { useValue: mockUiPartsService as unknown as IUIPartsService }]);
  injector.add([ISidebarService, { useValue: mockSidebarService as unknown as ISidebarService }]);
  return { mockMenuManager, mockUiPartsService, mockSidebarService };
}

describe('@yudaocode/univer-slides-ui Pro 1.6.3 Clean-Room Parity Suite', () => {
  it('supports @yudaocode/univer-slides-ui/facade isTextEditing() and endTextEditingAsync()', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    registerHeadlessUIDeps(univer);
    univer.registerPlugin(UniverSlidesPlugin);
    univer.registerPlugin(UniverSlidesUIPlugin);
    univer.registerPlugin(UniverSlidesTableUIPlugin);
    univer.registerPlugin(UniverSlidesChartUIPlugin);

    expect(UniverSlidesMobileUIPlugin).toBe(UniverSlidesUIPlugin);
    expect(SLIDE_SHAPE_FORMAT_RIBBON_TAB).toBe('ribbon.shapeFormat');
    expect(SLIDE_SHAPE_FORMAT_RIBBON_GROUP_ADVANCED).toBe('ribbon.shapeFormat.advanced');
    expect(SLIDE_CHART_FORMAT_RIBBON_TAB).toBe('ribbon.chartFormat');
    expect(SLIDE_MENU_INSERT_TEXT_ID).toBe('slide.menu.insert.text');
    expect(SLIDE_MENU_INSERT_SHAPE_ID).toBe('slide.menu.insert.shape');
    expect(MergeSlideShapesCommand.id).toBe('slides.command.merge-shapes');

    const univerAPI = FUniver.newAPI(univer);
    const presentation = univerAPI.createPresentation({ name: 'UI Facade Deck' });
    const sel = univer.__getInjector().get(ISlideSelectionService);

    expect(presentation.isTextEditing()).toBe(false);
    sel.setEditingElement('el-1');
    expect(presentation.isTextEditing()).toBe(true);

    const ended = await presentation.endTextEditingAsync();
    expect(ended).toBe(true);
    expect(presentation.isTextEditing()).toBe(false);
    expect(await presentation.endTextEditingAsync()).toBe(false);

    univer.dispose();
  });

  it('executes canonical presentation operations (start, previous=false at start, next, go-to-slide, auto-stop at end)', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    registerHeadlessUIDeps(univer);
    univer.registerPlugin(UniverSlidesPlugin);
    univer.registerPlugin(UniverSlidesUIPlugin);

    const univerAPI = FUniver.newAPI(univer);
    const presentation = univerAPI.createPresentation({ name: 'Presentation Flow' });
    const slide2 = presentation.appendSlide({ name: 'Slide 2' })!;
    const slide3 = presentation.appendSlide({ name: 'Slide 3' })!;

    const commandService = univer.__getInjector().get(ICommandService);
    const sel = univer.__getInjector().get(ISlideSelectionService);

    // Start from beginning
    expect(
      await commandService.executeCommand(StartSlidePresentationOperation.id, {
        fromBeginning: true,
      })
    ).toBe(true);
    expect(sel.getState().presenterOpen).toBe(true);
    expect(sel.getState().presenterSlideIndex).toBe(0);

    // Previous on first slide returns false when not looping
    expect(await commandService.executeCommand(PreviousSlidePresentationOperation.id)).toBe(false);
    expect(sel.getState().presenterSlideIndex).toBe(0);

    // Next advances to slide 2
    expect(await commandService.executeCommand(NextSlidePresentationOperation.id)).toBe(true);
    expect(sel.getState().presenterSlideIndex).toBe(1);

    // Go directly to slide 3
    expect(
      await commandService.executeCommand(GoToSlidePresentationOperation.id, {
        slideId: slide3.getId(),
      })
    ).toBe(true);
    expect(sel.getState().presenterSlideIndex).toBe(2);

    // Previous moves back to slide 2
    expect(await commandService.executeCommand(PreviousSlidePresentationOperation.id)).toBe(true);
    expect(sel.getState().presenterSlideIndex).toBe(1);

    // Advance to slide 3, then next on last slide stops presentation automatically
    expect(await commandService.executeCommand(NextSlidePresentationOperation.id)).toBe(true);
    expect(sel.getState().presenterSlideIndex).toBe(2);
    expect(await commandService.executeCommand(NextSlidePresentationOperation.id)).toBe(true);
    expect(sel.getState().presenterOpen).toBe(false);

    // Start at specific slide & manual stop
    expect(
      await commandService.executeCommand(StartSlidePresentationOperation.id, {
        startSlideId: slide2.getId(),
      })
    ).toBe(true);
    expect(sel.getState().presenterOpen).toBe(true);
    expect(sel.getState().presenterSlideIndex).toBe(1);
    expect(await commandService.executeCommand(StopSlidePresentationOperation.id)).toBe(true);
    expect(sel.getState().presenterOpen).toBe(false);

    univer.dispose();
  });

  it('supports editor: { enabled: false } viewer mode and upgraded SmartArt, Table, and Chart Inspector controls', () => {
    // 1. Viewer mode (`editor: { enabled: false }`)
    const viewerUniver = new Univer({ locale: LocaleType.ZH_CN });
    const { mockMenuManager } = registerHeadlessUIDeps(viewerUniver);
    viewerUniver.registerPlugin(UniverSlidesPlugin);
    viewerUniver.registerPlugin(UniverSlidesUIPlugin, {
      editor: { enabled: false },
    });
    viewerUniver.createUnit(UniverInstanceType.UNIVER_SLIDE, { name: 'Viewer Deck' });

    const viewerInjector = viewerUniver.__getInjector();
    expect(viewerInjector.get(ISlideSelectionService).getState().editorEnabled).toBe(false);
    expect(mockMenuManager.appendRootMenu).not.toHaveBeenCalled();

    const ViewerView = connectInjector(
      () => (
        <div>
          <SlidesLeftSidebar />
          <SlidesCanvasStage />
        </div>
      ),
      viewerInjector
    );
    const viewerHtml = renderToStaticMarkup(<ViewerView />);
    expect(viewerHtml).toContain('只读浏览模式 (Viewer Mode)');
    expect(viewerHtml).toContain('从头放映');
    expect(viewerHtml).not.toContain('新建幻灯片');
    viewerUniver.dispose();

    // 2. Upgraded SmartArt, Table & Chart Inspector controls
    const editUniver = new Univer({ locale: LocaleType.ZH_CN });
    const editMocks = registerHeadlessUIDeps(editUniver);
    editUniver.registerPlugin(UniverSlidesPlugin);
    editUniver.registerPlugin(UniverSlidesUIPlugin);

    const unit = editUniver.createUnit<Record<string, unknown>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      { name: 'Inspector Parity Deck' }
    );
    expect(editMocks.mockMenuManager.appendRootMenu).toHaveBeenCalled();
    const injector = editUniver.__getInjector();
    const cmd = injector.get(ICommandService);
    const sel = injector.get(ISlideSelectionService);
    const slideId = unit.getActiveSlideId();
    const ConnectedInspector = connectInjector(SlidesInspectorPanel, injector);

    cmd.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'smartArt',
      element: { id: 'sa-ui-1' },
    });
    sel.selectElements(['sa-ui-1']);
    sel.setInspectorTab('element');

    const saHtml = renderToStaticMarkup(<ConnectedInspector />);
    expect(saHtml).toContain('排列方向');
    expect(saHtml).toContain('降级');
    expect(saHtml).toContain('布尔组合');

    cmd.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'table',
      element: { id: 'tbl-ui-1', rows: 3, cols: 3 },
    });
    sel.selectElements(['tbl-ui-1']);
    const tblHtml = renderToStaticMarkup(<ConnectedInspector />);
    expect(tblHtml).toContain('合并单元格');
    expect(tblHtml).toContain('拆分单元格');

    cmd.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'chart',
      element: { id: 'chart-ui-1' },
    });
    sel.selectElements(['chart-ui-1']);
    const chartHtml = renderToStaticMarkup(<ConnectedInspector />);
    expect(chartHtml).toContain('图表数据系列');
    expect(chartHtml).toContain('+ 添加数据系列');

    editUniver.dispose();
  });
});
