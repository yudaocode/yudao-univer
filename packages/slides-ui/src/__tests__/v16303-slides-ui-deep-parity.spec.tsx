import { ICommandService, LocaleType, Univer, UniverInstanceType } from '@univerjs/core';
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
  ShapeTypeEnum,
  type SlideUnitModel,
  SMARTART_OFFICEART_LAYOUT_CATALOG,
  UniverSlidesPlugin,
} from '@yudaocode/univer-slides';
import slidesEnUS from '@yudaocode/univer-slides/locale/en-US';
import slidesZhCN from '@yudaocode/univer-slides/locale/zh-CN';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  MergeShapesCombineMenuFactory,
  SLIDE_SHAPE_FORMAT_RIBBON_GROUP_ADVANCED,
  SlidesCanvasStage,
  SlidesInspectorPanel,
  slidesMenuSchema,
  UniverSlidesUIPlugin,
} from '../index';
import uiEnUS from '../locale/en-US';
import uiZhCN from '../locale/zh-CN';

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

function collectLeafKeys(obj: Record<string, unknown>, prefix = ''): string[] {
  const keys: string[] = [];
  for (const [k, v] of Object.entries(obj)) {
    const nextKey = prefix ? `${prefix}.${k}` : k;
    if (v && typeof v === 'object' && !Array.isArray(v)) {
      keys.push(...collectLeafKeys(v as Record<string, unknown>, nextKey));
    } else {
      keys.push(nextKey);
    }
  }
  return keys.sort();
}

describe('@yudaocode/univer-slides-ui v1.6.303 Deep Parity Suite', () => {
  it('renders 25+ grouped OfficeArt URN SmartArt layouts and recursive multi-level outline tree in SlidesInspectorPanel', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    registerHeadlessUIDeps(univer);
    univer.registerPlugin(UniverSlidesPlugin);
    univer.registerPlugin(UniverSlidesUIPlugin);

    const unit = univer.createUnit<Record<string, unknown>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      { name: 'SmartArt URN UI Deck' }
    );
    const injector = univer.__getInjector();
    const cmd = injector.get(ICommandService);
    const sel = injector.get(ISlideSelectionService);
    const slideId = unit.getActiveSlideId();

    const orgUrn = 'urn:microsoft.com/office/officeart/2005/8/layout/orgChart1';
    cmd.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'smartArt',
      element: {
        id: 'sa-urn-tree-1',
        layout: 'hierarchy',
        layoutId: orgUrn,
        items: [
          {
            id: 'n-root',
            title: '集团总裁',
            subtitle: 'CEO',
            children: [
              {
                id: 'n-vp',
                title: '研发中心',
                subtitle: 'VP Eng',
                children: [
                  {
                    id: 'n-team',
                    title: '平台架构组',
                    subtitle: 'Core Arch',
                  },
                ],
              },
            ],
          },
        ],
      },
    });

    sel.selectElements(['sa-urn-tree-1']);
    sel.setInspectorTab('element');

    const ConnectedInspector = connectInjector(SlidesInspectorPanel, injector);
    const html = renderToStaticMarkup(<ConnectedInspector />);

    // 1. All 28 OfficeArt URN layouts are rendered inside grouped <optgroup> options
    expect(SMARTART_OFFICEART_LAYOUT_CATALOG.length).toBeGreaterThanOrEqual(25);
    for (const entry of SMARTART_OFFICEART_LAYOUT_CATALOG) {
      expect(html).toContain(`value="${entry.urn}"`);
    }
    expect(html).toContain('<optgroup');

    // 2. Recursive multi-level outline tree renders depth 0, depth 1, and depth 2 nodes with controls
    expect(html).toContain('data-smartart-depth="0"');
    expect(html).toContain('data-smartart-depth="1"');
    expect(html).toContain('data-smartart-depth="2"');
    expect(html).toContain('L1');
    expect(html).toContain('L2');
    expect(html).toContain('L3');
    expect(html).toContain('value="集团总裁"');
    expect(html).toContain('value="研发中心"');
    expect(html).toContain('value="平台架构组"');
    expect(html).toContain('+子项');
    expect(html).toContain('升级');
    expect(html).toContain('降级');
    expect(html).toContain('删除');
    expect(html).toContain('布尔组合 (异或)');

    univer.dispose();
  });

  it('renders clipped image geometry on SlidesCanvasStage and registers MergeShapesCombineMenuFactory in menu.schema.ts', () => {
    // 1. Verify 'combine' boolean operation is wired in slidesMenuSchema alongside union/intersect/subtract/fragment
    const advancedGroup = (
      slidesMenuSchema as Record<string, Record<string, unknown>>
    )[SLIDE_SHAPE_FORMAT_RIBBON_GROUP_ADVANCED];
    expect(advancedGroup).toBeTruthy();
    expect(advancedGroup['slides-ui.menu.merge-shapes-union']).toBeTruthy();
    expect(advancedGroup['slides-ui.menu.merge-shapes-combine']).toBeTruthy();
    expect(advancedGroup['slides-ui.menu.merge-shapes-intersect']).toBeTruthy();
    expect(advancedGroup['slides-ui.menu.merge-shapes-subtract']).toBeTruthy();
    expect(advancedGroup['slides-ui.menu.merge-shapes-fragment']).toBeTruthy();

    const combineItem = MergeShapesCombineMenuFactory();
    expect(combineItem.id).toBe('slides-ui.menu.merge-shapes-combine');
    expect(combineItem.params).toEqual({ mode: 'combine' });

    // 2. Verify SlidesCanvasStage renders SVG <clipPath> for clipped image element
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    registerHeadlessUIDeps(univer);
    univer.registerPlugin(UniverSlidesPlugin);
    univer.registerPlugin(UniverSlidesUIPlugin);

    const unit = univer.createUnit<Record<string, unknown>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      { name: 'Clipped Stage Deck' }
    );
    const injector = univer.__getInjector();
    const cmd = injector.get(ICommandService);
    const slideId = unit.getActiveSlideId();

    cmd.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: unit.getUnitId(),
      slideId,
      elementType: 'image',
      element: {
        id: 'clipped-img-1',
        src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
        prstGeom: ShapeTypeEnum.Hexagon,
        width: 240,
        height: 180,
      },
    });

    const ConnectedStage = connectInjector(SlidesCanvasStage, injector);
    const stageHtml = renderToStaticMarkup(<ConnectedStage />);
    expect(stageHtml).toContain('stage-img-clip-clipped-img-1');
    expect(stageHtml).toContain('<clipPath');

    univer.dispose();
  });

  it('maintains 100% locale key symmetry between zh-CN and en-US in both slides and slides-ui', () => {
    expect(collectLeafKeys(slidesZhCN)).toEqual(collectLeafKeys(slidesEnUS));
    expect(collectLeafKeys(uiZhCN)).toEqual(collectLeafKeys(uiEnUS));
  });
});
