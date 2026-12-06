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
  AddSlideCommentCommand,
  AddSlideElementCommand,
  createSampleExecutiveDeckData,
  exportPptxBytes,
  GroupSlideElementsCommand,
  ISlideSelectionService,
  type ISlideShapeElement,
  type ISlideTextElement,
  type ISlideUnitData,
  MergeSlideShapesCommand,
  ReplySlideCommentCommand,
  ResolveSlideCommentCommand,
  SetActiveSlidePageCommand,
  type SlideUnitModel,
  UngroupSlideElementsCommand,
  UniverSlidesPlugin,
  UpdateSlideElementsCommand,
  UpdateSlideMasterCommand,
  UpdateSlideShowSettingsCommand,
} from '@yudaocode/univer-slides';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { BehaviorSubject } from 'rxjs';
import { describe, expect, it, vi } from 'vitest';
import enUS from '../locale/en-US';
import zhCN from '../locale/zh-CN';
import {
  AdjustSlidesZoomOperation,
  ExportSlidesImagesOperation,
  ExportSlidesPdfOperation,
  ExportSlidesPptxOperation,
  ImportSlidesPptxOperation,
  SLIDES_INSPECTOR_COMPONENT_KEY,
  SLIDES_INSPECTOR_SIDEBAR_ID,
  SlidesCanvasStage,
  SlidesFindReplaceBar,
  SlidesInspectorPanel,
  SlidesLeftSidebar,
  SlidesPresenterModal,
  SlidesStatusBar,
  SlidesUIController,
  StartSlideShowOperation,
  ToggleSlideMasterViewOperation,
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
    expect(presenterHtml).toContain('自动轮播');
    expect(presenterHtml).toContain('循环放映');

    univer.dispose();
  });

  it('SSR-renders Master View editor, Action & Morph inspector, Audio/Video media controls, and image export operations cleanly', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverSlidesPlugin);
    const injector = univer.__getInjector();
    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);
    const selService = injector.get(ISlideSelectionService);

    commandService.registerCommand(ToggleSlideMasterViewOperation);
    commandService.registerCommand(ExportSlidesImagesOperation);

    instanceService.createUnit<Partial<ISlideUnitData>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      createSampleExecutiveDeckData({ id: 'ssr-v16219-deck', name: '高级视图测试文稿' })
    );

    const ConnectedSorter = connectInjector(SlidesLeftSidebar, injector);
    const ConnectedStage = connectInjector(SlidesCanvasStage, injector);
    const ConnectedInspector = connectInjector(SlidesInspectorPanel, injector);
    const ConnectedPresenter = connectInjector(SlidesPresenterModal, injector);

    // 1. Update Master with global badge & footer and verify Stage renders Master elements behind slide
    commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
      unitId: 'ssr-v16219-deck',
      patch: {
        footerText: '企业全局页脚标识',
        masterElements: [
          {
            id: 'm-badge-1',
            type: 'shape',
            name: '全局角标',
            shapeType: 'roundRect',
            x: 800,
            y: 16,
            width: 120,
            height: 28,
            fillColor: '#1d4ed8',
            strokeColor: '#60a5fa',
            strokeWidth: 1,
            text: 'GLOBAL-MASTER',
          },
        ],
      },
    });

    const normalStageHtml = renderToStaticMarkup(React.createElement(ConnectedStage));
    expect(normalStageHtml).toContain('GLOBAL-MASTER');
    expect(normalStageHtml).toContain('企业全局页脚标识');
    expect(normalStageHtml).toContain('编辑母版视图');
    expect(normalStageHtml).toContain('导出图片');

    // 2. Enter Master View & Layout View
    await commandService.executeCommand(ToggleSlideMasterViewOperation.id, { open: true });
    expect(selService.getState().masterViewOpen).toBe(true);

    const masterSorterHtml = renderToStaticMarkup(React.createElement(ConnectedSorter));
    expect(masterSorterHtml).toContain('母版与版式结构');
    expect(masterSorterHtml).toContain('退出母版视图');
    expect(masterSorterHtml).toContain('标题和内容');

    const masterStageHtml = renderToStaticMarkup(React.createElement(ConnectedStage));
    expect(masterStageHtml).toContain('母版编辑模式');
    expect(masterStageHtml).toContain('退出母版视图');

    selService.setActiveMasterTarget('master-default', 'layout-two-column');
    const layoutStageHtml = renderToStaticMarkup(React.createElement(ConnectedStage));
    expect(layoutStageHtml).toContain('两栏内容');
    expect(layoutStageHtml).toContain('leftColumn');

    // Exit Master View
    await commandService.executeCommand(ToggleSlideMasterViewOperation.id, { open: false });
    expect(selService.getState().masterViewOpen).toBe(false);

    // 3. Add Video & Audio elements + configure Action & Morph on an element
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: 'ssr-v16219-deck',
      slideId: 'slide-cover',
      elementType: 'video',
      element: { id: 'vid-1', name: '宣传片', src: 'https://example.com/demo.mp4' },
    });
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: 'ssr-v16219-deck',
      slideId: 'slide-cover',
      elementType: 'audio',
      element: { id: 'aud-1', name: '解说音', src: 'https://example.com/voice.mp3' },
    });
    commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
      unitId: 'ssr-v16219-deck',
      slideId: 'slide-cover',
      updates: [
        {
          id: 'el-cover-badge',
          patch: {
            morphName: '!!quarterPill',
            action: {
              trigger: 'click',
              type: 'slide',
              targetSlideId: 'slide-table',
              tooltip: '跳转至明细页',
            },
          },
        },
      ],
    });
    commandService.syncExecuteCommand(UpdateSlideShowSettingsCommand.id, {
      unitId: 'ssr-v16219-deck',
      patch: { autoAdvanceDefaultMs: 3000, loopContinuously: true },
    });

    const mediaStageHtml = renderToStaticMarkup(React.createElement(ConnectedStage));
    expect(mediaStageHtml).toContain('<video');
    expect(mediaStageHtml).toContain('<audio');
    expect(mediaStageHtml).toContain('univer-slides-action-indicator');

    // Inspector: Action & Morph card + Video media card
    selService.selectElements(['el-cover-badge']);
    selService.setInspectorTab('element');
    const actionInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(actionInspectorHtml).toContain('交互动作与平滑变形 (Action &amp; Morph)');
    expect(actionInspectorHtml).toContain('!!quarterPill');
    expect(actionInspectorHtml).toContain('跳转到指定幻灯片');

    selService.selectElements(['vid-1']);
    const videoInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(videoInspectorHtml).toContain('视频媒体播放配置');

    // Presenter: Action hotspot + live HTML5 <video>/<audio> + active auto-advance/loop toggles
    selService.openPresenter('fullscreen', 0);
    const livePresenterHtml = renderToStaticMarkup(React.createElement(ConnectedPresenter));
    expect(livePresenterHtml).toContain('univer-slides-presenter-action-hotspot');
    expect(livePresenterHtml).toContain('<video');
    expect(livePresenterHtml).toContain('<audio');
    expect(livePresenterHtml).toContain('自动轮播');
    expect(livePresenterHtml).toContain('循环放映');

    // Image export operations (single PNG & batch all slides) in headless Node
    expect(
      await commandService.executeCommand(ExportSlidesImagesOperation.id, {
        unitId: 'ssr-v16219-deck',
        format: 'png',
        scale: 2,
      })
    ).toBe(true);
    expect(
      await commandService.executeCommand(ExportSlidesImagesOperation.id, {
        unitId: 'ssr-v16219-deck',
        allSlides: true,
        format: 'png',
        scale: 2,
      })
    ).toBe(true);

    univer.dispose();
  });

  it('SSR-renders Group/Ungroup boxes, SlidesFindReplaceBar, Shape Boolean & WordArt Warp UI, Thread Comment pins & Inspector tab, and encrypted PPTX UI operations', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverSlidesPlugin);
    const injector = univer.__getInjector();
    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);
    const selService = injector.get(ISlideSelectionService);

    commandService.registerCommand(ExportSlidesPptxOperation);
    commandService.registerCommand(ImportSlidesPptxOperation);

    const unit = instanceService.createUnit<Partial<ISlideUnitData>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      createSampleExecutiveDeckData({ id: 'ssr-wave1e-deck', name: 'Wave 1E UI 测试文稿' })
    );

    const ConnectedStage = connectInjector(SlidesCanvasStage, injector);
    const ConnectedFindBar = connectInjector(SlidesFindReplaceBar, injector);
    const ConnectedInspector = connectInjector(SlidesInspectorPanel, injector);

    // 1. Add warped WordArt text + two shapes, merge shapes, and group elements
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: 'ssr-wave1e-deck',
      slideId: 'slide-cover',
      elementType: 'text',
      element: {
        id: 'ui-warp-1',
        x: 80,
        y: 360,
        width: 280,
        height: 60,
        text: 'Curved Banner Title',
        textWarp: 'archUp',
      } as Partial<ISlideTextElement>,
    });
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: 'ssr-wave1e-deck',
      slideId: 'slide-cover',
      elementType: 'shape',
      element: {
        id: 'ui-bool-1',
        shapeType: 'rect',
        x: 420,
        y: 340,
        width: 120,
        height: 90,
        fillColor: '#2563eb',
      } as Partial<ISlideShapeElement>,
    });
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: 'ssr-wave1e-deck',
      slideId: 'slide-cover',
      elementType: 'shape',
      element: {
        id: 'ui-bool-2',
        shapeType: 'ellipse',
        x: 480,
        y: 340,
        width: 120,
        height: 90,
        fillColor: '#10b981',
      } as Partial<ISlideShapeElement>,
    });
    expect(
      commandService.syncExecuteCommand(MergeSlideShapesCommand.id, {
        unitId: 'ssr-wave1e-deck',
        slideId: 'slide-cover',
        elementIds: ['ui-bool-1', 'ui-bool-2'],
        mode: 'union',
      })
    ).toBe(true);

    const mergedId = selService.getSelectedElementIds()[0];
    expect(
      commandService.syncExecuteCommand(GroupSlideElementsCommand.id, {
        unitId: 'ssr-wave1e-deck',
        slideId: 'slide-cover',
        elementIds: ['ui-warp-1', mergedId],
        groupId: 'ui-grp-1',
      })
    ).toBe(true);

    // 2. Add thread comment + reply + open Find & Replace bar
    expect(
      commandService.syncExecuteCommand(AddSlideCommentCommand.id, {
        unitId: 'ssr-wave1e-deck',
        slideId: 'slide-cover',
        id: 'ui-cmt-1',
        elementId: 'ui-grp-1',
        author: '陈产品',
        text: '请核对封面组合标题视觉层次',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(ReplySlideCommentCommand.id, {
        unitId: 'ssr-wave1e-deck',
        slideId: 'slide-cover',
        commentId: 'ui-cmt-1',
        author: '李设计',
        text: '已完成弧形艺术字与布尔形状合并',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(ResolveSlideCommentCommand.id, {
        unitId: 'ssr-wave1e-deck',
        slideId: 'slide-cover',
        commentId: 'ui-cmt-1',
        resolved: true,
      })
    ).toBe(true);

    selService.setFindReplaceOpen(true);
    const stageHtml = renderToStaticMarkup(React.createElement(ConnectedStage));
    expect(stageHtml).toContain('univer-slides-find-bar');
    expect(stageHtml).toContain('univer-slides-group-box');
    expect(stageHtml).toContain('<textPath');
    expect(stageHtml).toContain('Curved Banner Title');
    expect(stageHtml).toContain('univer-slides-comment-pin');
    expect(stageHtml).toContain('合并形状');
    expect(stageHtml).toContain('取消组合');

    // Standalone SlidesFindReplaceBar with initialQuery
    const findBarHtml = renderToStaticMarkup(
      React.createElement(ConnectedFindBar, { initialQuery: '华东大区' })
    );
    expect(findBarHtml).toContain('表格单元格');
    expect(findBarHtml).toContain('全字匹配');
    expect(findBarHtml).toContain('含备注');

    // 3. Inspector: Element tab (Group info + Alt Text), Page tab (Accessibility & Reading Order), Comments tab
    selService.selectElements(['ui-grp-1']);
    selService.setInspectorTab('element');
    const groupInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(groupInspectorHtml).toContain('组合对象信息');
    expect(groupInspectorHtml).toContain('无障碍替代文本');

    // Ungroup and inspect curved text element
    expect(
      commandService.syncExecuteCommand(UngroupSlideElementsCommand.id, {
        unitId: 'ssr-wave1e-deck',
        slideId: 'slide-cover',
        groupId: 'ui-grp-1',
      })
    ).toBe(true);
    selService.selectElements(['ui-warp-1']);
    const textWarpInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(textWarpInspectorHtml).toContain('艺术字弯曲');
    expect(textWarpInspectorHtml).toContain('archUp');

    selService.setInspectorTab('page');
    const pageA11yHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(pageA11yHtml).toContain('阅读顺序与无障碍检查');

    selService.setInspectorTab('comments');
    const commentsInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(commentsInspectorHtml).toContain('新建审阅批注线程');
    expect(commentsInspectorHtml).toContain('请核对封面组合标题视觉层次');
    expect(commentsInspectorHtml).toContain('已完成弧形艺术字与布尔形状合并');
    expect(commentsInspectorHtml).toContain('已解决');

    // 4. Encrypted PPTX export & import via UI operations
    const encryptedBytes = await exportPptxBytes(unit.save(), { password: 'UiSecretPassword' });
    expect(
      await commandService.executeCommand(ExportSlidesPptxOperation.id, {
        unitId: 'ssr-wave1e-deck',
        password: 'UiSecretPassword',
      })
    ).toBe(true);
    expect(
      await commandService.executeCommand(ImportSlidesPptxOperation.id, {
        unitId: 'ssr-wave1e-deck',
        bytes: encryptedBytes,
        password: 'UiSecretPassword',
      })
    ).toBe(true);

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
