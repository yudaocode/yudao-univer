import type { IAccessor } from '@univerjs/core';
import {
  type IMenuButtonItem,
  MenuItemType,
  MenuManagerPosition,
  type MenuSchemaType,
  RibbonInsertGroup,
  RibbonStartGroup,
  RibbonViewGroup,
} from '@univerjs/ui';
import {
  AddSlideElementCommand,
  AddSlidePageCommand,
  AlignSlideElementsCommand,
  DeleteSlideElementsCommand,
  DuplicateSlidePageCommand,
  ISlideSelectionService,
  MergeSlideShapesCommand,
} from '@yudaocode/univer-slides';
import { map } from 'rxjs';
import {
  AdjustSlidesZoomOperation,
  ExportSlidesPdfOperation,
  ExportSlidesPptxOperation,
  ImportSlidesPptxOperation,
  StartSlideShowOperation,
  ToggleSlidesFindReplaceOperation,
  ToggleSlidesGridOperation,
  ToggleSlidesInspectorOperation,
  ToggleSlidesSnapOperation,
  ToggleSlidesSpeakerNotesOperation,
} from '../operations/slides-ui.operation';

export const SLIDES_RIBBON_SLIDESHOW_TAB = 'ribbon.slideshow';
export const SLIDES_RIBBON_SLIDESHOW_GROUP = 'ribbon.slideshow.play';
export const SLIDE_SHAPE_FORMAT_RIBBON_TAB = 'ribbon.shapeFormat';
export const SLIDE_SHAPE_FORMAT_RIBBON_GROUP_ADVANCED = 'ribbon.shapeFormat.advanced';
export const SLIDE_CHART_FORMAT_RIBBON_TAB = 'ribbon.chartFormat';
export const SLIDE_CHART_FORMAT_RIBBON_GROUP = 'ribbon.chartFormat.design';
export const SLIDE_MENU_INSERT_TEXT_ID = 'slide.menu.insert.text';
export const SLIDE_MENU_INSERT_SHAPE_ID = 'slide.menu.insert.shape';

export const slidesRootMenuExtension: MenuSchemaType = {
  [MenuManagerPosition.RIBBON]: {
    [SLIDES_RIBBON_SLIDESHOW_TAB]: {
      order: 3,
      title: 'slides.ribbon.slideShowTab',
      [SLIDES_RIBBON_SLIDESHOW_GROUP]: {
        order: 0,
        title: 'slides.ribbon.slideShowTab',
      },
    },
    [SLIDE_SHAPE_FORMAT_RIBBON_TAB]: {
      order: 4,
      title: 'slides.ribbon.insertShape',
      [SLIDE_SHAPE_FORMAT_RIBBON_GROUP_ADVANCED]: {
        order: 0,
        title: 'slides.ribbon.insertShape',
      },
    },
    [SLIDE_CHART_FORMAT_RIBBON_TAB]: {
      order: 5,
      title: 'slides.ribbon.insertChart',
      [SLIDE_CHART_FORMAT_RIBBON_GROUP]: {
        order: 0,
        title: 'slides.ribbon.insertChart',
      },
    },
  },
};

function makeBtn(cfg: {
  id: string;
  commandId?: string;
  title: string;
  label?: string;
  icon: string;
  params?: Record<string, unknown>;
}): () => IMenuButtonItem {
  return () => ({
    id: cfg.id,
    commandId: cfg.commandId ?? cfg.id,
    type: MenuItemType.BUTTON,
    title: cfg.title,
    label: cfg.label,
    tooltip: cfg.title,
    icon: cfg.icon,
    params: cfg.params,
  });
}

export const NewSlideMenuFactory = makeBtn({
  id: 'slides-ui.menu.new-slide',
  commandId: AddSlidePageCommand.id,
  title: 'slides.ribbon.newSlide',
  label: 'slides.ribbon.newSlide',
  icon: 'SlideNewPageIcon',
});

export const DuplicateSlideMenuFactory = makeBtn({
  id: 'slides-ui.menu.duplicate-slide',
  commandId: DuplicateSlidePageCommand.id,
  title: 'slides.ribbon.duplicateSlide',
  icon: 'SlideDuplicateIcon',
});

export const InsertSlideTextMenuFactory = makeBtn({
  id: 'slides-ui.menu.insert-text',
  commandId: AddSlideElementCommand.id,
  title: 'slides.ribbon.insertText',
  label: 'slides.ribbon.insertText',
  icon: 'SlideTextIcon',
  params: { elementType: 'text' },
});

export const InsertSlideShapeMenuFactory = makeBtn({
  id: 'slides-ui.menu.insert-shape',
  commandId: AddSlideElementCommand.id,
  title: 'slides.ribbon.insertShape',
  label: 'slides.ribbon.insertShape',
  icon: 'SlideShapeIcon',
  params: { elementType: 'shape' },
});

export const InsertSlideConnectorMenuFactory = makeBtn({
  id: 'slides-ui.menu.insert-connector',
  commandId: AddSlideElementCommand.id,
  title: 'slides.ribbon.insertConnector',
  icon: 'SlideConnectorIcon',
  params: { elementType: 'connector' },
});

export const InsertSlideTableMenuFactory = makeBtn({
  id: 'slides-ui.menu.insert-table',
  commandId: AddSlideElementCommand.id,
  title: 'slides.ribbon.insertTable',
  label: 'slides.ribbon.insertTable',
  icon: 'SlideTableIcon',
  params: { elementType: 'table' },
});

export const InsertSlideChartMenuFactory = makeBtn({
  id: 'slides-ui.menu.insert-chart',
  commandId: AddSlideElementCommand.id,
  title: 'slides.ribbon.insertChart',
  label: 'slides.ribbon.insertChart',
  icon: 'SlideChartIcon',
  params: { elementType: 'chart' },
});

export const InsertSlideSmartArtMenuFactory = makeBtn({
  id: 'slides-ui.menu.insert-smartart',
  commandId: AddSlideElementCommand.id,
  title: 'slides.ribbon.insertSmartArt',
  label: 'slides.ribbon.insertSmartArt',
  icon: 'SlideSmartArtIcon',
  params: { elementType: 'smartArt' },
});

export const InsertSlideImageMenuFactory = makeBtn({
  id: 'slides-ui.menu.insert-image',
  commandId: AddSlideElementCommand.id,
  title: 'slides.ribbon.insertImage',
  icon: 'SlideImageIcon',
  params: { elementType: 'image' },
});

export const AlignSlideLeftMenuFactory = makeBtn({
  id: 'slides-ui.menu.align-left',
  commandId: AlignSlideElementsCommand.id,
  title: 'slides.ribbon.alignLeft',
  icon: 'SlideAlignLeftIcon',
  params: { mode: 'left' },
});

export const AlignSlideCenterMenuFactory = makeBtn({
  id: 'slides-ui.menu.align-center',
  commandId: AlignSlideElementsCommand.id,
  title: 'slides.ribbon.alignCenter',
  icon: 'SlideAlignCenterIcon',
  params: { mode: 'center' },
});

export const AlignSlideRightMenuFactory = makeBtn({
  id: 'slides-ui.menu.align-right',
  commandId: AlignSlideElementsCommand.id,
  title: 'slides.ribbon.alignRight',
  icon: 'SlideAlignRightIcon',
  params: { mode: 'right' },
});

export const DeleteSlideElementMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(ISlideSelectionService);
  return {
    id: DeleteSlideElementsCommand.id,
    type: MenuItemType.BUTTON,
    title: 'slides.ribbon.deleteElement',
    tooltip: 'slides.ribbon.deleteElement',
    icon: 'SlideDeleteIcon',
    disabled$: sel.state$.pipe(map((s) => s.selectedElementIds.length === 0)),
  };
};

export const ImportPptxMenuFactory = makeBtn({
  id: ImportSlidesPptxOperation.id,
  title: 'slides.ribbon.importPptx',
  label: 'slides.ribbon.importPptx',
  icon: 'SlideImportIcon',
});

export const ExportPptxMenuFactory = makeBtn({
  id: ExportSlidesPptxOperation.id,
  title: 'slides.ribbon.exportPptx',
  label: 'slides.ribbon.exportPptx',
  icon: 'SlideExportIcon',
});

export const ExportPdfMenuFactory = makeBtn({
  id: ExportSlidesPdfOperation.id,
  title: 'slides.ribbon.exportPdf',
  label: 'slides.ribbon.exportPdf',
  icon: 'SlidePdfIcon',
});

export const ToggleSlidesInspectorMenuFactory = makeBtn({
  id: ToggleSlidesInspectorOperation.id,
  title: 'slides.ribbon.inspector',
  label: 'slides.ribbon.inspector',
  icon: 'SlideInspectorIcon',
});

export const ToggleSlidesFindMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(ISlideSelectionService);
  return {
    id: ToggleSlidesFindReplaceOperation.id,
    type: MenuItemType.BUTTON,
    title: 'slides.ribbon.findReplace',
    label: 'slides.ribbon.findReplace',
    tooltip: 'slides.ribbon.findReplace',
    icon: 'SlideFindIcon',
    activated$: sel.state$.pipe(map((s) => s.findReplaceOpen)),
  };
};

export const PlayFromStartMenuFactory = makeBtn({
  id: 'slides-ui.menu.play-start',
  commandId: StartSlideShowOperation.id,
  title: 'slides.ribbon.playFromStart',
  label: 'slides.ribbon.playFromStart',
  icon: 'SlidePlayIcon',
  params: { mode: 'fullscreen', fromStart: true },
});

export const PlayCurrentMenuFactory = makeBtn({
  id: 'slides-ui.menu.play-current',
  commandId: StartSlideShowOperation.id,
  title: 'slides.ribbon.playCurrent',
  label: 'slides.ribbon.playCurrent',
  icon: 'SlidePlayIcon',
  params: { mode: 'fullscreen', fromStart: false },
});

export const PresenterViewMenuFactory = makeBtn({
  id: 'slides-ui.menu.presenter-view',
  commandId: StartSlideShowOperation.id,
  title: 'slides.ribbon.presenterView',
  label: 'slides.ribbon.presenterView',
  icon: 'SlidePresenterIcon',
  params: { mode: 'presenter', fromStart: false },
});

export const ToggleGridMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(ISlideSelectionService);
  return {
    id: ToggleSlidesGridOperation.id,
    type: MenuItemType.BUTTON,
    title: 'slides.ribbon.toggleGrid',
    tooltip: 'slides.ribbon.toggleGrid',
    icon: 'SlideGridIcon',
    activated$: sel.state$.pipe(map((s) => s.showGrid)),
  };
};

export const ToggleSnapMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(ISlideSelectionService);
  return {
    id: ToggleSlidesSnapOperation.id,
    type: MenuItemType.BUTTON,
    title: 'slides.ribbon.toggleSnap',
    tooltip: 'slides.ribbon.toggleSnap',
    icon: 'SlideAlignCenterIcon',
    activated$: sel.state$.pipe(map((s) => s.snapEnabled)),
  };
};

export const ToggleNotesMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(ISlideSelectionService);
  return {
    id: ToggleSlidesSpeakerNotesOperation.id,
    type: MenuItemType.BUTTON,
    title: 'slides.ribbon.toggleNotes',
    tooltip: 'slides.ribbon.toggleNotes',
    icon: 'SlideNotesIcon',
    activated$: sel.state$.pipe(map((s) => s.showSpeakerNotes)),
  };
};

export const ZoomResetSlidesMenuFactory = makeBtn({
  id: 'slides-ui.menu.zoom-reset',
  commandId: AdjustSlidesZoomOperation.id,
  title: 'slides.ribbon.zoomReset',
  icon: 'SlidePlayIcon',
  params: { zoom: 0.85 },
});

export const MergeShapesUnionMenuFactory = makeBtn({
  id: 'slides-ui.menu.merge-shapes-union',
  commandId: MergeSlideShapesCommand.id,
  title: 'slides.ribbon.mergeUnion',
  label: 'slides.ribbon.mergeUnion',
  icon: 'SlideShapeIcon',
  params: { mode: 'union' },
});

export const MergeShapesCombineMenuFactory = makeBtn({
  id: 'slides-ui.menu.merge-shapes-combine',
  commandId: MergeSlideShapesCommand.id,
  title: 'slides.ribbon.mergeCombine',
  label: 'slides.ribbon.mergeCombine',
  icon: 'SlideShapeIcon',
  params: { mode: 'combine' },
});

export const MergeShapesIntersectMenuFactory = makeBtn({
  id: 'slides-ui.menu.merge-shapes-intersect',
  commandId: MergeSlideShapesCommand.id,
  title: 'slides.ribbon.mergeIntersect',
  label: 'slides.ribbon.mergeIntersect',
  icon: 'SlideShapeIcon',
  params: { mode: 'intersect' },
});

export const MergeShapesSubtractMenuFactory = makeBtn({
  id: 'slides-ui.menu.merge-shapes-subtract',
  commandId: MergeSlideShapesCommand.id,
  title: 'slides.ribbon.mergeSubtract',
  label: 'slides.ribbon.mergeSubtract',
  icon: 'SlideShapeIcon',
  params: { mode: 'subtract' },
});

export const MergeShapesFragmentMenuFactory = makeBtn({
  id: 'slides-ui.menu.merge-shapes-fragment',
  commandId: MergeSlideShapesCommand.id,
  title: 'slides.ribbon.mergeFragment',
  label: 'slides.ribbon.mergeFragment',
  icon: 'SlideShapeIcon',
  params: { mode: 'fragment' },
});

export const slidesMenuSchema: MenuSchemaType = {
  [RibbonStartGroup.FORMAT]: {
    ['slides-ui.menu.new-slide']: { order: 0, menuItemFactory: NewSlideMenuFactory },
    ['slides-ui.menu.duplicate-slide']: { order: 1, menuItemFactory: DuplicateSlideMenuFactory },
    ['slides-ui.menu.insert-text']: { order: 2, menuItemFactory: InsertSlideTextMenuFactory },
    ['slides-ui.menu.insert-shape']: { order: 3, menuItemFactory: InsertSlideShapeMenuFactory },
    ['slides-ui.menu.insert-chart']: { order: 4, menuItemFactory: InsertSlideChartMenuFactory },
    ['slides-ui.menu.insert-smartart']: { order: 5, menuItemFactory: InsertSlideSmartArtMenuFactory },
  },
  [RibbonStartGroup.LAYOUT]: {
    ['slides-ui.menu.align-left']: { order: 1, menuItemFactory: AlignSlideLeftMenuFactory },
    ['slides-ui.menu.align-center']: { order: 2, menuItemFactory: AlignSlideCenterMenuFactory },
    ['slides-ui.menu.align-right']: { order: 3, menuItemFactory: AlignSlideRightMenuFactory },
    [DeleteSlideElementsCommand.id]: { order: 4, menuItemFactory: DeleteSlideElementMenuFactory },
  },
  [RibbonStartGroup.OTHERS]: {
    [ImportSlidesPptxOperation.id]: { order: 1, menuItemFactory: ImportPptxMenuFactory },
    [ExportSlidesPptxOperation.id]: { order: 2, menuItemFactory: ExportPptxMenuFactory },
    [ExportSlidesPdfOperation.id]: { order: 3, menuItemFactory: ExportPdfMenuFactory },
    [ToggleSlidesFindReplaceOperation.id]: { order: 4, menuItemFactory: ToggleSlidesFindMenuFactory },
    [ToggleSlidesInspectorOperation.id]: { order: 5, menuItemFactory: ToggleSlidesInspectorMenuFactory },
  },
  [RibbonInsertGroup.EDIT]: {
    ['slides-ui.menu.insert-text-2']: {
      order: 1,
      menuItemFactory: makeBtn({
        id: 'slides-ui.menu.insert-text-2',
        commandId: AddSlideElementCommand.id,
        title: 'slides.ribbon.insertText',
        label: 'slides.ribbon.insertText',
        icon: 'SlideTextIcon',
        params: { elementType: 'text' },
      }),
    },
    [SLIDE_MENU_INSERT_TEXT_ID]: {
      order: 1.1,
      menuItemFactory: makeBtn({
        id: SLIDE_MENU_INSERT_TEXT_ID,
        commandId: AddSlideElementCommand.id,
        title: 'slides.ribbon.insertText',
        label: 'slides.ribbon.insertText',
        icon: 'SlideTextIcon',
        params: { elementType: 'text' },
      }),
    },
    [SLIDE_MENU_INSERT_SHAPE_ID]: {
      order: 1.2,
      menuItemFactory: makeBtn({
        id: SLIDE_MENU_INSERT_SHAPE_ID,
        commandId: AddSlideElementCommand.id,
        title: 'slides.ribbon.insertShape',
        label: 'slides.ribbon.insertShape',
        icon: 'SlideShapeIcon',
        params: { elementType: 'shape' },
      }),
    },
    ['slides-ui.menu.insert-table']: { order: 2, menuItemFactory: InsertSlideTableMenuFactory },
    ['slides-ui.menu.insert-connector']: { order: 3, menuItemFactory: InsertSlideConnectorMenuFactory },
  },
  [RibbonInsertGroup.MEDIA]: {
    ['slides-ui.menu.insert-image']: { order: 1, menuItemFactory: InsertSlideImageMenuFactory },
  },
  [SLIDES_RIBBON_SLIDESHOW_GROUP]: {
    ['slides-ui.menu.play-start']: { order: 1, menuItemFactory: PlayFromStartMenuFactory },
    ['slides-ui.menu.play-current']: { order: 2, menuItemFactory: PlayCurrentMenuFactory },
    ['slides-ui.menu.presenter-view']: { order: 3, menuItemFactory: PresenterViewMenuFactory },
  },
  [SLIDE_SHAPE_FORMAT_RIBBON_GROUP_ADVANCED]: {
    ['slides-ui.menu.merge-shapes-union']: { order: 1, menuItemFactory: MergeShapesUnionMenuFactory },
    ['slides-ui.menu.merge-shapes-combine']: { order: 2, menuItemFactory: MergeShapesCombineMenuFactory },
    ['slides-ui.menu.merge-shapes-intersect']: { order: 3, menuItemFactory: MergeShapesIntersectMenuFactory },
    ['slides-ui.menu.merge-shapes-subtract']: { order: 4, menuItemFactory: MergeShapesSubtractMenuFactory },
    ['slides-ui.menu.merge-shapes-fragment']: { order: 5, menuItemFactory: MergeShapesFragmentMenuFactory },
  },
  [RibbonViewGroup.DISPLAY]: {
    [ToggleSlidesGridOperation.id]: { order: 1, menuItemFactory: ToggleGridMenuFactory },
    [ToggleSlidesSnapOperation.id]: { order: 2, menuItemFactory: ToggleSnapMenuFactory },
    [ToggleSlidesSpeakerNotesOperation.id]: { order: 3, menuItemFactory: ToggleNotesMenuFactory },
    ['slides-ui.menu.zoom-reset']: { order: 4, menuItemFactory: ZoomResetSlidesMenuFactory },
  },
};
