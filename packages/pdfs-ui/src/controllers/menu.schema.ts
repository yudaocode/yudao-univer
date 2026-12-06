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
  AddPdfElementCommand,
  AddPdfPageCommand,
  AlignSelectedPdfElementsCommand,
  DeleteSelectedPdfElementsCommand,
  DistributeSelectedPdfElementsCommand,
  DuplicateSelectedPdfElementsCommand,
  IPdfSelectionService,
  PdfElementType,
} from '@yudaocode/univer-pdfs';
import { combineLatest, map } from 'rxjs';
import {
  AdjustPdfZoomOperation,
  InsertPdfPresetElementOperation,
  OpenPdfCompareModalOperation,
  OpenPdfPreviewOperation,
  OpenPdfSplitModalOperation,
  PrintPdfOperation,
  SetPdfInteractionModeOperation,
  SwitchPdfDisplayUnitOperation,
  TogglePdfFindReplaceOperation,
  TogglePdfGridOperation,
  TogglePdfInspectorOperation,
  TogglePdfMarginsOperation,
  TogglePdfRulerOperation,
  TogglePdfSnapOperation,
  UploadBasePdfOperation,
} from '../operations/pdf-ui.operation';
import {
  IPdfsUIFeatureService,
  type IResolvedPdfIoModalConfig,
  type IResolvedPdfsUIFeatures,
  isPdfElementTypeAllowed,
} from '../services/pdfs-ui-feature.service';

export const PDF_RIBBON_ANNOTATE_TAB = 'ribbon.annotate';
export const PDF_RIBBON_ANNOTATE_GROUP = 'ribbon.annotate.tools';

export const pdfsRootMenuExtension: MenuSchemaType = {
  [MenuManagerPosition.RIBBON]: {
    [PDF_RIBBON_ANNOTATE_TAB]: {
      order: 2,
      title: 'pdfs.ribbon.annotateTab',
      [PDF_RIBBON_ANNOTATE_GROUP]: {
        order: 0,
        title: 'pdfs.ribbon.annotateTab',
      },
    },
  },
};

function createBtn(config: {
  id: string;
  commandId?: string;
  title: string;
  label?: string;
  tooltip?: string;
  icon: string;
  params?: Record<string, unknown>;
  requiresEditor?: boolean;
  elementTypeGate?: PdfElementType;
  hiddenWhen?: (
    features: IResolvedPdfsUIFeatures,
    editorEnabled: boolean,
    ioModal: IResolvedPdfIoModalConfig
  ) => boolean;
}): (accessor: IAccessor) => IMenuButtonItem {
  return (accessor: IAccessor) => {
    const featService = accessor.get(IPdfsUIFeatureService);
    const requiresEditor = config.requiresEditor ?? false;
    const needsHiddenObs = Boolean(requiresEditor || config.elementTypeGate || config.hiddenWhen);

    return {
      id: config.id,
      commandId: config.commandId ?? config.id,
      type: MenuItemType.BUTTON,
      title: config.title,
      label: config.label,
      tooltip: config.tooltip ?? config.title,
      icon: config.icon,
      params: config.params,
      hidden$: needsHiddenObs
        ? combineLatest([
            featService.features$,
            featService.editorEnabled$,
            featService.ioModal$,
          ]).pipe(
            map(([f, editorEnabled, ioModal]) => {
              if (requiresEditor && !editorEnabled) return true;
              if (config.elementTypeGate && !isPdfElementTypeAllowed(config.elementTypeGate, f)) {
                return true;
              }
              return config.hiddenWhen ? config.hiddenWhen(f, editorEnabled, ioModal) : false;
            })
          )
        : undefined,
    };
  };
}

// --- Interaction Mode Factories ---
export const SelectModeMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  return {
    id: 'pdfs-ui.menu.mode-select',
    commandId: SetPdfInteractionModeOperation.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.selectMode',
    tooltip: 'pdfs.ribbon.selectMode',
    icon: 'PdfSelectCursorIcon',
    params: { mode: 'select' },
    activated$: sel.interactionMode$.pipe(map((m) => m === 'select')),
  };
};

export const PanModeMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  return {
    id: 'pdfs-ui.menu.mode-pan',
    commandId: SetPdfInteractionModeOperation.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.panMode',
    tooltip: 'pdfs.ribbon.panMode',
    icon: 'PdfHandPanIcon',
    params: { mode: 'pan' },
    activated$: sel.interactionMode$.pipe(map((m) => m === 'pan')),
  };
};

export const InkModeMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  const featService = accessor.get(IPdfsUIFeatureService);
  return {
    id: 'pdfs-ui.menu.mode-ink',
    commandId: SetPdfInteractionModeOperation.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.inkMode',
    label: 'pdfs.ribbon.inkMode',
    tooltip: 'pdfs.ribbon.inkMode',
    icon: 'PdfPenInkIcon',
    params: { mode: 'ink' },
    activated$: sel.interactionMode$.pipe(map((m) => m === 'ink')),
    hidden$: combineLatest([featService.features$, featService.editorEnabled$]).pipe(
      map(([f, editorEnabled]) => !editorEnabled || !f.ink || !isPdfElementTypeAllowed(PdfElementType.INK, f))
    ),
  };
};

// --- Insert Group Factories ---
export const InsertPdfTextMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-text',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertText',
  label: 'pdfs.ribbon.insertText',
  icon: 'PdfTextIcon',
  params: { elementType: PdfElementType.TEXT },
  requiresEditor: true,
  elementTypeGate: PdfElementType.TEXT,
});

export const InsertPdfTextCompactMenuFactory = createBtn({
  id: 'pdfs-ui.menu.start-insert-text',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertText',
  icon: 'PdfTextIcon',
  params: { elementType: PdfElementType.TEXT },
  requiresEditor: true,
  elementTypeGate: PdfElementType.TEXT,
});

export const InsertPdfParagraphMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-paragraph',
  commandId: InsertPdfPresetElementOperation.id,
  title: 'pdfs.ribbon.insertParagraph',
  label: 'pdfs.ribbon.insertParagraph',
  icon: 'PdfParagraphIcon',
  params: { preset: 'paragraph' },
  requiresEditor: true,
  elementTypeGate: PdfElementType.TEXT,
});

export const InsertPdfListMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-list',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertList',
  label: 'pdfs.ribbon.insertList',
  icon: 'PdfListIcon',
  params: { elementType: PdfElementType.LIST },
  requiresEditor: true,
  elementTypeGate: PdfElementType.LIST,
});

export const InsertPdfDividerMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-divider',
  commandId: InsertPdfPresetElementOperation.id,
  title: 'pdfs.ribbon.insertDivider',
  label: 'pdfs.ribbon.insertDivider',
  icon: 'PdfDividerIcon',
  params: { preset: 'divider' },
  requiresEditor: true,
  elementTypeGate: PdfElementType.LINE,
});

export const InsertPdfImageMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-image',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertImage',
  icon: 'PdfImageIcon',
  params: { elementType: PdfElementType.IMAGE },
  requiresEditor: true,
  elementTypeGate: PdfElementType.IMAGE,
});

export const InsertPdfTableMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-table',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertTable',
  icon: 'PdfTableIcon',
  params: { elementType: PdfElementType.TABLE },
  requiresEditor: true,
  elementTypeGate: PdfElementType.TABLE,
  hiddenWhen: (f) => !f.dynamicTable,
});

export const InsertPdfQrCodeMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-qrcode',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertQrCode',
  icon: 'PdfQrCodeIcon',
  params: { elementType: PdfElementType.QRCODE },
  requiresEditor: true,
  elementTypeGate: PdfElementType.QRCODE,
  hiddenWhen: (f) => !f.qrcode,
});

export const InsertPdfBarcodeMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-barcode',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertBarcode',
  icon: 'PdfBarcodeIcon',
  params: { elementType: PdfElementType.BARCODE },
  requiresEditor: true,
  elementTypeGate: PdfElementType.BARCODE,
  hiddenWhen: (f) => !f.barcode,
});

export const InsertPdfShapeMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-shape',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertShape',
  icon: 'PdfShapeIcon',
  params: { elementType: PdfElementType.SHAPE },
  requiresEditor: true,
  elementTypeGate: PdfElementType.SHAPE,
});

export const InsertPdfStampMenuFactory = createBtn({
  id: 'pdfs-ui.menu.insert-stamp',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertStamp',
  icon: 'PdfStampIcon',
  params: { elementType: PdfElementType.STAMP },
  requiresEditor: true,
  elementTypeGate: PdfElementType.STAMP,
});

export const AddPdfPageMenuFactory = createBtn({
  id: 'pdfs-ui.menu.add-page',
  commandId: AddPdfPageCommand.id,
  title: 'pdfs.ribbon.addPage',
  label: 'pdfs.ribbon.addPage',
  icon: 'PdfAddPageIcon',
  requiresEditor: true,
});

// --- Annotation Tab Factories ---
export const InsertHighlightMenuFactory = createBtn({
  id: 'pdfs-ui.menu.annotate-highlight',
  commandId: InsertPdfPresetElementOperation.id,
  title: 'pdfs.ribbon.highlight',
  label: 'pdfs.ribbon.highlight',
  icon: 'PdfHighlightIcon',
  params: { preset: 'highlight' },
  requiresEditor: true,
  elementTypeGate: PdfElementType.ANNOTATION,
});

export const InsertUnderlineMarkMenuFactory = createBtn({
  id: 'pdfs-ui.menu.annotate-underline',
  commandId: InsertPdfPresetElementOperation.id,
  title: 'pdfs.ribbon.underlineMark',
  label: 'pdfs.ribbon.underlineMark',
  icon: 'PdfUnderlineMarkIcon',
  params: { preset: 'underline-mark' },
  requiresEditor: true,
  elementTypeGate: PdfElementType.ANNOTATION,
});

export const InsertStrikeMarkMenuFactory = createBtn({
  id: 'pdfs-ui.menu.annotate-strike',
  commandId: InsertPdfPresetElementOperation.id,
  title: 'pdfs.ribbon.strikeMark',
  label: 'pdfs.ribbon.strikeMark',
  icon: 'PdfStrikeMarkIcon',
  params: { preset: 'strike-mark' },
  requiresEditor: true,
  elementTypeGate: PdfElementType.ANNOTATION,
});

export const InsertAnnotateStampMenuFactory = createBtn({
  id: 'pdfs-ui.menu.annotate-stamp',
  commandId: AddPdfElementCommand.id,
  title: 'pdfs.ribbon.insertStamp',
  label: 'pdfs.ribbon.insertStamp',
  icon: 'PdfStampIcon',
  params: { elementType: PdfElementType.STAMP },
  requiresEditor: true,
  elementTypeGate: PdfElementType.STAMP,
});

// --- Start Group Factories ---
export const AlignLeftMenuFactory = createBtn({
  id: 'pdfs-ui.menu.align-left',
  commandId: AlignSelectedPdfElementsCommand.id,
  title: 'pdfs.ribbon.alignLeft',
  icon: 'PdfAlignLeftIcon',
  params: { mode: 'left' },
  requiresEditor: true,
});

export const AlignCenterMenuFactory = createBtn({
  id: 'pdfs-ui.menu.align-center',
  commandId: AlignSelectedPdfElementsCommand.id,
  title: 'pdfs.ribbon.alignCenter',
  icon: 'PdfAlignCenterIcon',
  params: { mode: 'center' },
  requiresEditor: true,
});

export const AlignRightMenuFactory = createBtn({
  id: 'pdfs-ui.menu.align-right',
  commandId: AlignSelectedPdfElementsCommand.id,
  title: 'pdfs.ribbon.alignRight',
  icon: 'PdfAlignRightIcon',
  params: { mode: 'right' },
  requiresEditor: true,
});

export const AlignMiddleMenuFactory = createBtn({
  id: 'pdfs-ui.menu.align-middle',
  commandId: AlignSelectedPdfElementsCommand.id,
  title: 'pdfs.ribbon.alignMiddle',
  icon: 'PdfAlignMiddleIcon',
  params: { mode: 'middle' },
  requiresEditor: true,
});

export const DistributeHMenuFactory = createBtn({
  id: 'pdfs-ui.menu.distribute-h',
  commandId: DistributeSelectedPdfElementsCommand.id,
  title: 'pdfs.ribbon.distributeH',
  icon: 'PdfDistributeHIcon',
  params: { direction: 'horizontal' },
  requiresEditor: true,
});

export const DuplicateElementMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  const featService = accessor.get(IPdfsUIFeatureService);
  return {
    id: DuplicateSelectedPdfElementsCommand.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.duplicate',
    tooltip: 'pdfs.ribbon.duplicate',
    icon: 'PdfDuplicateIcon',
    disabled$: sel.state$.pipe(map((s) => s.selectedElementIds.length === 0)),
    hidden$: featService.editorEnabled$.pipe(map((enabled) => !enabled)),
  };
};

export const DeleteElementMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  const featService = accessor.get(IPdfsUIFeatureService);
  return {
    id: DeleteSelectedPdfElementsCommand.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.delete',
    tooltip: 'pdfs.ribbon.delete',
    icon: 'PdfDeleteIcon',
    disabled$: sel.state$.pipe(map((s) => s.selectedElementIds.length === 0)),
    hidden$: featService.editorEnabled$.pipe(map((enabled) => !enabled)),
  };
};

export const UploadBasePdfMenuFactory = createBtn({
  id: UploadBasePdfOperation.id,
  title: 'pdfs.ribbon.importPdf',
  label: 'pdfs.ribbon.importPdf',
  icon: 'PdfUploadIcon',
  requiresEditor: true,
  hiddenWhen: (f, _editor, ioModal) => !f.basePdfOverlay || !ioModal.tabs.includes('import'),
});

export const OpenJsonExchangeMenuFactory = createBtn({
  id: 'pdfs-ui.menu.open-json',
  commandId: OpenPdfPreviewOperation.id,
  title: 'pdfs.ribbon.jsonExchange',
  label: 'pdfs.ribbon.jsonExchange',
  icon: 'PdfJsonIcon',
  params: { tab: 'json' },
  requiresEditor: true,
  hiddenWhen: (_f, _editor, ioModal) => !ioModal.tabs.includes('json'),
});

export const ToggleInspectorMenuFactory = createBtn({
  id: TogglePdfInspectorOperation.id,
  title: 'pdfs.ribbon.inspector',
  label: 'pdfs.ribbon.inspector',
  icon: 'PdfInspectorIcon',
  requiresEditor: true,
});

export const ToggleFindReplaceMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  const featService = accessor.get(IPdfsUIFeatureService);
  return {
    id: TogglePdfFindReplaceOperation.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.findReplace',
    label: 'pdfs.ribbon.findReplace',
    tooltip: 'pdfs.ribbon.findReplace',
    icon: 'PdfFindReplaceIcon',
    activated$: sel.findReplaceOpen$,
    hidden$: featService.features$.pipe(map((f) => !f.findReplace)),
  };
};

export const OpenPdfSplitModalMenuFactory = createBtn({
  id: OpenPdfSplitModalOperation.id,
  title: 'pdfs.ribbon.splitExtract',
  label: 'pdfs.ribbon.splitExtract',
  icon: 'PdfSplitExtractIcon',
});

export const OpenPdfCompareModalMenuFactory = createBtn({
  id: OpenPdfCompareModalOperation.id,
  title: 'pdfs.ribbon.comparePdf',
  label: 'pdfs.ribbon.comparePdf',
  icon: 'PdfCompareDiffIcon',
});

export const CropModeMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  const featService = accessor.get(IPdfsUIFeatureService);
  return {
    id: 'pdfs-ui.menu.mode-crop',
    commandId: SetPdfInteractionModeOperation.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.cropPage',
    label: 'pdfs.ribbon.cropPage',
    tooltip: 'pdfs.ribbon.cropPage',
    icon: 'PdfCropPageIcon',
    params: { mode: 'crop' },
    activated$: sel.interactionMode$.pipe(map((m) => m === 'crop')),
    hidden$: combineLatest([featService.features$, featService.editorEnabled$]).pipe(
      map(([f, editorEnabled]) => !editorEnabled || !f.cropBox)
    ),
  };
};

export const OpenPdfPreviewMenuFactory = createBtn({
  id: OpenPdfPreviewOperation.id,
  title: 'pdfs.ribbon.previewPdf',
  label: 'pdfs.ribbon.previewPdf',
  icon: 'PdfPreviewIcon',
});

export const PrintPdfMenuFactory = createBtn({
  id: PrintPdfOperation.id,
  title: 'pdfs.ribbon.printPdf',
  icon: 'PdfPreviewIcon',
  hiddenWhen: (f) => !f.print,
});

// --- View Group Factories ---
export const ToggleRulerMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  return {
    id: TogglePdfRulerOperation.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.toggleRuler',
    tooltip: 'pdfs.ribbon.toggleRuler',
    icon: 'PdfRulerIcon',
    activated$: sel.showRuler$,
  };
};

export const ToggleGridMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  return {
    id: TogglePdfGridOperation.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.toggleGrid',
    tooltip: 'pdfs.ribbon.toggleGrid',
    icon: 'PdfGridIcon',
    activated$: sel.showGrid$,
  };
};

export const ToggleMarginsMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  return {
    id: TogglePdfMarginsOperation.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.toggleMargins',
    tooltip: 'pdfs.ribbon.toggleMargins',
    icon: 'PdfMarginIcon',
    activated$: sel.showMargins$,
  };
};

export const ToggleSnapMenuFactory = (accessor: IAccessor): IMenuButtonItem => {
  const sel = accessor.get(IPdfSelectionService);
  return {
    id: TogglePdfSnapOperation.id,
    type: MenuItemType.BUTTON,
    title: 'pdfs.ribbon.toggleSnap',
    tooltip: 'pdfs.ribbon.toggleSnap',
    icon: 'PdfAlignCenterIcon',
    activated$: sel.snapEnabled$,
  };
};

export const SwitchUnitMenuFactory = createBtn({
  id: SwitchPdfDisplayUnitOperation.id,
  title: 'pdfs.ribbon.switchUnit',
  icon: 'PdfRulerIcon',
});

export const ZoomResetMenuFactory = createBtn({
  id: 'pdfs-ui.menu.zoom-reset',
  commandId: AdjustPdfZoomOperation.id,
  title: 'pdfs.ribbon.zoomReset',
  icon: 'PdfPreviewIcon',
  params: { zoom: 1 },
});

export const pdfsMenuSchema: MenuSchemaType = {
  [RibbonStartGroup.FORMAT]: {
    ['pdfs-ui.menu.mode-select']: { order: 0, menuItemFactory: SelectModeMenuFactory },
    ['pdfs-ui.menu.mode-pan']: { order: 0.5, menuItemFactory: PanModeMenuFactory },
    ['pdfs-ui.menu.start-insert-text']: { order: 1, menuItemFactory: InsertPdfTextCompactMenuFactory },
    ['pdfs-ui.menu.insert-table']: { order: 2, menuItemFactory: InsertPdfTableMenuFactory },
    ['pdfs-ui.menu.insert-qrcode']: { order: 3, menuItemFactory: InsertPdfQrCodeMenuFactory },
    ['pdfs-ui.menu.insert-barcode']: { order: 4, menuItemFactory: InsertPdfBarcodeMenuFactory },
    ['pdfs-ui.menu.insert-image']: { order: 5, menuItemFactory: InsertPdfImageMenuFactory },
    ['pdfs-ui.menu.insert-stamp']: { order: 6, menuItemFactory: InsertPdfStampMenuFactory },
  },
  [RibbonStartGroup.LAYOUT]: {
    ['pdfs-ui.menu.align-left']: { order: 1, menuItemFactory: AlignLeftMenuFactory },
    ['pdfs-ui.menu.align-center']: { order: 2, menuItemFactory: AlignCenterMenuFactory },
    ['pdfs-ui.menu.align-right']: { order: 3, menuItemFactory: AlignRightMenuFactory },
    ['pdfs-ui.menu.align-middle']: { order: 4, menuItemFactory: AlignMiddleMenuFactory },
    ['pdfs-ui.menu.distribute-h']: { order: 5, menuItemFactory: DistributeHMenuFactory },
    [DuplicateSelectedPdfElementsCommand.id]: { order: 6, menuItemFactory: DuplicateElementMenuFactory },
    [DeleteSelectedPdfElementsCommand.id]: { order: 7, menuItemFactory: DeleteElementMenuFactory },
  },
  [RibbonStartGroup.OTHERS]: {
    [UploadBasePdfOperation.id]: { order: 1, menuItemFactory: UploadBasePdfMenuFactory },
    ['pdfs-ui.menu.open-json']: { order: 2, menuItemFactory: OpenJsonExchangeMenuFactory },
    [TogglePdfInspectorOperation.id]: { order: 3, menuItemFactory: ToggleInspectorMenuFactory },
    [TogglePdfFindReplaceOperation.id]: { order: 3.5, menuItemFactory: ToggleFindReplaceMenuFactory },
    [OpenPdfSplitModalOperation.id]: { order: 3.8, menuItemFactory: OpenPdfSplitModalMenuFactory },
    [OpenPdfCompareModalOperation.id]: { order: 3.9, menuItemFactory: OpenPdfCompareModalMenuFactory },
    [OpenPdfPreviewOperation.id]: { order: 4, menuItemFactory: OpenPdfPreviewMenuFactory },
    [PrintPdfOperation.id]: { order: 5, menuItemFactory: PrintPdfMenuFactory },
  },
  [RibbonInsertGroup.EDIT]: {
    ['pdfs-ui.menu.insert-text']: { order: 1, menuItemFactory: InsertPdfTextMenuFactory },
    ['pdfs-ui.menu.insert-paragraph']: { order: 2, menuItemFactory: InsertPdfParagraphMenuFactory },
    ['pdfs-ui.menu.insert-list']: { order: 3, menuItemFactory: InsertPdfListMenuFactory },
    ['pdfs-ui.menu.insert-divider']: { order: 4, menuItemFactory: InsertPdfDividerMenuFactory },
    ['pdfs-ui.menu.add-page']: { order: 5, menuItemFactory: AddPdfPageMenuFactory },
  },
  [RibbonInsertGroup.MEDIA]: {
    ['pdfs-ui.menu.insert-image-2']: {
      order: 1,
      menuItemFactory: createBtn({
        id: 'pdfs-ui.menu.insert-image-2',
        commandId: AddPdfElementCommand.id,
        title: 'pdfs.ribbon.insertImage',
        icon: 'PdfImageIcon',
        params: { elementType: PdfElementType.IMAGE },
        requiresEditor: true,
        elementTypeGate: PdfElementType.IMAGE,
      }),
    },
    ['pdfs-ui.menu.insert-static-table']: {
      order: 1.5,
      menuItemFactory: createBtn({
        id: 'pdfs-ui.menu.insert-static-table',
        commandId: AddPdfElementCommand.id,
        title: 'pdfs.ribbon.insertStaticTable',
        icon: 'PdfTableIcon',
        params: {
          elementType: PdfElementType.TABLE,
          element: { bindingField: undefined, name: '表格' },
        },
        requiresEditor: true,
        elementTypeGate: PdfElementType.TABLE,
        hiddenWhen: (f) => f.dynamicTable,
      }),
    },
    ['pdfs-ui.menu.insert-table-2']: {
      order: 2,
      menuItemFactory: createBtn({
        id: 'pdfs-ui.menu.insert-table-2',
        commandId: AddPdfElementCommand.id,
        title: 'pdfs.ribbon.insertTable',
        icon: 'PdfTableIcon',
        params: { elementType: PdfElementType.TABLE },
        requiresEditor: true,
        elementTypeGate: PdfElementType.TABLE,
        hiddenWhen: (f) => !f.dynamicTable,
      }),
    },
    ['pdfs-ui.menu.insert-qrcode-2']: {
      order: 3,
      menuItemFactory: createBtn({
        id: 'pdfs-ui.menu.insert-qrcode-2',
        commandId: AddPdfElementCommand.id,
        title: 'pdfs.ribbon.insertQrCode',
        icon: 'PdfQrCodeIcon',
        params: { elementType: PdfElementType.QRCODE },
        requiresEditor: true,
        elementTypeGate: PdfElementType.QRCODE,
        hiddenWhen: (f) => !f.qrcode,
      }),
    },
    ['pdfs-ui.menu.insert-barcode-2']: {
      order: 4,
      menuItemFactory: createBtn({
        id: 'pdfs-ui.menu.insert-barcode-2',
        commandId: AddPdfElementCommand.id,
        title: 'pdfs.ribbon.insertBarcode',
        icon: 'PdfBarcodeIcon',
        params: { elementType: PdfElementType.BARCODE },
        requiresEditor: true,
        elementTypeGate: PdfElementType.BARCODE,
        hiddenWhen: (f) => !f.barcode,
      }),
    },
    ['pdfs-ui.menu.insert-shape']: { order: 5, menuItemFactory: InsertPdfShapeMenuFactory },
    ['pdfs-ui.menu.insert-stamp-2']: {
      order: 6,
      menuItemFactory: createBtn({
        id: 'pdfs-ui.menu.insert-stamp-2',
        commandId: AddPdfElementCommand.id,
        title: 'pdfs.ribbon.insertStamp',
        icon: 'PdfStampIcon',
        params: { elementType: PdfElementType.STAMP },
        requiresEditor: true,
        elementTypeGate: PdfElementType.STAMP,
      }),
    },
  },
  [PDF_RIBBON_ANNOTATE_GROUP]: {
    ['pdfs-ui.menu.annotate-highlight']: { order: 1, menuItemFactory: InsertHighlightMenuFactory },
    ['pdfs-ui.menu.annotate-underline']: { order: 2, menuItemFactory: InsertUnderlineMarkMenuFactory },
    ['pdfs-ui.menu.annotate-strike']: { order: 3, menuItemFactory: InsertStrikeMarkMenuFactory },
    ['pdfs-ui.menu.mode-ink']: { order: 4, menuItemFactory: InkModeMenuFactory },
    ['pdfs-ui.menu.annotate-stamp']: { order: 5, menuItemFactory: InsertAnnotateStampMenuFactory },
  },
  [RibbonViewGroup.DISPLAY]: {
    [TogglePdfRulerOperation.id]: { order: 1, menuItemFactory: ToggleRulerMenuFactory },
    [TogglePdfGridOperation.id]: { order: 2, menuItemFactory: ToggleGridMenuFactory },
    [TogglePdfMarginsOperation.id]: { order: 3, menuItemFactory: ToggleMarginsMenuFactory },
    [TogglePdfSnapOperation.id]: { order: 4, menuItemFactory: ToggleSnapMenuFactory },
    ['pdfs-ui.menu.mode-crop']: { order: 4.5, menuItemFactory: CropModeMenuFactory },
    [SwitchPdfDisplayUnitOperation.id]: { order: 5, menuItemFactory: SwitchUnitMenuFactory },
    ['pdfs-ui.menu.zoom-reset']: { order: 6, menuItemFactory: ZoomResetMenuFactory },
  },
};
