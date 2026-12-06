export {
  type IUniverPdfsUIConfig,
  type IUniverPdfsUIEditorConfig,
  PdfsUIController,
} from './controllers/pdfs-ui.controller';
export {
  AdjustPdfZoomOperation,
  InsertPdfPresetElementOperation,
  type IOpenPdfCompareModalOperationParams,
  type IOpenPdfPreviewOperationParams,
  type IOpenPdfSplitModalOperationParams,
  type IPrintPdfOperationParams,
  type ISelectActivePdfPageOperationParams,
  type ITogglePdfFindReplaceOperationParams,
  type IUploadBasePdfOperationParams,
  openPdfInspectorSidebar,
  OpenPdfCompareModalOperation,
  OpenPdfPreviewOperation,
  OpenPdfSplitModalOperation,
  PDF_INSPECTOR_COMPONENT_KEY,
  PDF_INSPECTOR_SIDEBAR_ID,
  type PdfModalTabMode,
  PrintPdfOperation,
  readBrowserFileAsOverlayOutcome,
  SavePdfToHostOperation,
  SelectActivePdfPageOperation,
  SetPdfInkColorOperation,
  SetPdfInteractionModeOperation,
  SwitchPdfDisplayUnitOperation,
  TogglePdfCalibrationGridOperation,
  TogglePdfFindReplaceOperation,
  TogglePdfGridOperation,
  TogglePdfInspectorOperation,
  TogglePdfMarginsOperation,
  TogglePdfRulerOperation,
  TogglePdfSnapOperation,
  UpdatePdfUIFeaturesOperation,
  UploadBasePdfOperation,
} from './operations/pdf-ui.operation';
export { UNIVER_PDFS_UI_PLUGIN_NAME, UniverPdfsUIPlugin } from './plugin';
export {
  ALL_PDF_IO_MODAL_TABS,
  clampPdfModalTab,
  type IPdfIoModalConfig,
  IPdfsUIFeatureService,
  type IReportWidgetsConfig,
  type IResolvedPdfIoModalConfig,
  type IResolvedPdfsUIFeatures,
  isPdfElementTypeAllowed,
  isPdfShapeTypeAllowed,
  type IUniverPdfsUIFeatures,
  PdfsUIFeatureService,
  type PdfShapeKind,
  resolvePdfIoModalConfig,
  resolvePdfsUIFeatures,
} from './services/pdfs-ui-feature.service';
export {
  clearPdfDocumentCache,
  computePdfDocumentCacheKey,
  configurePdfjsAssets,
  getPdfjsAssetsConfig,
  inspectSourcePdfPages,
  renderSourcePdfPageToCanvas,
} from './views/canvas/pdf-bg-renderer';
export { default as PdfsUIEnUS } from './locale/en-US';
export { default as PdfsUIZhCN, type IPdfsUILocale } from './locale/zh-CN';
export { PdfCanvasView } from './views/canvas/PdfCanvasView';
export {
  collectPdfFindMatches,
  type IPdfFindMatchItem,
  type IPdfFindReplaceBarProps,
  PdfFindReplaceBar,
} from './views/canvas/PdfFindReplaceBar';
export { PdfStatusBar } from './views/footer/PdfStatusBar';
export { PdfInspectorPanel, PdfInspectorPanel as PdfInspectorSidebar } from './views/inspector/PdfInspectorPanel';
export {
  appendChildBookmarkToTree,
  countBookmarkTreeItems,
  deleteBookmarkFromTree,
  type IPdfLeftSidebarProps,
  patchBookmarkInTree,
  PdfLeftSidebar,
  type PdfLeftSidebarTab,
  reorderBookmarkInTree,
} from './views/left-sidebar/PdfLeftSidebar';
export {
  applyStagedPdfImportToUnit,
  executeGuardedStagedImport,
  type IPdfModalIoErrorState,
  type IPdfUnifiedIoSectionProps,
  type IStagedImportSeqRef,
  PdfPreviewModal,
  PdfUnifiedIoSection,
  resolveInitialModalIoTarget,
} from './views/preview/PdfPreviewModal';
export {
  computePdfSplitPlanPreview,
  type IPdfSplitExtractModalProps,
  type IPdfSplitPlanPreview,
  type IPdfSplitPreviewItem,
  PdfSplitExtractModal,
  type PdfSplitModalMode,
} from './views/preview/PdfSplitExtractModal';
export {
  buildUnifiedDiffRows,
  filterPdfComparisonDiffRows,
  type IPdfCompareModalProps,
  type IPdfCompareSummaryCounts,
  type IPdfUnifiedDiffRow,
  jumpPdfDiffItemToCanvas,
  parseUploadedCompareSource,
  type PdfCompareFilterTab,
  PdfCompareModal,
  summarizePdfComparisonResult,
} from './views/preview/PdfCompareModal';
