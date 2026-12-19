export {
  BoardsUIController,
  type IUniverBoardsUIConfig,
} from './controllers/boards-ui.controller';
export {
  BOARDS_RIBBON_GROUP,
  BOARDS_RIBBON_TAB,
  boardsMenuSchema,
  boardsRootMenuExtension,
} from './controllers/menu.schema';
export {
  BOARD_ICON_MAP,
  BoardBreakoutUsersIcon,
  BoardContainerIcon,
  BoardLatexIcon,
  BoardPrintIcon,
  BoardResourceStencilIcon,
} from './icons/board-icons';
export { default as enUS } from './locale/en-US';
export { default as zhCN } from './locale/zh-CN';
export {
  BOARD_INSPECTOR_COMPONENT_KEY,
  BOARD_INSPECTOR_SIDEBAR_ID,
  ExportBoardFileOperation,
  ExportBoardImageOperation,
  FitBoardToScreenOperation,
  type IExportBoardFileOperationParams,
  type IExportBoardImageOperationParams,
  InsertBoardContainerOperation,
  InsertBoardSwimlaneOperation,
  type IPrintBoardOperationParams,
  OpenBoardDocImportModalOperation,
  openBoardInspectorSidebar,
  OpenBoardMermaidModalOperation,
  OpenBoardPrintModalOperation,
  OpenBoardResourceModalOperation,
  OpenBoardVotingModalOperation,
  PrintBoardOperation,
  SetBoardToolOperation,
  StartBoardPresentationOperation,
  ToggleBoardInspectorOperation,
} from './operations/board-ui.operation';
export {
  UNIVER_BOARDS_UI_PLUGIN_NAME,
  UniverBoardsUIPlugin,
} from './plugin';
export {
  BoardInteractionMode,
  type IBoardElementFindResult,
  type IBoardRenderedLayoutInspectionOptions,
  type IBoardScreenshotOptions,
  type IBoardScreenshotResult,
  type IBoardSettings,
  type IBoardViewportPoint,
  UNIVER_BOARDS_LATEX_UI_PLUGIN_NAME,
  UniverBoardsLatexUIPlugin,
} from '@yudaocode/univer-boards';
export {
  BoardUIRuntimeRegistry,
  buildBoardElementNormalizedText,
  buildBoardSvgSceneWithRuntime,
  deleteBoardUIRuntime,
  findBoardElementsByNormalizedText,
  getOrCreateBoardUIRuntime,
  type IBoardUIMeasuredConnectorInfo,
  IBoardUIRuntimeRegistry,
  type IBoardUIRuntimeViewport,
  type IBoardUIUnitRuntimeEntry,
  measureBoardConnectorsWithRuntime,
  peekBoardUIRuntime,
} from './services/board-ui-runtime.service';
export { BoardsMainView } from './views/BoardsMainView';
export {
  BoardsInfiniteCanvas,
  BoardsInfiniteCanvas as BoardCanvasView,
  buildDropReparentElementUpdates,
  computeResizedSwimlaneContainer,
} from './views/canvas/BoardsInfiniteCanvas';
export { BoardsStatusBar } from './views/footer/BoardsStatusBar';
export {
  BoardsInspectorPanel,
  BoardsInspectorPanel as BoardInspectorPanel,
} from './views/inspector/BoardsInspectorPanel';
export {
  BoardsLeftSidebar,
  type BoardsLeftTab,
  type IBoardsLeftSidebarProps,
} from './views/left-sidebar/BoardsLeftSidebar';
export {
  BoardsDocImportModal,
  type IBoardsDocImportModalProps,
} from './views/modals/BoardsDocImportModal';
export {
  BoardsMermaidModal,
  type IBoardsMermaidModalProps,
} from './views/modals/BoardsMermaidModal';
export { BoardsModalsHost } from './views/modals/BoardsModalsHost';
export {
  BoardsPrintExportModal,
  type IBoardsPrintExportModalProps,
} from './views/modals/BoardsPrintExportModal';
export {
  BoardsResourceModal,
  type IBoardsResourceModalProps,
} from './views/modals/BoardsResourceModal';
export {
  BoardsVotingModal,
  type IBoardsVotingModalProps,
} from './views/modals/BoardsVotingModal';

export const VERSION = '1.6.304';
