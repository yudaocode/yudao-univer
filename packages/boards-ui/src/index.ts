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
export { BOARD_ICON_MAP } from './icons/board-icons';
export { default as enUS } from './locale/en-US';
export { default as zhCN } from './locale/zh-CN';
export {
  BOARD_INSPECTOR_COMPONENT_KEY,
  BOARD_INSPECTOR_SIDEBAR_ID,
  ExportBoardFileOperation,
  FitBoardToScreenOperation,
  type IExportBoardFileOperationParams,
  OpenBoardDocImportModalOperation,
  openBoardInspectorSidebar,
  OpenBoardMermaidModalOperation,
  OpenBoardVotingModalOperation,
  SetBoardToolOperation,
  StartBoardPresentationOperation,
  ToggleBoardInspectorOperation,
} from './operations/board-ui.operation';
export {
  UNIVER_BOARDS_UI_PLUGIN_NAME,
  UniverBoardsUIPlugin,
} from './plugin';
export { BoardsInfiniteCanvas } from './views/canvas/BoardsInfiniteCanvas';
export { BoardsStatusBar } from './views/footer/BoardsStatusBar';
export { BoardsInspectorPanel } from './views/inspector/BoardsInspectorPanel';
export { BoardsLeftSidebar, type BoardsLeftTab } from './views/left-sidebar/BoardsLeftSidebar';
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
  BoardsVotingModal,
  type IBoardsVotingModalProps,
} from './views/modals/BoardsVotingModal';

export const VERSION = '1.6.218';
