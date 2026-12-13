import '@yudaocode/univer-boards/facade';
import './f-board-ui';
import './f-board-layout';
import './f-board-capture';

export {
  BoardInteractionMode,
  type IBoardElementFindResult,
  type IBoardRenderedLayoutInspectionOptions,
  type IBoardScreenshotOptions,
  type IBoardScreenshotResult,
  type IBoardSettings,
  type IBoardViewportPoint,
} from '@yudaocode/univer-boards-ui';
export {
  FBoardCaptureUIMixin,
  type IFBoardCaptureUIMixin,
} from './f-board-capture';
export {
  FBoardLayoutUIMixin,
  type IFBoardLayoutUIMixin,
} from './f-board-layout';
export {
  FBoardsUIEnumMixin,
  FBoardUIMixin,
  type IFBoardsUIEnumMixin,
  type IFBoardUIMixin,
} from './f-board-ui';
