import {
  captureBoardScreenshot,
  type IBoardScreenshotOptions,
  type IBoardScreenshotResult,
} from '@yudaocode/univer-boards';
import { FBoard } from '@yudaocode/univer-boards/facade';
import {
  buildBoardSvgSceneWithRuntime,
  IBoardUIRuntimeRegistry,
  peekBoardUIRuntime,
} from '@yudaocode/univer-boards-ui';

export interface IFBoardCaptureUIMixin {
  getScreenshot(options?: IBoardScreenshotOptions): Promise<IBoardScreenshotResult>;
}

export class FBoardCaptureUIMixin extends FBoard implements IFBoardCaptureUIMixin {
  override async getScreenshot(
    options?: IBoardScreenshotOptions
  ): Promise<IBoardScreenshotResult> {
    const unitId = this.getId();
    const snapshot = this.getModel().save();
    const runtime = this._injector.has(IBoardUIRuntimeRegistry)
      ? this._injector.get(IBoardUIRuntimeRegistry).get(unitId)
      : peekBoardUIRuntime(unitId);

    const liveSvgScene = runtime?.isMounted()
      ? this._injector.has(IBoardUIRuntimeRegistry)
        ? this._injector.get(IBoardUIRuntimeRegistry).buildRenderedSvgScene(unitId, snapshot)
        : buildBoardSvgSceneWithRuntime(unitId, snapshot)
      : undefined;

    return await captureBoardScreenshot(snapshot, options, liveSvgScene);
  }
}

FBoard.extend(FBoardCaptureUIMixin);

declare module '@yudaocode/univer-boards/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FBoard extends IFBoardCaptureUIMixin {}
}
