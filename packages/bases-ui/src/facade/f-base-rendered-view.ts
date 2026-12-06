import { FBase as FCoreBase } from '@univerjs/core/facade';
import type { BaseViewType } from '@yudaocode/univer-bases';
import type {
  BaseHitTestResult,
  IBaseUIStateService,
  IBaseViewport,
} from '../services/base-ui-state.service';

export class FBaseRenderedView extends FCoreBase {
  constructor(
    private readonly _viewId: string,
    private readonly _viewType: BaseViewType,
    private readonly _uiStateService?: IBaseUIStateService,
    private readonly _hitTestDelegate?: (x: number, y: number) => BaseHitTestResult | null
  ) {
    super();
  }

  getViewId(): string {
    return this._viewId;
  }

  getViewType(): BaseViewType {
    return this._viewType;
  }

  getViewport(): IBaseViewport {
    return {
      x: 0,
      y: 0,
      width: 0,
      height: 0,
    };
  }

  hitTest(x: number, y: number): BaseHitTestResult | null {
    if (x < 0 || y < 0 || !Number.isFinite(x) || !Number.isFinite(y)) {
      return null;
    }
    if (this._hitTestDelegate) {
      return this._hitTestDelegate(x, y);
    }
    return null;
  }

  refresh(): void {
    this._uiStateService?.triggerRefresh();
  }
}
