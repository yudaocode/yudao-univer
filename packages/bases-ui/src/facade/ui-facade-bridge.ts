import type { Injector } from '@univerjs/core';
import {
  BASE_INSPECTOR_SIDEBAR_ID,
  BaseUIStateService,
  IBaseUIStateService,
  openBaseInspectorSidebar,
} from '@yudaocode/univer-bases-ui';

export { BASE_INSPECTOR_SIDEBAR_ID, openBaseInspectorSidebar };

export function renderOrEnsureUIStateService(injector: Injector): IBaseUIStateService {
  if (!injector.has(IBaseUIStateService)) {
    injector.add([IBaseUIStateService, { useClass: BaseUIStateService }]);
  }
  return injector.get(IBaseUIStateService);
}
