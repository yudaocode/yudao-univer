import { createDefaultPdfUnitData, type IPdfUnitData } from '@yudaocode/univer-pdfs';
import {
  browserPdfIo,
  BrowserPdfRuntimeError,
  createStrictPdfCanvasViewer,
  type IMountStrictPdfViewOptions,
  mountStrictPdfView,
} from './pdf-strict-viewer';
import { BROWSER_RUNTIME_VERSION, UNIVER_BASE_VERSION } from './shared-hooks';
import './pdf-strict-viewer.css';

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 1,
  entry: 'pdf',
});

export {
  browserPdfIo as io,
  BrowserPdfRuntimeError,
  createStrictPdfCanvasViewer,
};

export function createEmptySnapshot(overrides?: Partial<IPdfUnitData>): IPdfUnitData {
  return {
    ...createDefaultPdfUnitData({ id: overrides?.id || 'pdf-1', name: overrides?.name ?? '' }),
    ...(overrides ?? {}),
  };
}

export interface IBrowserPdfViewOptions extends IMountStrictPdfViewOptions {
  mode?: 'view';
}

export async function mountPdf(
  container: HTMLElement,
  options: IBrowserPdfViewOptions = {}
) {
  if (!(container instanceof HTMLElement)) {
    throw new BrowserPdfRuntimeError('INVALID_INPUT', 'mountPdf 需要传入有效的 HTMLElement 容器');
  }
  const mode = options.mode ?? 'view';
  if (mode !== 'view') {
    throw new BrowserPdfRuntimeError(
      'MODE_NOT_IN_ENTRY',
      `pdf 只读入口仅支持 mode="view"，当前传入 "${mode}"；设计器请加载 pdf-workbench 入口`
    );
  }
  return mountStrictPdfView(container, options);
}
