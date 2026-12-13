import { FEventName, type IEventBase } from '@univerjs/core/facade';
import type {
  FormulaShapeResultStatus,
  IPdfExportOptions,
  IPdfUnitData,
  ISilentPrintOptions,
} from '@yudaocode/univer-pdfs';
import type { FPdf } from './f-pdf';
import type { FPdfPageElement } from './f-pdf-elements';
import type { FPdfPage } from './f-pdf-page';

export interface IPdfLoadedEventParams extends IEventBase {
  pdf: FPdf;
  unitId: string;
}

export interface IPdfDisposedEventParams extends IEventBase {
  unitId: string;
}

export interface IPdfPageChangedEventParams extends IEventBase {
  pdf: FPdf;
  unitId: string;
  pageId: string | null;
  page: FPdfPage | null;
}

export interface IPdfElementSelectedEventParams extends IEventBase {
  pdf: FPdf;
  unitId: string;
  pageId: string | null;
  elementIds: string[];
  elements: FPdfPageElement[];
}

export interface IPdfFormFieldChangedEventParams extends IEventBase {
  pdf: FPdf;
  unitId: string;
  pageId: string;
  elementId: string;
  fieldName: string;
  value: unknown;
}

export interface IBeforePdfExportEventParams extends IEventBase {
  pdf?: FPdf;
  unitId: string;
  snapshot: IPdfUnitData;
  data?: Record<string, unknown>;
  options?: IPdfExportOptions;
}

export interface IPdfExportedEventParams extends IEventBase {
  pdf?: FPdf;
  unitId: string;
  bytes: Uint8Array;
  byteLength: number;
}

export interface IBeforePdfPrintEventParams extends IEventBase {
  pdf?: FPdf;
  unitId: string;
  snapshot: IPdfUnitData;
  mode?: 'browser' | 'silent';
  options?: ISilentPrintOptions | IPdfExportOptions;
}

export interface IFormulaShapeResultChangedEventParams extends IEventBase {
  unitId: string;
  subUnitId?: string;
  shapeId: string;
  formula?: string;
  status: FormulaShapeResultStatus;
  result?: unknown;
}

export interface IFPdfEventNameMixin {
  readonly PdfLoaded: 'PdfLoaded';
  readonly PdfDisposed: 'PdfDisposed';
  readonly PdfPageChanged: 'PdfPageChanged';
  readonly PdfElementSelected: 'PdfElementSelected';
  readonly PdfFormFieldChanged: 'PdfFormFieldChanged';
  readonly BeforePdfExport: 'BeforePdfExport';
  readonly PdfExported: 'PdfExported';
  readonly BeforePdfPrint: 'BeforePdfPrint';
  readonly FormulaShapeResultChanged: 'FormulaShapeResultChanged';
}

export class FEventNamePdfsMixin implements IFPdfEventNameMixin {
  get PdfLoaded(): 'PdfLoaded' {
    return 'PdfLoaded';
  }

  get PdfDisposed(): 'PdfDisposed' {
    return 'PdfDisposed';
  }

  get PdfPageChanged(): 'PdfPageChanged' {
    return 'PdfPageChanged';
  }

  get PdfElementSelected(): 'PdfElementSelected' {
    return 'PdfElementSelected';
  }

  get PdfFormFieldChanged(): 'PdfFormFieldChanged' {
    return 'PdfFormFieldChanged';
  }

  get BeforePdfExport(): 'BeforePdfExport' {
    return 'BeforePdfExport';
  }

  get PdfExported(): 'PdfExported' {
    return 'PdfExported';
  }

  get BeforePdfPrint(): 'BeforePdfPrint' {
    return 'BeforePdfPrint';
  }

  get FormulaShapeResultChanged(): 'FormulaShapeResultChanged' {
    return 'FormulaShapeResultChanged';
  }
}

FEventName.extend(FEventNamePdfsMixin);

// Ensure already-cached `FEventName.get()` singleton also exposes all PDF & shared event names immediately
const cachedEventNameSingleton = (FEventName as unknown as { _instance?: Record<string, unknown> })
  ._instance;
if (cachedEventNameSingleton) {
  cachedEventNameSingleton.PdfLoaded = 'PdfLoaded';
  cachedEventNameSingleton.PdfDisposed = 'PdfDisposed';
  cachedEventNameSingleton.PdfPageChanged = 'PdfPageChanged';
  cachedEventNameSingleton.PdfElementSelected = 'PdfElementSelected';
  cachedEventNameSingleton.PdfFormFieldChanged = 'PdfFormFieldChanged';
  cachedEventNameSingleton.BeforePdfExport = 'BeforePdfExport';
  cachedEventNameSingleton.PdfExported = 'PdfExported';
  cachedEventNameSingleton.BeforePdfPrint = 'BeforePdfPrint';
  cachedEventNameSingleton.FormulaShapeResultChanged = 'FormulaShapeResultChanged';
}

export interface IPdfEventParamConfig {
  PdfLoaded: IPdfLoadedEventParams;
  PdfDisposed: IPdfDisposedEventParams;
  PdfPageChanged: IPdfPageChangedEventParams;
  PdfElementSelected: IPdfElementSelectedEventParams;
  PdfFormFieldChanged: IPdfFormFieldChangedEventParams;
  BeforePdfExport: IBeforePdfExportEventParams;
  PdfExported: IPdfExportedEventParams;
  BeforePdfPrint: IBeforePdfPrintEventParams;
  FormulaShapeResultChanged: IFormulaShapeResultChangedEventParams;
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEventName extends IFPdfEventNameMixin {}
  interface IEventParamConfig extends IPdfEventParamConfig {}
}
