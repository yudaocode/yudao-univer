import { FEnum } from '@univerjs/core/facade';
import {
  PdfAnnotationType,
  PdfListKind,
  PdfListPresetId,
  PdfTableCellVerticalAlign,
  PdfTextAnchor,
} from '@yudao/univer-pdfs';

export interface IFEnumPdfsMixin {
  PdfAnnotationType: typeof PdfAnnotationType;
  PdfListKind: typeof PdfListKind;
  PdfListPresetId: typeof PdfListPresetId;
  PdfTextAnchor: typeof PdfTextAnchor;
  PdfTableCellVerticalAlign: typeof PdfTableCellVerticalAlign;
}

export class FEnumPdfsMixin {
  get PdfAnnotationType(): typeof PdfAnnotationType {
    return PdfAnnotationType;
  }

  get PdfListKind(): typeof PdfListKind {
    return PdfListKind;
  }

  get PdfListPresetId(): typeof PdfListPresetId {
    return PdfListPresetId;
  }

  get PdfTextAnchor(): typeof PdfTextAnchor {
    return PdfTextAnchor;
  }

  get PdfTableCellVerticalAlign(): typeof PdfTableCellVerticalAlign {
    return PdfTableCellVerticalAlign;
  }
}

FEnum.extend(FEnumPdfsMixin);

// Ensure already-cached `FEnum.get()` singleton also exposes the 5 PDF enums immediately
const cachedEnumSingleton = (FEnum as unknown as { _instance?: Record<string, unknown> })._instance;
if (cachedEnumSingleton) {
  cachedEnumSingleton.PdfAnnotationType = PdfAnnotationType;
  cachedEnumSingleton.PdfListKind = PdfListKind;
  cachedEnumSingleton.PdfListPresetId = PdfListPresetId;
  cachedEnumSingleton.PdfTextAnchor = PdfTextAnchor;
  cachedEnumSingleton.PdfTableCellVerticalAlign = PdfTableCellVerticalAlign;
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFEnumPdfsMixin {}
}
