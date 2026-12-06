import { HorizontalAlign, ImageSourceType } from '@univerjs/core';
import { FEnum } from '@univerjs/core/facade';
import {
  PdfAnnotationType,
  PdfElementType,
  PdfImageSourceType,
  PdfListKind,
  PdfListPresetId,
  PdfObjectType,
  PdfTableBorderStyle,
  PdfTableCellVerticalAlign,
  PdfTextAnchor,
} from '@yudaocode/univer-pdfs';

export interface IFEnumPdfsMixin {
  HorizontalAlign: typeof HorizontalAlign;
  ImageSourceType: typeof ImageSourceType;
  PdfObjectType: typeof PdfObjectType;
  PdfElementType: typeof PdfElementType;
  PdfAnnotationType: typeof PdfAnnotationType;
  PdfListKind: typeof PdfListKind;
  PdfListPresetId: typeof PdfListPresetId;
  PdfTextAnchor: typeof PdfTextAnchor;
  PdfTableCellVerticalAlign: typeof PdfTableCellVerticalAlign;
  PdfTableBorderStyle: typeof PdfTableBorderStyle;
  PdfImageSourceType: typeof PdfImageSourceType;
}

export class FEnumPdfsMixin {
  get PdfObjectType(): typeof PdfObjectType {
    return PdfObjectType;
  }

  get PdfElementType(): typeof PdfElementType {
    return PdfElementType;
  }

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

  get PdfTableBorderStyle(): typeof PdfTableBorderStyle {
    return PdfTableBorderStyle;
  }

  get PdfImageSourceType(): typeof PdfImageSourceType {
    return PdfImageSourceType;
  }
}

FEnum.extend(FEnumPdfsMixin);

// Ensure already-cached `FEnum.get()` singleton also exposes all PDF enums immediately
const cachedEnumSingleton = (FEnum as unknown as { _instance?: Record<string, unknown> })._instance;
if (cachedEnumSingleton) {
  cachedEnumSingleton.PdfObjectType = PdfObjectType;
  cachedEnumSingleton.PdfElementType = PdfElementType;
  cachedEnumSingleton.PdfAnnotationType = PdfAnnotationType;
  cachedEnumSingleton.PdfListKind = PdfListKind;
  cachedEnumSingleton.PdfListPresetId = PdfListPresetId;
  cachedEnumSingleton.PdfTextAnchor = PdfTextAnchor;
  cachedEnumSingleton.PdfTableCellVerticalAlign = PdfTableCellVerticalAlign;
  cachedEnumSingleton.PdfTableBorderStyle = PdfTableBorderStyle;
  cachedEnumSingleton.PdfImageSourceType = PdfImageSourceType;
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFEnumPdfsMixin {}
}
