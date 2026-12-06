import type { IconMap, IIconProps } from '@univerjs/ui';
import React from 'react';

function createSvgIcon(children: React.ReactNode): React.FC<IIconProps> {
  return ({ className, style, onClick }) => (
    <svg
      viewBox="0 0 16 16"
      width="16"
      height="16"
      fill="none"
      stroke="currentColor"
      className={className}
      style={{ color: '#1f2329', ...style }}
      onClick={onClick}
    >
      {children}
    </svg>
  );
}

export const PdfSelectCursorIcon = createSvgIcon(
  <path d="M4 2.5L12.5 8.5L8.3 9.3L9.8 13.5L7.8 14.2L6.3 10L4 12.2V2.5Z" strokeWidth="1.35" strokeLinejoin="round" />
);

export const PdfHandPanIcon = createSvgIcon(
  <path d="M6.2 7.5V3.5C6.2 2.9 6.6 2.5 7.1 2.5C7.6 2.5 8 2.9 8 3.5V7M8 3.2C8 2.7 8.4 2.2 8.9 2.2C9.4 2.2 9.8 2.7 9.8 3.2V7M9.8 3.8C9.8 3.3 10.2 2.9 10.7 2.9C11.2 2.9 11.6 3.3 11.6 3.8V8.2M11.6 5.2C12.1 5.2 12.5 5.6 12.5 6.1V10C12.5 12.2 10.8 13.8 8.6 13.8H7.4C5.6 13.8 4.4 12.7 3.7 11.2L2.8 9.2C2.5 8.6 2.8 8 3.4 7.8C4 7.6 4.6 7.9 5 8.5L5.8 9.6V4.5C5.8 4 6.2 3.5 6.2 3.5" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
);

export const PdfPenInkIcon = createSvgIcon(
  <>
    <path d="M11.2 2.5L13.5 4.8L6.2 12.1L3 13L3.9 9.8L11.2 2.5Z" strokeWidth="1.35" strokeLinejoin="round" />
    <path d="M2.5 14.2C5 13.5 7.5 14.8 10.5 13.8C12 13.3 13 12.5 13.8 12.8" strokeWidth="1.25" strokeLinecap="round" />
  </>
);

export const PdfHighlightIcon = createSvgIcon(
  <>
    <rect x="2.2" y="9.8" width="11.6" height="3.6" rx="0.8" fill="rgba(250, 204, 21, 0.45)" strokeWidth="1.2" />
    <path d="M5.5 8.5L9.8 2.8L12.5 4.8L8.2 10.5H5.5V8.5Z" strokeWidth="1.3" strokeLinejoin="round" />
  </>
);

export const PdfUnderlineMarkIcon = createSvgIcon(
  <>
    <path d="M4.5 3V7.5C4.5 9.4 6.1 11 8 11C9.9 11 11.5 9.4 11.5 7.5V3" strokeWidth="1.4" strokeLinecap="round" />
    <path d="M3 13.5H13" stroke="#ef4444" strokeWidth="1.6" strokeLinecap="round" />
  </>
);

export const PdfStrikeMarkIcon = createSvgIcon(
  <>
    <path d="M5 4.2C5 3.1 6.3 2.5 8 2.5C9.7 2.5 10.8 3.2 10.8 4.2M5.2 11.5C5.4 12.7 6.5 13.5 8.2 13.5C10 13.5 11.2 12.6 11.2 11.2C11.2 9.8 9.8 9.2 8 8.7" strokeWidth="1.35" strokeLinecap="round" />
    <path d="M2.2 8H13.8" stroke="#ef4444" strokeWidth="1.6" strokeLinecap="round" />
  </>
);

export const PdfStampIcon = createSvgIcon(
  <>
    <ellipse cx="8" cy="8" rx="6" ry="4.5" stroke="#dc2626" strokeWidth="1.35" />
    <path d="M8 5.6L8.6 7.1H10.2L8.9 8L9.4 9.5L8 8.6L6.6 9.5L7.1 8L5.8 7.1H7.4L8 5.6Z" stroke="#dc2626" strokeWidth="1.1" strokeLinejoin="round" />
  </>
);

export const PdfTextIcon = createSvgIcon(
  <path d="M3 3.5H13M8 3.5V12.5M5.5 12.5H10.5" strokeWidth="1.45" strokeLinecap="round" strokeLinejoin="round" />
);

export const PdfParagraphIcon = createSvgIcon(
  <path d="M2.5 3.8H13.5M2.5 6.8H13.5M2.5 9.8H11.5M2.5 12.8H8.5" strokeWidth="1.35" strokeLinecap="round" />
);

export const PdfListIcon = createSvgIcon(
  <>
    <circle cx="3.2" cy="4.2" r="0.9" fill="currentColor" />
    <circle cx="3.2" cy="8" r="0.9" fill="currentColor" />
    <circle cx="3.2" cy="11.8" r="0.9" fill="currentColor" />
    <path d="M6 4.2H13.5M6 8H13.5M6 11.8H12" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const PdfDividerIcon = createSvgIcon(
  <>
    <path d="M2 8H14" strokeWidth="1.6" strokeLinecap="round" />
    <path d="M4 4.5H12M4 11.5H12" strokeWidth="1.1" strokeDasharray="2 2" strokeLinecap="round" />
  </>
);

export const PdfImageIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.5" strokeWidth="1.35" />
    <circle cx="5.5" cy="6" r="1.1" strokeWidth="1.25" />
    <path d="M2.5 11.5L6 8.2L8.8 10.8L10.8 9L13.5 11.5" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
  </>
);

export const PdfTableIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.5" strokeWidth="1.35" />
    <path d="M2 6.2H14M2 9.8H14M6.2 2.5V13.5M10.2 2.5V13.5" strokeWidth="1.25" />
  </>
);

export const PdfQrCodeIcon = createSvgIcon(
  <>
    <rect x="2.2" y="2.2" width="4.5" height="4.5" rx="0.8" strokeWidth="1.35" />
    <rect x="9.3" y="2.2" width="4.5" height="4.5" rx="0.8" strokeWidth="1.35" />
    <rect x="2.2" y="9.3" width="4.5" height="4.5" rx="0.8" strokeWidth="1.35" />
    <path d="M9.5 9.5H11.5V11.5H9.5V9.5ZM11.8 11.8H13.8V13.8H11.8V11.8ZM12 9.5H13.8M9.5 13.5H10.8" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const PdfBarcodeIcon = createSvgIcon(
  <path d="M2.2 3V13M4.5 3V13M6.3 3V13M8.8 3V13M10.6 3V13M13.8 3V13M12.2 3V10.5" strokeWidth="1.35" strokeLinecap="round" />
);

export const PdfShapeIcon = createSvgIcon(
  <>
    <rect x="2.2" y="3" width="8.5" height="7.5" rx="1.2" strokeWidth="1.35" />
    <circle cx="10.8" cy="10.2" r="3" strokeWidth="1.35" />
  </>
);

export const PdfAddPageIcon = createSvgIcon(
  <>
    <path d="M4 2H9.5L12.5 5V14H4V2Z" strokeWidth="1.35" strokeLinejoin="round" />
    <path d="M8.2 7.2V11.2M6.2 9.2H10.2" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const PdfAlignLeftIcon = createSvgIcon(
  <path d="M2.5 2.5V13.5M5 5H12.5M5 8H10M5 11H13.5" strokeWidth="1.4" strokeLinecap="round" />
);

export const PdfAlignCenterIcon = createSvgIcon(
  <path d="M8 2V14M3.5 5.2H12.5M5 8.5H11M3 11.5H13" strokeWidth="1.4" strokeLinecap="round" />
);

export const PdfAlignRightIcon = createSvgIcon(
  <path d="M13.5 2.5V13.5M3.5 5H11M6 8H11M2.5 11H11" strokeWidth="1.4" strokeLinecap="round" />
);

export const PdfAlignMiddleIcon = createSvgIcon(
  <path d="M2 8H14M5.2 3.5V12.5M10.8 5V11" strokeWidth="1.4" strokeLinecap="round" />
);

export const PdfDistributeHIcon = createSvgIcon(
  <>
    <path d="M2.2 2.5V13.5M13.8 2.5V13.5" strokeWidth="1.3" strokeLinecap="round" />
    <rect x="5" y="4.5" width="2.3" height="7" rx="0.5" strokeWidth="1.25" />
    <rect x="8.7" y="4.5" width="2.3" height="7" rx="0.5" strokeWidth="1.25" />
  </>
);

export const PdfDuplicateIcon = createSvgIcon(
  <>
    <rect x="5.2" y="5.2" width="8.3" height="8.3" rx="1.2" strokeWidth="1.35" />
    <path d="M10.5 5.2V3.5C10.5 2.95 10.05 2.5 9.5 2.5H3.5C2.95 2.5 2.5 2.95 2.5 3.5V9.5C2.5 10.05 2.95 10.5 3.5 10.5H5.2" strokeWidth="1.35" />
  </>
);

export const PdfDeleteIcon = createSvgIcon(
  <path d="M3 4.5H13M6 4.5V3C6 2.6 6.4 2.2 6.8 2.2H9.2C9.6 2.2 10 2.6 10 3V4.5M4.3 4.5L5 13.2C5 13.7 5.4 14 5.9 14H10.1C10.6 14 11 13.7 11 13.2L11.7 4.5" strokeWidth="1.35" strokeLinecap="round" />
);

export const PdfUploadIcon = createSvgIcon(
  <path d="M8 10.5V3M8 3L5.2 5.8M8 3L10.8 5.8M2.5 10.8V12.5C2.5 13.1 2.9 13.5 3.5 13.5H12.5C13.1 13.5 13.5 13.1 13.5 12.5V10.8" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
);

export const PdfJsonIcon = createSvgIcon(
  <path d="M5.5 3C4.2 3 3.8 3.7 3.8 4.8V6.5C3.8 7.3 3.2 8 2.4 8C3.2 8 3.8 8.7 3.8 9.5V11.2C3.8 12.3 4.2 13 5.5 13M10.5 3C11.8 3 12.2 3.7 12.2 4.8V6.5C12.2 7.3 12.8 8 13.6 8C12.8 8 12.2 8.7 12.2 9.5V11.2C12.2 12.3 11.8 13 10.5 13" strokeWidth="1.35" strokeLinecap="round" />
);

export const PdfInspectorIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.5" strokeWidth="1.35" />
    <path d="M10 2.5V13.5M4.5 5.8H7.8M4.5 8.5H7.8" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const PdfPreviewIcon = createSvgIcon(
  <>
    <path d="M1.8 8C3.1 5.1 5.4 3.7 8 3.7C10.6 3.7 12.9 5.1 14.2 8C12.9 10.9 10.6 12.3 8 12.3C5.4 12.3 3.1 10.9 1.8 8Z" strokeWidth="1.35" />
    <circle cx="8" cy="8" r="2" strokeWidth="1.35" />
  </>
);

export const PdfRulerIcon = createSvgIcon(
  <>
    <rect x="2" y="5" width="12" height="6" rx="1" strokeWidth="1.35" />
    <path d="M5 5V7.8M8 5V8.8M11 5V7.8" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const PdfGridIcon = createSvgIcon(
  <path d="M2.5 5.5H13.5M2.5 10.5H13.5M5.5 2.5V13.5M10.5 2.5V13.5" strokeWidth="1.35" strokeLinecap="round" />
);

export const PdfMarginIcon = createSvgIcon(
  <>
    <rect x="2" y="2" width="12" height="12" rx="1" strokeWidth="1.25" />
    <rect x="4.5" y="4.5" width="7" height="7" strokeWidth="1.15" strokeDasharray="1.8 1.8" />
  </>
);

export const PdfFindReplaceIcon = createSvgIcon(
  <>
    <circle cx="7" cy="7" r="4.3" strokeWidth="1.35" />
    <path d="M10.2 10.2L13.8 13.8" strokeWidth="1.45" strokeLinecap="round" />
  </>
);

export const PdfSplitExtractIcon = createSvgIcon(
  <>
    <rect x="2" y="2.6" width="4.8" height="10.8" rx="0.9" strokeWidth="1.35" />
    <rect x="9.2" y="2.6" width="4.8" height="10.8" rx="0.9" strokeWidth="1.35" />
    <path d="M6.8 8H9.2" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const PdfCropPageIcon = createSvgIcon(
  <>
    <path d="M4.5 2V11.5H14" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
    <path d="M2 4.5H11.5V14" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
  </>
);

export const PdfCompareDiffIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="5" height="11" rx="0.9" strokeWidth="1.35" />
    <rect x="9" y="2.5" width="5" height="11" rx="0.9" strokeWidth="1.35" />
    <path d="M3.6 6H5.4M3.6 8.5H5.4M10.6 6H12.4M11.5 5.1V6.9M10.6 9H12.4" strokeWidth="1.25" strokeLinecap="round" />
  </>
);

function createInlineIcon(children: React.ReactNode, size = 14): React.FC<{ style?: React.CSSProperties }> {
  return ({ style }) => (
    <svg
      viewBox="0 0 16 16"
      width={size}
      height={size}
      fill="none"
      stroke="currentColor"
      strokeWidth="1.6"
      strokeLinecap="round"
      strokeLinejoin="round"
      style={{ display: 'inline-block', verticalAlign: '-2px', flexShrink: 0, ...style }}
    >
      {children}
    </svg>
  );
}

export const UiEllipseIcon = createInlineIcon(<ellipse cx="8" cy="8" rx="6" ry="4.2" />);

export const UiPolygonIcon = createInlineIcon(
  <polygon points="8,2 13.5,5.2 13.5,10.8 8,14 2.5,10.8 2.5,5.2" />
);

export const UiArrowLineIcon = createInlineIcon(
  <path d="M2.5 13.5L13.5 2.5M8.5 2.5H13.5V7.5" />
);

export const UiDistributeHIcon = createInlineIcon(
  <>
    <path d="M2.2 2.5V13.5M13.8 2.5V13.5" />
    <rect x="5" y="4.5" width="2.3" height="7" rx="0.5" />
    <rect x="8.7" y="4.5" width="2.3" height="7" rx="0.5" />
  </>
);

export const UiDistributeVIcon = createInlineIcon(
  <>
    <path d="M2.5 2.2H13.5M2.5 13.8H13.5" />
    <rect x="4.5" y="5" width="7" height="2.3" rx="0.5" />
    <rect x="4.5" y="8.7" width="7" height="2.3" rx="0.5" />
  </>
);

export const UiRulerGridIcon = createInlineIcon(
  <>
    <rect x="2" y="3" width="12" height="10" rx="1.2" />
    <path d="M5.5 3V6.5M8 3V8M10.5 3V6.5M2 8H14" />
  </>
);

export const UiShieldSealIcon = createInlineIcon(
  <>
    <path d="M8 2L13 4V7.8C13 11 10.8 13.3 8 14.2C5.2 13.3 3 11 3 7.8V4L8 2Z" />
    <path d="M5.8 8.1L7.3 9.6L10.4 6.5" />
  </>
);

export const UiPrinterIcon = createInlineIcon(
  <>
    <path d="M4.5 5V2.5H11.5V5" />
    <rect x="2.2" y="5" width="11.6" height="6" rx="1.2" />
    <rect x="4.5" y="9.2" width="7" height="4.3" rx="0.6" />
  </>
);

export const UiDownloadIcon = createInlineIcon(
  <path d="M8 2.5V10.5M8 10.5L5.2 7.7M8 10.5L10.8 7.7M2.5 11.2V12.8C2.5 13.3 2.9 13.7 3.5 13.7H12.5C13.1 13.7 13.5 13.3 13.5 12.8V11.2" />
);

export const UiSaveIcon = createInlineIcon(
  <>
    <path d="M3 2.5H11.2L13.5 4.8V13C13.5 13.4 13.1 13.8 12.7 13.8H3.3C2.9 13.8 2.5 13.4 2.5 13V3.3C2.5 2.9 2.7 2.5 3 2.5Z" />
    <path d="M5.2 2.5V6H10.5V2.5M5 13.8V9.5H11V13.8" />
  </>
);

export const UiBrowserIcon = createInlineIcon(
  <>
    <circle cx="8" cy="8" r="5.8" />
    <path d="M2.4 8H13.6M8 2.2C9.6 3.9 10.4 5.9 10.4 8C10.4 10.1 9.6 12.1 8 13.8C6.4 12.1 5.6 10.1 5.6 8C5.6 5.9 6.4 3.9 8 2.2Z" />
  </>
);

export const UiServerIcon = createInlineIcon(
  <>
    <rect x="2.5" y="2.5" width="11" height="4.5" rx="1" />
    <rect x="2.5" y="9" width="11" height="4.5" rx="1" />
    <path d="M5 4.8H5.01M5 11.2H5.01" />
  </>
);

export const UiAiLayoutIcon = createInlineIcon(
  <>
    <rect x="2.2" y="2.5" width="11.6" height="11" rx="1.4" />
    <path d="M2.2 6.2H13.8M6.5 6.2V13.5" />
  </>
);

export const UiFilePdfIcon = createInlineIcon(
  <>
    <path d="M4 2H9.8L12.8 5V13.5C12.8 13.8 12.5 14 12.2 14H4C3.6 14 3.2 13.8 3.2 13.5V2.5C3.2 2.2 3.6 2 4 2Z" />
    <path d="M9.5 2V5.2H12.8M5.5 8.5H10.5M5.5 11H9" />
  </>
);

export const UiDatabaseIcon = createInlineIcon(
  <>
    <ellipse cx="8" cy="4" rx="5.2" ry="2" />
    <path d="M2.8 4V12C2.8 13.1 5.1 14 8 14C10.9 14 13.2 13.1 13.2 12V4" />
    <path d="M2.8 8C2.8 9.1 5.1 10 8 10C10.9 10 13.2 9.1 13.2 8" />
  </>
);

export const UiPenIcon = createInlineIcon(
  <path d="M11.2 2.5L13.5 4.8L6.2 12.1L3 13L3.9 9.8L11.2 2.5Z" />
);

export const UiFormIcon = createInlineIcon(
  <>
    <rect x="2.5" y="2.5" width="11" height="11" rx="1.4" />
    <path d="M5.2 6H10.8M5.2 9H10.8M5.2 11.5H8.5" />
  </>
);

export const UiSettingsIcon = createInlineIcon(
  <>
    <circle cx="8" cy="8" r="2.3" />
    <path d="M8 2.2V3.8M8 12.2V13.8M2.2 8H3.8M12.2 8H13.8M3.9 3.9L5 5M11 11L12.1 12.1M12.1 3.9L11 5M5 11L3.9 12.1" />
  </>,
  12
);

export const UiRotateIcon = createInlineIcon(
  <path d="M12.8 6.5A5.2 5.2 0 1 0 13.2 9.8M12.8 3.2V6.5H9.5" />,
  12
);

export const UiHighlightAnnotIcon = createInlineIcon(
  <>
    <path d="M9.8 2.5L13.5 6.2L7.5 12.2H3.8V8.5L9.8 2.5Z" />
    <path d="M2.5 13.8H13.5" />
  </>,
  14
);

export const UiStickyNoteIcon = createInlineIcon(
  <>
    <path d="M3 2.5H13C13.4 2.5 13.8 2.9 13.8 3.3V10.2L10.2 13.8H3C2.6 13.8 2.2 13.4 2.2 13V3.3C2.2 2.9 2.6 2.5 3 2.5Z" />
    <path d="M10 13.8V10H13.8M5.2 6.2H10.8M5.2 8.8H8.6" />
  </>,
  14
);

export const UiRedactionIcon = createInlineIcon(
  <>
    <rect x="2.2" y="4.2" width="11.6" height="7.6" rx="1.2" />
    <path d="M4.2 11.8L8.2 4.2M7.8 11.8L11.8 4.2" />
  </>,
  14
);

export const UiBookmarkIcon = createInlineIcon(
  <path d="M4 2.5H12C12.4 2.5 12.8 2.9 12.8 3.3V13.8L8 10.6L3.2 13.8V3.3C3.2 2.9 3.6 2.5 4 2.5Z" />,
  14
);

export const UiLinkIcon = createInlineIcon(
  <>
    <path d="M6.8 9.2L9.2 6.8" />
    <path d="M5.6 11.8L4.2 13.2A2.4 2.4 0 0 1 0.8 9.8L3.2 7.4A2.4 2.4 0 0 1 6.6 7.4" transform="translate(1.5 -0.8)" />
    <path d="M9.4 4.2L10.8 2.8A2.4 2.4 0 0 1 14.2 6.2L11.8 8.6A2.4 2.4 0 0 1 8.4 8.6" transform="translate(-0.5 0.8)" />
  </>,
  14
);

export const UiSearchReplaceIcon = createInlineIcon(
  <>
    <circle cx="6.8" cy="6.8" r="4.2" />
    <path d="M10 10L13.6 13.6" />
  </>,
  14
);

export const UiSplitMergeIcon = createInlineIcon(
  <>
    <rect x="2.2" y="2.8" width="4.8" height="10.4" rx="0.8" />
    <rect x="9" y="2.8" width="4.8" height="10.4" rx="0.8" />
    <path d="M7 8H9" />
  </>,
  14
);

export const UiCropIcon = createInlineIcon(
  <>
    <path d="M4.5 2V11.5H14" />
    <path d="M2 4.5H11.5V14" />
  </>,
  14
);

export const UiBatesStampIcon = createInlineIcon(
  <>
    <rect x="2.2" y="3.5" width="11.6" height="9" rx="1.2" />
    <path d="M5 6.5H11M5 9.5H8.8" />
  </>,
  14
);

export const UiLayersIcon = createInlineIcon(
  <>
    <polygon points="8,2.2 14,5.4 8,8.6 2,5.4" />
    <path d="M2 8.6L8 11.8L14 8.6" />
    <path d="M2 11.6L8 14.4L14 11.6" />
  </>,
  14
);

export const UiPaperclipIcon = createInlineIcon(
  <path d="M10.8 4.8L5.6 10A1.8 1.8 0 0 0 8.2 12.6L13.5 7.3A3.4 3.4 0 0 0 8.7 2.5L3.4 7.8A5 5 0 0 0 10.5 14.9L13.6 11.8" />,
  14
);

export const UiSanitizeIcon = createInlineIcon(
  <>
    <path d="M8 2.2L12.8 4.2V7.8C12.8 10.8 10.7 13.1 8 14.1C5.3 13.1 3.2 10.8 3.2 7.8V4.2L8 2.2Z" />
    <path d="M6 6L10 10M10 6L6 10" />
  </>,
  14
);

export const UiCircleMarkIcon = createInlineIcon(
  <>
    <ellipse cx="8" cy="8" rx="6" ry="4.2" />
    <circle cx="8" cy="8" r="1.2" fill="currentColor" stroke="none" />
  </>,
  14
);

export const UiDateTimeIcon = createInlineIcon(
  <>
    <rect x="2.2" y="3.2" width="11.6" height="10.4" rx="1.3" />
    <path d="M2.2 6.4H13.8M5.2 2V4.2M10.8 2V4.2M8 8.2V10.4L9.8 11.4" />
  </>,
  14
);

export const UiSignatureIcon = createInlineIcon(
  <>
    <path d="M2.5 11.2C4.2 7.6 5.6 6.8 6.4 9.6C7 11.4 8.2 8.2 9.5 7.4C10.5 6.8 11.2 9.8 13.5 8.6" />
    <path d="M2.2 13.5H13.8" />
  </>,
  14
);

export const UiEyeIcon = createInlineIcon(
  <>
    <path d="M1.6 8C2.9 5.2 5.3 3.8 8 3.8C10.7 3.8 13.1 5.2 14.4 8C13.1 10.8 10.7 12.2 8 12.2C5.3 12.2 2.9 10.8 1.6 8Z" />
    <circle cx="8" cy="8" r="2" />
  </>,
  13
);

export const UiEyeOffIcon = createInlineIcon(
  <>
    <path d="M2.2 2.2L13.8 13.8" />
    <path d="M6.3 4.1C6.8 3.9 7.4 3.8 8 3.8C10.7 3.8 13.1 5.2 14.4 8C13.8 9.2 13 10.2 12 10.9M4.2 5.2C3.1 5.9 2.2 6.8 1.6 8C2.9 10.8 5.3 12.2 8 12.2C9.1 12.2 10.1 11.9 11 11.5" />
  </>,
  13
);

export const UiLockIcon = createInlineIcon(
  <>
    <rect x="3.2" y="7.2" width="9.6" height="6.4" rx="1.2" />
    <path d="M5.2 7.2V5C5.2 3.5 6.4 2.4 8 2.4C9.6 2.4 10.8 3.5 10.8 5V7.2" />
  </>,
  13
);

export const UiUnlockIcon = createInlineIcon(
  <>
    <rect x="3.2" y="7.2" width="9.6" height="6.4" rx="1.2" />
    <path d="M5.2 7.2V4.8C5.2 3.3 6.4 2.2 8 2.2C9.3 2.2 10.3 2.9 10.7 4" />
  </>,
  13
);

export const UiShieldLockIcon = createInlineIcon(
  <>
    <path d="M8 2L13 4V7.8C13 11 10.8 13.3 8 14.2C5.2 13.3 3 11 3 7.8V4L8 2Z" />
    <rect x="6" y="7.6" width="4" height="3.2" rx="0.6" />
    <path d="M6.8 7.6V6.4C6.8 5.7 7.3 5.2 8 5.2C8.7 5.2 9.2 5.7 9.2 6.4V7.6" />
  </>,
  14
);

export const UiStampSealIcon = createInlineIcon(
  <>
    <rect x="2.2" y="3.4" width="11.6" height="9.2" rx="2" />
    <path d="M5.2 8.2L7 10L10.8 6.2" />
  </>,
  14
);

export const UiMessageReplyIcon = createInlineIcon(
  <>
    <path d="M2.5 3.2H13.5V10.8H6.5L3.2 13.5V10.8H2.5V3.2Z" />
    <path d="M5.2 6.2H10.8M5.2 8.4H8.8" />
  </>,
  14
);

export const UiPptxSlideIcon = createInlineIcon(
  <>
    <rect x="2" y="2.8" width="12" height="8.6" rx="1.2" />
    <path d="M8 11.4V13.8M5.2 13.8H10.8M5.2 5.8H8.2M5.2 8.2H10.8" />
  </>,
  14
);

export const UiDocxFileIcon = createInlineIcon(
  <>
    <path d="M4 2H9.8L12.8 5V13.5C12.8 13.8 12.5 14 12.2 14H4C3.6 14 3.2 13.8 3.2 13.5V2.5C3.2 2.2 3.6 2 4 2Z" />
    <path d="M9.5 2V5.2H12.8M5.4 7.6H10.6M5.4 9.8H10.6M5.4 12H8.6" />
  </>,
  14
);

export const UiXlsxSheetIcon = createInlineIcon(
  <>
    <rect x="2.2" y="2.4" width="11.6" height="11.2" rx="1.2" />
    <path d="M2.2 6.2H13.8M2.2 9.8H13.8M6.5 2.4V13.6" />
  </>,
  14
);

export const UiCompareDiffIcon = createInlineIcon(
  <>
    <rect x="2" y="2.6" width="4.8" height="10.8" rx="0.9" />
    <rect x="9.2" y="2.6" width="4.8" height="10.8" rx="0.9" />
    <path d="M3.5 6.2H5.3M10.7 6.2H12.5M11.6 5.3V7.1M10.7 9.4H12.5" />
  </>,
  14
);

export const UiAccessibilityIcon = createInlineIcon(
  <>
    <circle cx="8" cy="3.4" r="1.3" />
    <path d="M3.5 6.2H12.5M8 6.2V10.2M8 10.2L5.8 13.8M8 10.2L10.2 13.8" />
  </>,
  14
);

export const PDF_ICON_MAP: IconMap = {
  PdfSelectCursorIcon,
  PdfHandPanIcon,
  PdfPenInkIcon,
  PdfHighlightIcon,
  PdfUnderlineMarkIcon,
  PdfStrikeMarkIcon,
  PdfStampIcon,
  PdfTextIcon,
  PdfParagraphIcon,
  PdfListIcon,
  PdfDividerIcon,
  PdfImageIcon,
  PdfTableIcon,
  PdfQrCodeIcon,
  PdfBarcodeIcon,
  PdfShapeIcon,
  PdfAddPageIcon,
  PdfAlignLeftIcon,
  PdfAlignCenterIcon,
  PdfAlignRightIcon,
  PdfAlignMiddleIcon,
  PdfDistributeHIcon,
  PdfDuplicateIcon,
  PdfDeleteIcon,
  PdfUploadIcon,
  PdfJsonIcon,
  PdfInspectorIcon,
  PdfPreviewIcon,
  PdfRulerIcon,
  PdfGridIcon,
  PdfMarginIcon,
  PdfFindReplaceIcon,
  PdfSplitExtractIcon,
  PdfCropPageIcon,
  PdfCompareDiffIcon,
};
