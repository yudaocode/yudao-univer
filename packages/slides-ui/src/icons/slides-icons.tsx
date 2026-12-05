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
      style={{ display: 'inline-block', verticalAlign: 'middle', ...style }}
      onClick={onClick}
    >
      {children}
    </svg>
  );
}

export const SlideNewPageIcon = createSvgIcon(
  <>
    <rect x="2" y="3" width="12" height="10" rx="1.5" strokeWidth="1.35" />
    <path d="M8 5.5V10.5M5.5 8H10.5" strokeWidth="1.4" strokeLinecap="round" />
  </>
);

export const SlideDuplicateIcon = createSvgIcon(
  <>
    <rect x="4.5" y="4.5" width="9" height="8" rx="1.2" strokeWidth="1.3" />
    <path d="M2.5 10V3.5C2.5 2.95 2.95 2.5 3.5 2.5H10.5" strokeWidth="1.3" strokeLinecap="round" />
  </>
);

export const SlideTextIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.4" strokeWidth="1.2" strokeDasharray="2 1.5" />
    <path d="M5 5.2H11M8 5.2V11.2M6.5 11.2H9.5" strokeWidth="1.4" strokeLinecap="round" />
  </>
);

export const SlideShapeIcon = createSvgIcon(
  <>
    <rect x="2.2" y="2.5" width="6.8" height="6.8" rx="1.2" strokeWidth="1.35" />
    <circle cx="10.8" cy="10.5" r="3.4" strokeWidth="1.35" />
  </>
);

export const SlideConnectorIcon = createSvgIcon(
  <>
    <circle cx="3.2" cy="4" r="1.4" strokeWidth="1.3" />
    <circle cx="12.8" cy="12" r="1.4" strokeWidth="1.3" />
    <path d="M4.6 4H8.2V12H11.4" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
  </>
);

export const SlideTableIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.3" strokeWidth="1.35" />
    <path d="M2 6.2H14M2 9.8H14M6.2 2.5V13.5M10.2 2.5V13.5" strokeWidth="1.15" />
  </>
);

export const SlideChartIcon = createSvgIcon(
  <>
    <path d="M2.2 13.5H13.8" strokeWidth="1.35" strokeLinecap="round" />
    <rect x="3.4" y="8" width="2.2" height="5.5" rx="0.5" strokeWidth="1.25" />
    <rect x="7" y="4.8" width="2.2" height="8.7" rx="0.5" strokeWidth="1.25" />
    <rect x="10.6" y="2.8" width="2.2" height="10.7" rx="0.5" strokeWidth="1.25" />
  </>
);

export const SlideSmartArtIcon = createSvgIcon(
  <>
    <rect x="5.2" y="2" width="5.6" height="3.4" rx="0.8" strokeWidth="1.3" />
    <rect x="1.8" y="10.4" width="5" height="3.4" rx="0.8" strokeWidth="1.3" />
    <rect x="9.2" y="10.4" width="5" height="3.4" rx="0.8" strokeWidth="1.3" />
    <path d="M8 5.4V8M4.3 8H11.7M4.3 8V10.4M11.7 8V10.4" strokeWidth="1.2" strokeLinecap="round" />
  </>
);

export const SlideImageIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.5" strokeWidth="1.35" />
    <circle cx="5.5" cy="6" r="1.2" strokeWidth="1.2" />
    <path d="M2.5 12L6.2 8.5L9.2 11.2L11.2 9.5L13.5 12" strokeWidth="1.25" strokeLinecap="round" strokeLinejoin="round" />
  </>
);

export const SlideLayoutIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.4" strokeWidth="1.35" />
    <path d="M2 6H14M8 6V13.5" strokeWidth="1.2" />
  </>
);

export const SlideTransitionIcon = createSvgIcon(
  <>
    <rect x="5" y="3" width="9" height="10" rx="1.3" strokeWidth="1.35" />
    <path d="M2 5.5H3.5M1.5 8H3.8M2 10.5H3.5" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const SlideAnimationIcon = createSvgIcon(
  <>
    <path d="M8 2.2L9.4 5.5L13 5.9L10.3 8.3L11.1 11.8L8 9.9L4.9 11.8L5.7 8.3L3 5.9L6.6 5.5L8 2.2Z" strokeWidth="1.3" strokeLinejoin="round" />
    <path d="M2.2 13.8H6.2" strokeWidth="1.3" strokeLinecap="round" />
  </>
);

export const SlidePlayIcon = createSvgIcon(
  <>
    <rect x="1.8" y="2.5" width="12.4" height="9.4" rx="1.4" strokeWidth="1.35" />
    <path d="M6.8 5.2L10.4 7.2L6.8 9.2V5.2Z" fill="currentColor" stroke="none" />
    <path d="M5 14H11" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const SlidePresenterIcon = createSvgIcon(
  <>
    <rect x="1.8" y="2.5" width="7.8" height="6.4" rx="1" strokeWidth="1.3" />
    <rect x="10.8" y="2.5" width="3.4" height="3" rx="0.6" strokeWidth="1.2" />
    <path d="M10.8 7.5H14.2M10.8 9.5H13.2M2.5 11.8H9.2M2.5 13.6H7.2" strokeWidth="1.2" strokeLinecap="round" />
  </>
);

export const SlideImportIcon = createSvgIcon(
  <>
    <path d="M8 10.5V2.5M8 2.5L5.2 5.3M8 2.5L10.8 5.3" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
    <path d="M2.5 10.5V12.5C2.5 13.1 2.9 13.5 3.5 13.5H12.5C13.1 13.5 13.5 13.1 13.5 12.5V10.5" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const SlideExportIcon = createSvgIcon(
  <>
    <path d="M8 2.5V10.5M8 10.5L5.2 7.7M8 10.5L10.8 7.7" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
    <path d="M2.5 10.5V12.5C2.5 13.1 2.9 13.5 3.5 13.5H12.5C13.1 13.5 13.5 13.1 13.5 12.5V10.5" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const SlidePdfIcon = createSvgIcon(
  <>
    <path d="M4 2H10L13 5V13.5C13 14.05 12.55 14.5 12 14.5H4C3.45 14.5 3 14.05 3 13.5V3C3 2.45 3.45 2 4 2Z" strokeWidth="1.3" strokeLinejoin="round" />
    <path d="M9.8 2V5.2H13" strokeWidth="1.2" strokeLinejoin="round" />
    <path d="M5.2 9.8H10.8M5.2 12H8.8" strokeWidth="1.25" strokeLinecap="round" />
  </>
);

export const SlideFindIcon = createSvgIcon(
  <>
    <circle cx="7" cy="7" r="4.2" strokeWidth="1.4" />
    <path d="M10.2 10.2L13.5 13.5" strokeWidth="1.5" strokeLinecap="round" />
  </>
);

export const SlideInspectorIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.4" strokeWidth="1.35" />
    <path d="M10 2.5V13.5" strokeWidth="1.3" />
  </>
);

export const SlideAlignLeftIcon = createSvgIcon(
  <>
    <path d="M2.5 2.5V13.5" strokeWidth="1.4" strokeLinecap="round" />
    <rect x="4.8" y="4" width="8.2" height="3" rx="0.6" strokeWidth="1.25" />
    <rect x="4.8" y="9" width="5.6" height="3" rx="0.6" strokeWidth="1.25" />
  </>
);

export const SlideAlignCenterIcon = createSvgIcon(
  <>
    <path d="M8 2V14" strokeWidth="1.3" strokeLinecap="round" strokeDasharray="2 1.5" />
    <rect x="3.2" y="4" width="9.6" height="3" rx="0.6" strokeWidth="1.25" />
    <rect x="4.8" y="9" width="6.4" height="3" rx="0.6" strokeWidth="1.25" />
  </>
);

export const SlideAlignRightIcon = createSvgIcon(
  <>
    <path d="M13.5 2.5V13.5" strokeWidth="1.4" strokeLinecap="round" />
    <rect x="3" y="4" width="8.2" height="3" rx="0.6" strokeWidth="1.25" />
    <rect x="5.6" y="9" width="5.6" height="3" rx="0.6" strokeWidth="1.25" />
  </>
);

export const SlideDeleteIcon = createSvgIcon(
  <>
    <path d="M3 4.2H13M6.2 4.2V2.8H9.8V4.2M4.4 4.2L5 13.2H11L11.6 4.2" strokeWidth="1.3" strokeLinecap="round" strokeLinejoin="round" />
  </>
);

export const SlideGridIcon = createSvgIcon(
  <>
    <rect x="2.2" y="2.2" width="11.6" height="11.6" rx="1.2" strokeWidth="1.3" />
    <path d="M2.2 6.1H13.8M2.2 9.9H13.8M6.1 2.2V13.8M9.9 2.2V13.8" strokeWidth="1.05" />
  </>
);

export const SlideNotesIcon = createSvgIcon(
  <>
    <rect x="2.2" y="2.2" width="11.6" height="11.6" rx="1.4" strokeWidth="1.3" />
    <path d="M2.2 9.5H13.8M4.5 11.6H9.5" strokeWidth="1.25" strokeLinecap="round" />
  </>
);

export const SlideEyeIcon = createSvgIcon(
  <>
    <path d="M1.6 8C2.9 5.1 5.2 3.6 8 3.6C10.8 3.6 13.1 5.1 14.4 8C13.1 10.9 10.8 12.4 8 12.4C5.2 12.4 2.9 10.9 1.6 8Z" strokeWidth="1.3" />
    <circle cx="8" cy="8" r="2" strokeWidth="1.3" />
  </>
);

export const SlideEyeOffIcon = createSvgIcon(
  <>
    <path d="M2.2 2.2L13.8 13.8M4.2 4.6C2.9 5.5 2 6.6 1.6 8C2.9 10.9 5.2 12.4 8 12.4C9.4 12.4 10.6 12 11.7 11.3M6.8 3.8C7.2 3.7 7.6 3.6 8 3.6C10.8 3.6 13.1 5.1 14.4 8C13.9 9 13.3 9.9 12.6 10.5" strokeWidth="1.3" strokeLinecap="round" />
  </>
);

export const SlideSectionFolderIcon = createSvgIcon(
  <path d="M2 4.2C2 3.65 2.45 3.2 3 3.2H6.2L7.6 4.8H13C13.55 4.8 14 5.25 14 5.8V12.2C14 12.75 13.55 13.2 13 13.2H3C2.45 13.2 2 12.75 2 12.2V4.2Z" strokeWidth="1.3" strokeLinejoin="round" />
);

export const SlideLaserIcon = createSvgIcon(
  <>
    <circle cx="8" cy="8" r="2.2" fill="#ef4444" stroke="#ef4444" />
    <circle cx="8" cy="8" r="5" stroke="#ef4444" strokeWidth="1.2" strokeDasharray="2 2" />
  </>
);

export const SlidePenIcon = createSvgIcon(
  <path d="M11.2 2.5L13.5 4.8L5.8 12.5L2.6 13.4L3.5 10.2L11.2 2.5Z" strokeWidth="1.35" strokeLinejoin="round" />
);

export const SLIDE_ICON_MAP: IconMap = {
  SlideNewPageIcon,
  SlideDuplicateIcon,
  SlideTextIcon,
  SlideShapeIcon,
  SlideConnectorIcon,
  SlideTableIcon,
  SlideChartIcon,
  SlideSmartArtIcon,
  SlideImageIcon,
  SlideLayoutIcon,
  SlideTransitionIcon,
  SlideAnimationIcon,
  SlidePlayIcon,
  SlidePresenterIcon,
  SlideImportIcon,
  SlideExportIcon,
  SlidePdfIcon,
  SlideFindIcon,
  SlideInspectorIcon,
  SlideAlignLeftIcon,
  SlideAlignCenterIcon,
  SlideAlignRightIcon,
  SlideDeleteIcon,
  SlideGridIcon,
  SlideNotesIcon,
  SlideEyeIcon,
  SlideEyeOffIcon,
  SlideSectionFolderIcon,
  SlideLaserIcon,
  SlidePenIcon,
};
