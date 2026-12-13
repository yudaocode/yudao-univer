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
      strokeWidth="1.4"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      style={{ display: 'inline-block', verticalAlign: 'middle', flexShrink: 0, ...style }}
      onClick={onClick}
    >
      {children}
    </svg>
  );
}

export const BoardSelectIcon = createSvgIcon(
  <path d="M3.8 2.2L12.6 8.4L8.2 9.2L9.8 13.4L7.8 14.2L6.2 10L3.8 12.2V2.2Z" />
);

export const BoardHandIcon = createSvgIcon(
  <path d="M6.2 7.5V3.5C6.2 2.9 6.6 2.5 7.1 2.5C7.6 2.5 8 2.9 8 3.5V7M8 3.2C8 2.7 8.4 2.2 8.9 2.2C9.4 2.2 9.8 2.7 9.8 3.2V7M9.8 3.8C9.8 3.3 10.2 2.9 10.7 2.9C11.2 2.9 11.6 3.3 11.6 3.8V8.2M11.6 5.2C12.1 5.2 12.5 5.6 12.5 6.1V10C12.5 12.2 10.8 13.8 8.6 13.8H7.4C5.6 13.8 4.4 12.7 3.7 11.2L2.8 9.2C2.5 8.6 2.8 8 3.4 7.8C4 7.6 4.6 7.9 5 8.5L5.8 9.6V4.5" />
);

export const BoardFrameIcon = createSvgIcon(
  <>
    <path d="M2 5H14M2 11H14M5 2V14M11 2V14" />
  </>
);

export const BoardContainerIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.8" strokeDasharray="2.5 1.5" />
    <path d="M2 5.8H14M4.8 4.1H8.4" />
  </>
);

export const BoardSwimlaneIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.4" />
    <path d="M2 6H14M6 6V13.5M10 6V13.5" />
  </>
);

export const BoardStickyIcon = createSvgIcon(
  <>
    <path d="M3 2.5H13V10.5L10 13.5H3V2.5Z" />
    <path d="M10 13.5V10.5H13" />
    <path d="M5.2 6H10.8M5.2 8.6H8.6" />
  </>
);

export const BoardShapeIcon = createSvgIcon(
  <>
    <rect x="2.2" y="2.8" width="7.5" height="6.8" rx="1.2" />
    <circle cx="10.8" cy="10.4" r="3" />
  </>
);

export const BoardConnectorIcon = createSvgIcon(
  <>
    <circle cx="3.5" cy="4" r="1.5" />
    <circle cx="12.5" cy="12" r="1.5" />
    <path d="M5 4H8.5V12H11" />
  </>
);

export const BoardInkIcon = createSvgIcon(
  <>
    <path d="M11.2 2.4L13.6 4.8L6.2 12.2L2.8 13.2L3.8 9.8L11.2 2.4Z" />
    <path d="M2.5 14.3C5.2 13.6 7.8 14.7 11.2 13.7" />
  </>
);

export const BoardMindmapIcon = createSvgIcon(
  <>
    <rect x="2" y="6.2" width="4.4" height="3.6" rx="1" />
    <rect x="9.8" y="2.5" width="4.2" height="3" rx="0.8" />
    <rect x="9.8" y="10.5" width="4.2" height="3" rx="0.8" />
    <path d="M6.4 8C8 8 8 4 9.8 4M6.4 8C8 8 8 12 9.8 12" />
  </>
);

export const BoardEntityCardIcon = createSvgIcon(
  <>
    <rect x="2.2" y="2.2" width="11.6" height="11.6" rx="1.5" />
    <path d="M2.2 5.6H13.8M4.8 8.2H11.2M4.8 10.8H9.5" />
  </>
);

export const BoardChartTableIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.4" />
    <path d="M5.2 11V7.5M8 11V5.2M10.8 11V8.5" />
  </>
);

export const BoardCommentIcon = createSvgIcon(
  <path d="M3 3H13C13.6 3 14 3.4 14 4V10C14 10.6 13.6 11 13 11H6.5L3.2 13.6V11H3C2.4 11 2 10.6 2 10V4C2 3.4 2.4 3 3 3Z" />
);

export const BoardMermaidIcon = createSvgIcon(
  <>
    <path d="M4.8 4.5L2.2 8L4.8 11.5M11.2 4.5L13.8 8L11.2 11.5" />
    <path d="M8.8 3.2L7.2 12.8" />
  </>
);

export const BoardPlayTourIcon = createSvgIcon(
  <polygon points="4.5,3 13,8 4.5,13" />
);

export const BoardLaserIcon = createSvgIcon(
  <>
    <circle cx="5" cy="5" r="2" />
    <path d="M6.6 6.6L13.5 13.5M5 1.8V2.6M1.8 5H2.6M8.2 5H7.4M5 8.2V7.4" />
  </>
);

export const BoardTimerIcon = createSvgIcon(
  <>
    <circle cx="8" cy="8.8" r="5" />
    <path d="M6.2 2.2H9.8M8 6.2V8.8L9.8 10" />
  </>
);

export const BoardDownloadIcon = createSvgIcon(
  <path d="M8 2.5V10.5M8 10.5L5.2 7.7M8 10.5L10.8 7.7M2.5 11.5V13C2.5 13.4 2.9 13.8 3.4 13.8H12.6C13.1 13.8 13.5 13.4 13.5 13V11.5" />
);

export const BoardInspectorIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.4" />
    <path d="M10 2.5V13.5M4.5 6H7.8M4.5 8.8H7.8" />
  </>
);

export const BoardFitScreenIcon = createSvgIcon(
  <path d="M2.5 5.8V2.8H5.5M10.5 2.8H13.5V5.8M13.5 10.2V13.2H10.5M5.5 13.2H2.5V10.2" />
);

export const BoardVoteThumbIcon = createSvgIcon(
  <path d="M5.5 7.5L7.8 2.8C8.4 2.8 9 3.3 9 4V6.2H12.2C12.8 6.2 13.2 6.7 13.1 7.3L12.2 12.2C12.1 12.7 11.6 13.2 11 13.2H5.5V7.5ZM5.5 7.5H3.2V13.2H5.5" />
);

export const BoardPlusIcon = createSvgIcon(
  <path d="M8 3.2V12.8M3.2 8H12.8" />
);

export const BoardTrashIcon = createSvgIcon(
  <path d="M3 4.5H13M6 4.5V3H10V4.5M4.5 4.5L5.2 13.2H10.8L11.5 4.5" />
);

export const BoardAlignLeftIcon = createSvgIcon(
  <path d="M2.5 2.5V13.5M5 5.2H12.5M5 8.2H10M5 11.2H13.5" />
);

export const BoardAlignCenterIcon = createSvgIcon(
  <path d="M8 2.2V13.8M3.5 5.2H12.5M5 8.2H11M3 11.2H13" />
);

export const BoardAlignRightIcon = createSvgIcon(
  <path d="M13.5 2.5V13.5M3.5 5.2H11M6 8.2H11M2.5 11.2H11" />
);

export const BoardGridIcon = createSvgIcon(
  <path d="M2.5 5.5H13.5M2.5 10.5H13.5M5.5 2.5V13.5M10.5 2.5V13.5" />
);

export const BoardEyeOffIcon = createSvgIcon(
  <>
    <path d="M2.2 2.2L13.8 13.8" />
    <path d="M6.6 6.7C6.1 7.2 6 8 6.4 8.7C6.8 9.4 7.6 9.6 8.3 9.3" />
    <path d="M4.1 4.4C2.9 5.3 2 6.6 1.6 8C2.6 11 5.1 12.8 8 12.8C9.3 12.8 10.5 12.4 11.5 11.7M6.3 3.4C6.8 3.3 7.4 3.2 8 3.2C10.9 3.2 13.4 5 14.4 8C14 9.1 13.4 10 12.7 10.7" />
  </>
);

export const BoardEyeRevealIcon = createSvgIcon(
  <>
    <path d="M1.6 8C2.7 5 5.2 3.2 8 3.2C10.8 3.2 13.3 5 14.4 8C13.3 11 10.8 12.8 8 12.8C5.2 12.8 2.7 11 1.6 8Z" />
    <circle cx="8" cy="8" r="2.2" />
  </>
);

export const BoardSpotlightIcon = createSvgIcon(
  <>
    <circle cx="8" cy="8" r="2.4" />
    <circle cx="8" cy="8" r="5.4" strokeDasharray="2.2 2" />
    <path d="M8 1.5V3M8 13V14.5M1.5 8H3M13 8H14.5" />
  </>
);

export const BoardFollowIcon = createSvgIcon(
  <>
    <circle cx="6.2" cy="5.4" r="2.2" />
    <path d="M2.4 13C2.4 10.9 4.1 9.4 6.2 9.4C8.3 9.4 10 10.9 10 13" />
    <path d="M10.5 6.8H14M14 6.8L12.2 5M14 6.8L12.2 8.6" />
  </>
);

export const BoardTrophyRankIcon = createSvgIcon(
  <>
    <path d="M5 2.6H11V6.8C11 8.5 9.7 9.8 8 9.8C6.3 9.8 5 8.5 5 6.8V2.6Z" />
    <path d="M5 4H3.2C3.2 6 4 6.8 5 7M11 4H12.8C12.8 6 12 6.8 11 7" />
    <path d="M8 9.8V12.8M5.4 12.8H10.6" />
  </>
);

export const BoardDocUploadIcon = createSvgIcon(
  <>
    <path d="M4 2.2H9.8L12.8 5.2V13.8H4V2.2Z" />
    <path d="M9.6 2.2V5.4H12.8" />
    <path d="M8.4 11.4V7.2M8.4 7.2L6.6 9M8.4 7.2L10.2 9" />
  </>
);

export const BoardLatexIcon = createSvgIcon(
  <>
    <path d="M12.5 3.2H4.2L8.4 8L4.2 12.8H12.5" />
  </>
);

export const BoardResourceStencilIcon = createSvgIcon(
  <>
    <rect x="2.2" y="2.2" width="4.8" height="4.8" rx="1" />
    <rect x="9" y="2.2" width="4.8" height="4.8" rx="1" />
    <rect x="2.2" y="9" width="4.8" height="4.8" rx="1" />
    <circle cx="11.4" cy="11.4" r="2.4" />
  </>
);

export const BoardPrintIcon = createSvgIcon(
  <>
    <path d="M4.5 5.2V2.5H11.5V5.2" />
    <rect x="2.2" y="5.2" width="11.6" height="5.6" rx="1.4" />
    <rect x="4.5" y="9.2" width="7" height="4.3" rx="0.8" />
    <circle cx="11.4" cy="7.4" r="0.6" fill="currentColor" />
  </>
);

export const BoardBreakoutUsersIcon = createSvgIcon(
  <>
    <circle cx="5.6" cy="5.5" r="2" />
    <circle cx="10.8" cy="6" r="1.7" />
    <path d="M2.2 12.8C2.2 10.8 3.7 9.4 5.6 9.4C7.5 9.4 9 10.8 9 12.8" />
    <path d="M9.4 9.7C10.9 9.5 13.4 10.3 13.6 12.8" />
  </>
);

export const BOARD_ICON_MAP: IconMap = {
  BoardSelectIcon,
  BoardHandIcon,
  BoardFrameIcon,
  BoardContainerIcon,
  BoardSwimlaneIcon,
  BoardStickyIcon,
  BoardShapeIcon,
  BoardConnectorIcon,
  BoardInkIcon,
  BoardMindmapIcon,
  BoardEntityCardIcon,
  BoardChartTableIcon,
  BoardCommentIcon,
  BoardMermaidIcon,
  BoardPlayTourIcon,
  BoardLaserIcon,
  BoardTimerIcon,
  BoardDownloadIcon,
  BoardInspectorIcon,
  BoardFitScreenIcon,
  BoardVoteThumbIcon,
  BoardPlusIcon,
  BoardTrashIcon,
  BoardAlignLeftIcon,
  BoardAlignCenterIcon,
  BoardAlignRightIcon,
  BoardGridIcon,
  BoardEyeOffIcon,
  BoardEyeRevealIcon,
  BoardSpotlightIcon,
  BoardFollowIcon,
  BoardTrophyRankIcon,
  BoardDocUploadIcon,
  BoardLatexIcon,
  BoardResourceStencilIcon,
  BoardPrintIcon,
  BoardBreakoutUsersIcon,
};
