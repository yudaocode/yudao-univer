import type { IconMap, IIconProps } from '@univerjs/ui';
import type { BaseFieldType, BaseViewType } from '@yudaocode/univer-bases';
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
      style={{ flexShrink: 0, ...style }}
      onClick={onClick}
    >
      {children}
    </svg>
  );
}

export const BaseTableIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.8" strokeWidth="1.35" />
    <path d="M2 6H14M6.2 6V13.5" strokeWidth="1.3" />
  </>
);

export const BaseGridIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.5" strokeWidth="1.3" />
    <path d="M2 6.2H14M2 9.8H14M6.2 2.5V13.5M10.2 2.5V13.5" strokeWidth="1.2" />
  </>
);

export const BaseKanbanIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="3.2" height="10.5" rx="1" strokeWidth="1.25" />
    <rect x="6.4" y="2.5" width="3.2" height="7.5" rx="1" strokeWidth="1.25" />
    <rect x="10.8" y="2.5" width="3.2" height="9.2" rx="1" strokeWidth="1.25" />
  </>
);

export const BaseCalendarIcon = createSvgIcon(
  <>
    <rect x="2" y="3.2" width="12" height="10.5" rx="1.5" strokeWidth="1.3" />
    <path d="M5 1.8V4.2M11 1.8V4.2M2 6.5H14" strokeWidth="1.3" strokeLinecap="round" />
    <circle cx="5.5" cy="9.5" r="0.9" fill="currentColor" stroke="none" />
    <circle cx="8" cy="9.5" r="0.9" fill="currentColor" stroke="none" />
    <circle cx="10.5" cy="9.5" r="0.9" fill="currentColor" stroke="none" />
  </>
);

export const BaseGalleryIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="5.2" height="5" rx="1.1" strokeWidth="1.3" />
    <rect x="8.8" y="2.5" width="5.2" height="5" rx="1.1" strokeWidth="1.3" />
    <rect x="2" y="8.8" width="5.2" height="5" rx="1.1" strokeWidth="1.3" />
    <rect x="8.8" y="8.8" width="5.2" height="5" rx="1.1" strokeWidth="1.3" />
  </>
);

export const BaseGanttIcon = createSvgIcon(
  <>
    <path d="M2.5 4H7.5M5.5 8H11.5M8.5 12H13.5" strokeWidth="2" strokeLinecap="round" />
    <path d="M7.5 4H9V8M11.5 8H12.5V12" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
  </>
);

export const BaseTimelineIcon = createSvgIcon(
  <>
    <path d="M2 8H14" strokeWidth="1.3" strokeLinecap="round" />
    <circle cx="4.5" cy="8" r="1.6" fill="currentColor" stroke="none" />
    <circle cx="8.5" cy="8" r="1.6" fill="currentColor" stroke="none" />
    <circle cx="12.2" cy="8" r="1.6" fill="currentColor" stroke="none" />
    <path d="M4.5 4.2H7.5M8.5 11.8H12.5" strokeWidth="1.5" strokeLinecap="round" />
  </>
);

export const BaseFormIcon = createSvgIcon(
  <>
    <rect x="2.8" y="2" width="10.4" height="12" rx="1.5" strokeWidth="1.3" />
    <path d="M5.2 5.2H10.8M5.2 8H10.8M5.2 10.8H8.5" strokeWidth="1.3" strokeLinecap="round" />
  </>
);

export const BaseListIcon = createSvgIcon(
  <>
    <circle cx="3.2" cy="4" r="1" fill="currentColor" stroke="none" />
    <path d="M5.5 4H13.5" strokeWidth="1.35" strokeLinecap="round" />
    <path d="M3.2 5.5V12H5.5" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
    <path d="M3.2 8.2H5.5" strokeWidth="1.2" strokeLinecap="round" />
    <path d="M7.2 8.2H13.5M7.2 12H13.5" strokeWidth="1.35" strokeLinecap="round" />
  </>
);

export const BasePivotIcon = createSvgIcon(
  <>
    <rect x="2" y="2.2" width="12" height="11.6" rx="1.5" strokeWidth="1.3" />
    <path d="M2 6H14M6.2 2.2V13.8" strokeWidth="1.25" />
    <path d="M8.8 11.2C10.5 11.2 11.6 10 11.6 8.3" strokeWidth="1.25" strokeLinecap="round" />
    <path d="M10.2 8.9L11.6 7.7L12.8 9" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
  </>
);

export const BaseCommentIcon = createSvgIcon(
  <path
    d="M2.5 3.5C2.5 2.95 2.95 2.5 3.5 2.5H12.5C13.05 2.5 13.5 2.95 13.5 3.5V10C13.5 10.55 13.05 11 12.5 11H6.8L3.6 13.5V11H3.5C2.95 11 2.5 10.55 2.5 10V3.5Z"
    strokeWidth="1.3"
    strokeLinejoin="round"
  />
);

export const BasePrintIcon = createSvgIcon(
  <>
    <path d="M4.5 5V2.5H11.5V5" strokeWidth="1.3" strokeLinejoin="round" />
    <rect x="2.2" y="5" width="11.6" height="5.5" rx="1.2" strokeWidth="1.3" />
    <rect x="4.5" y="9" width="7" height="4.5" rx="0.8" fill="#ffffff" strokeWidth="1.25" />
  </>
);

export const BasePdfIcon = createSvgIcon(
  <>
    <path d="M3.5 2.2H9.8L12.8 5.2V13.8H3.5V2.2Z" strokeWidth="1.3" strokeLinejoin="round" />
    <path d="M9.5 2.2V5.4H12.8" strokeWidth="1.25" strokeLinejoin="round" />
    <path d="M5.5 9.2H10.5M5.5 11.4H8.8" strokeWidth="1.25" strokeLinecap="round" />
  </>
);

export const BaseSendIcon = createSvgIcon(
  <path
    d="M2.2 7.8L13.6 2.6L10.4 13.6L7.6 9.4L2.2 7.8Z"
    strokeWidth="1.3"
    strokeLinejoin="round"
  />
);

export const BaseBoltIcon = createSvgIcon(
  <path
    d="M8.8 1.8L3.6 8.6H7.8L7.2 14.2L12.4 7.4H8.2L8.8 1.8Z"
    strokeWidth="1.3"
    strokeLinejoin="round"
  />
);

export const BasePlayIcon = createSvgIcon(
  <path
    d="M4.5 3.2L12.5 8L4.5 12.8V3.2Z"
    strokeWidth="1.35"
    strokeLinejoin="round"
  />
);

export const BaseEditIcon = createSvgIcon(
  <path
    d="M10.8 2.6L13.4 5.2L5.6 13H3V10.4L10.8 2.6Z"
    strokeWidth="1.3"
    strokeLinejoin="round"
  />
);

export const BaseColumnsIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.5" strokeWidth="1.3" />
    <path d="M8 2.5V13.5" strokeWidth="1.3" />
  </>
);

export const BaseIndentIcon = createSvgIcon(
  <>
    <path d="M3 3.5H13M8 7.5H13M8 11.5H13" strokeWidth="1.35" strokeLinecap="round" />
    <path d="M2.8 6.5L5.6 9L2.8 11.5" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
  </>
);

export const BaseOutdentIcon = createSvgIcon(
  <>
    <path d="M3 3.5H13M8 7.5H13M8 11.5H13" strokeWidth="1.35" strokeLinecap="round" />
    <path d="M5.6 6.5L2.8 9L5.6 11.5" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
  </>
);

export const BaseDashboardIcon = createSvgIcon(
  <>
    <rect x="2" y="2.2" width="5.3" height="4.8" rx="1" strokeWidth="1.3" />
    <rect x="8.7" y="2.2" width="5.3" height="7.5" rx="1" strokeWidth="1.3" />
    <rect x="2" y="8.5" width="5.3" height="5.3" rx="1" strokeWidth="1.3" />
    <rect x="8.7" y="11.2" width="5.3" height="2.6" rx="0.8" strokeWidth="1.3" />
  </>
);

export const BasePlusIcon = createSvgIcon(
  <path d="M8 3V13M3 8H13" strokeWidth="1.5" strokeLinecap="round" />
);

export const BaseFilterIcon = createSvgIcon(
  <path d="M2.2 3.5H13.8L9.4 8.5V12.8L6.6 11.4V8.5L2.2 3.5Z" strokeWidth="1.3" strokeLinejoin="round" />
);

export const BaseSortIcon = createSvgIcon(
  <path d="M5 3V13M5 13L2.6 10.5M5 13L7.4 10.5M11 13V3M11 3L8.6 5.5M11 3L13.4 5.5" strokeWidth="1.3" strokeLinecap="round" strokeLinejoin="round" />
);

export const BaseGroupIcon = createSvgIcon(
  <>
    <rect x="2.2" y="3" width="11.6" height="4" rx="1" strokeWidth="1.3" />
    <rect x="4" y="9" width="9.8" height="4" rx="1" strokeWidth="1.3" />
  </>
);

export const BaseColorIcon = createSvgIcon(
  <>
    <circle cx="8" cy="8" r="5.5" strokeWidth="1.3" />
    <circle cx="6.2" cy="6.5" r="1" fill="currentColor" stroke="none" />
    <circle cx="9.8" cy="6.5" r="1" fill="currentColor" stroke="none" />
    <circle cx="8" cy="10" r="1" fill="currentColor" stroke="none" />
  </>
);

export const BaseSearchIcon = createSvgIcon(
  <>
    <circle cx="7.2" cy="7.2" r="4.4" strokeWidth="1.35" />
    <path d="M10.6 10.6L13.6 13.6" strokeWidth="1.4" strokeLinecap="round" />
  </>
);

export const BaseUploadIcon = createSvgIcon(
  <path d="M8 10.5V3M8 3L5.2 5.8M8 3L10.8 5.8M2.8 11.2V13H13.2V11.2" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
);

export const BaseDownloadIcon = createSvgIcon(
  <path d="M8 3V10.5M8 10.5L5.2 7.7M8 10.5L10.8 7.7M2.8 11.2V13H13.2V11.2" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
);

export const BaseInspectorIcon = createSvgIcon(
  <>
    <rect x="2" y="2.5" width="12" height="11" rx="1.5" strokeWidth="1.3" />
    <path d="M10 2.5V13.5" strokeWidth="1.3" />
  </>
);

export const BaseTrashIcon = createSvgIcon(
  <path d="M3 4.5H13M6 4.5V3H10V4.5M4.5 4.5L5.1 13H10.9L11.5 4.5" strokeWidth="1.3" strokeLinecap="round" strokeLinejoin="round" />
);

export const BaseCloseIcon = createSvgIcon(
  <path d="M4 4L12 12M12 4L4 12" strokeWidth="1.45" strokeLinecap="round" />
);

export const BaseChevronRightIcon = createSvgIcon(
  <path d="M6 3.5L10.5 8L6 12.5" strokeWidth="1.45" strokeLinecap="round" strokeLinejoin="round" />
);

export const BaseChevronLeftIcon = createSvgIcon(
  <path d="M10 3.5L5.5 8L10 12.5" strokeWidth="1.45" strokeLinecap="round" strokeLinejoin="round" />
);

export const BaseChevronDownIcon = createSvgIcon(
  <path d="M3.5 6L8 10.5L12.5 6" strokeWidth="1.45" strokeLinecap="round" strokeLinejoin="round" />
);

export const BaseExpandIcon = createSvgIcon(
  <path d="M9.5 2.5H13.5V6.5M13.5 2.5L9 7M6.5 13.5H2.5V9.5M2.5 13.5L7 9" strokeWidth="1.3" strokeLinecap="round" strokeLinejoin="round" />
);

export const BaseLinkIcon = createSvgIcon(
  <path d="M6.8 9.2L9.2 6.8M5.5 10.5L4.3 11.7C3.4 12.6 3.4 14 4.3 14.9C5.2 15.8 6.6 15.8 7.5 14.9L8.7 13.7M7.3 4.3L8.5 3.1C9.4 2.2 10.8 2.2 11.7 3.1C12.6 4 12.6 5.4 11.7 6.3L10.5 7.5" strokeWidth="1.3" strokeLinecap="round" />
);

export const BaseCheckIcon = createSvgIcon(
  <path d="M3.2 8.3L6.4 11.5L12.8 4.8" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
);

export const BaseStarSvg: React.FC<{ filled?: boolean; onClick?: () => void }> = ({
  filled,
  onClick,
}) => (
  <svg
    viewBox="0 0 16 16"
    width="14"
    height="14"
    fill={filled ? '#f59e0b' : 'none'}
    stroke={filled ? '#f59e0b' : '#cbd5e1'}
    strokeWidth="1.3"
    style={{ cursor: onClick ? 'pointer' : 'default', flexShrink: 0 }}
    onClick={onClick}
  >
    <path
      d="M8 2L9.8 5.7L13.9 6.3L10.9 9.2L11.6 13.3L8 11.4L4.4 13.3L5.1 9.2L2.1 6.3L6.2 5.7L8 2Z"
      strokeLinejoin="round"
    />
  </svg>
);

export const BaseViewTypeIcon: React.FC<{ type: BaseViewType | 'dashboard' }> = ({ type }) => {
  switch (type) {
    case 'list':
      return <BaseListIcon />;
    case 'kanban':
      return <BaseKanbanIcon />;
    case 'calendar':
      return <BaseCalendarIcon />;
    case 'gallery':
      return <BaseGalleryIcon />;
    case 'gantt':
      return <BaseGanttIcon />;
    case 'timeline':
      return <BaseTimelineIcon />;
    case 'form':
      return <BaseFormIcon />;
    case 'pivot':
      return <BasePivotIcon />;
    case 'dashboard':
      return <BaseDashboardIcon />;
    case 'grid':
    default:
      return <BaseGridIcon />;
  }
};

export const BaseFieldTypeIcon: React.FC<{ type: BaseFieldType }> = ({ type }) => {
  switch (type) {
    case 'number':
    case 'autoNumber':
    case 'numbering':
    case 'recordId':
    case 'count':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <path d="M5.5 2.5L4.2 13.5M11.8 2.5L10.5 13.5M2.5 6H13.5M2 10H13" strokeLinecap="round" />
        </svg>
      );
    case 'currency':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <path d="M4.5 3L8 7.5L11.5 3M8 7.5V13.5M5 8.5H11M5 11H11" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      );
    case 'percent':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <path d="M12.5 3.5L3.5 12.5" strokeLinecap="round" />
          <circle cx="5" cy="5" r="1.6" />
          <circle cx="11" cy="11" r="1.6" />
        </svg>
      );
    case 'progress':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <rect x="2" y="5.5" width="12" height="5" rx="2.5" />
          <rect x="3" y="6.5" width="6.5" height="3" rx="1.5" fill="currentColor" stroke="none" />
        </svg>
      );
    case 'date':
    case 'createdTime':
    case 'createdAt':
    case 'lastModifiedTime':
    case 'updatedAt':
    case 'duration':
      return <BaseCalendarIcon />;
    case 'singleSelect':
    case 'multiSelect':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <rect x="2" y="4.5" width="12" height="7" rx="3.5" />
          <path d="M9.5 7L11 8.5L12.5 7" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      );
    case 'checkbox':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <rect x="2.5" y="2.5" width="11" height="11" rx="2" />
          <path d="M5 8.2L7 10.2L11 5.8" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      );
    case 'rating':
      return <BaseStarSvg filled={false} />;
    case 'person':
    case 'group':
    case 'createdBy':
    case 'lastModifiedBy':
    case 'updatedBy':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <circle cx="8" cy="5.5" r="2.5" />
          <path d="M3.2 13.5C3.8 11 5.6 9.8 8 9.8C10.4 9.8 12.2 11 12.8 13.5" strokeLinecap="round" />
        </svg>
      );
    case 'link':
    case 'recordLink':
      return <BaseLinkIcon />;
    case 'lookup':
    case 'rollup':
      return <BaseSearchIcon />;
    case 'formula':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <path d="M9.5 2.5C7.8 2.5 7.2 3.5 7 5.2L6.2 11.5C6 12.8 5.3 13.5 4 13.5M4.5 7H9.5M10.5 9.5L13.5 13M13.5 9.5L10.5 13" strokeLinecap="round" />
        </svg>
      );
    case 'barcode':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <path d="M2.5 3V13M5 3V13M7.2 3V11M9.5 3V13M11.5 3V11M13.5 3V13" strokeLinecap="round" />
        </svg>
      );
    case 'url':
    case 'email':
    case 'phone':
    case 'attachment':
    case 'button':
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.35">
          <rect x="2.2" y="4" width="11.6" height="8" rx="2" />
          <path d="M5.5 8H10.5" strokeLinecap="round" />
        </svg>
      );
    case 'text':
    default:
      return (
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" strokeWidth="1.4">
          <path d="M3 3.5H13M8 3.5V12.8M5.5 12.8H10.5" strokeLinecap="round" />
        </svg>
      );
  }
};

export const BASE_ICON_MAP: IconMap = {
  BaseTableIcon,
  BaseGridIcon,
  BaseListIcon,
  BaseBoltIcon,
  BaseKanbanIcon,
  BaseCalendarIcon,
  BaseGalleryIcon,
  BaseGanttIcon,
  BaseTimelineIcon,
  BaseFormIcon,
  BasePivotIcon,
  BaseCommentIcon,
  BasePrintIcon,
  BasePdfIcon,
  BaseSendIcon,
  BaseDashboardIcon,
  BasePlusIcon,
  BaseFilterIcon,
  BaseSortIcon,
  BaseGroupIcon,
  BaseColorIcon,
  BaseSearchIcon,
  BaseUploadIcon,
  BaseDownloadIcon,
  BaseInspectorIcon,
};
