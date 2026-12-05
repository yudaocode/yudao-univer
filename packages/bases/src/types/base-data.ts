export const UNIVER_BASE_SCHEMA = 'univer.base.unit.v1';
export const UNIVER_BASE_SCHEMA_VERSION = 1;

/**
 * Complete set of field types supported by Univer Bases:
 * - Basic & Rich (17): text, url, email, phone, number, currency, percent, date, duration,
 *   singleSelect, multiSelect, checkbox, rating, person, attachment, barcode, button
 * - System Auto (5): autoNumber, createdTime, lastModifiedTime, createdBy, lastModifiedBy
 * - Relational & Computed (5): link, lookup, rollup, count, formula
 */
export type BaseFieldType =
  // Basic & Rich
  | 'text'
  | 'url'
  | 'email'
  | 'phone'
  | 'number'
  | 'currency'
  | 'percent'
  | 'date'
  | 'duration'
  | 'singleSelect'
  | 'multiSelect'
  | 'checkbox'
  | 'rating'
  | 'person'
  | 'attachment'
  | 'barcode'
  | 'button'
  // System Auto
  | 'autoNumber'
  | 'createdTime'
  | 'lastModifiedTime'
  | 'createdBy'
  | 'lastModifiedBy'
  // Relational & Computed
  | 'link'
  | 'lookup'
  | 'rollup'
  | 'count'
  | 'formula';

export const ALL_BASE_FIELD_TYPES: readonly BaseFieldType[] = [
  'text',
  'url',
  'email',
  'phone',
  'number',
  'currency',
  'percent',
  'date',
  'duration',
  'singleSelect',
  'multiSelect',
  'checkbox',
  'rating',
  'person',
  'attachment',
  'barcode',
  'button',
  'autoNumber',
  'createdTime',
  'lastModifiedTime',
  'createdBy',
  'lastModifiedBy',
  'link',
  'lookup',
  'rollup',
  'count',
  'formula',
] as const;

export const COMPUTED_BASE_FIELD_TYPES: ReadonlySet<BaseFieldType> = new Set<BaseFieldType>([
  'autoNumber',
  'createdTime',
  'lastModifiedTime',
  'createdBy',
  'lastModifiedBy',
  'lookup',
  'rollup',
  'count',
  'formula',
]);

export function isComputedBaseField(type: BaseFieldType): boolean {
  return COMPUTED_BASE_FIELD_TYPES.has(type);
}

export type BaseRollupFunction =
  | 'sum'
  | 'avg'
  | 'min'
  | 'max'
  | 'count'
  | 'countValues'
  | 'values';

export interface IBaseSelectOption {
  id: string;
  name: string;
  color: string;
}

export interface IBasePerson {
  id: string;
  name: string;
  email?: string;
  department?: string;
  avatarColor?: string;
}

export interface IBaseAttachment {
  id: string;
  name: string;
  size?: number;
  mimeType?: string;
  url?: string;
}

export interface IBaseFieldConfig {
  /** Options for `singleSelect` and `multiSelect` fields */
  options?: IBaseSelectOption[];
  /** Decimal precision for `number`, `currency`, `percent`, `rollup`, `formula` */
  precision?: number;
  /** Currency symbol for `currency` fields (default `'¥'`) */
  currencySymbol?: string;
  /** Date format string (`'YYYY-MM-DD' | 'YYYY-MM-DD HH:mm' | 'YYYY/MM/DD'`) */
  dateFormat?: 'YYYY-MM-DD' | 'YYYY-MM-DD HH:mm' | 'YYYY/MM/DD';
  /** Duration display format (`'h:mm' | 'h:mm:ss' | 'd:h:mm'`) */
  durationFormat?: 'h:mm' | 'h:mm:ss' | 'd:h:mm';
  /** Max rating stars for `rating` fields (default `5`) */
  maxRating?: number;
  /** Barcode symbology for `barcode` fields */
  barcodeFormat?: 'CODE128' | 'EAN13' | 'QR';
  /** Action button config for `button` fields */
  buttonLabel?: string;
  buttonStyle?: 'primary' | 'default' | 'success' | 'warning';
  buttonActionType?: 'url' | 'webhook' | 'toast';
  buttonUrlTemplate?: string;
  /** Cross-table relation config for `link` fields */
  linkedTableId?: string;
  symmetricFieldId?: string;
  allowMultiple?: boolean;
  /** Computed relation config for `lookup`, `rollup`, and `count` fields */
  linkFieldId?: string;
  lookupFieldId?: string;
  rollupFunction?: BaseRollupFunction;
  /** Formula expression for `formula` fields, e.g. `{单价} * {数量}` */
  formula?: string;
}

export interface IBaseField {
  id: string;
  name: string;
  type: BaseFieldType;
  isPrimary?: boolean;
  width?: number;
  hidden?: boolean;
  required?: boolean;
  description?: string;
  config?: IBaseFieldConfig;
}

export type BaseCellValue =
  | string
  | number
  | boolean
  | string[]
  | IBasePerson[]
  | IBaseAttachment[]
  | null
  | undefined;

export interface IBaseRecord {
  id: string;
  cells: Record<string, BaseCellValue>;
  createdTime: string;
  lastModifiedTime: string;
  createdBy?: string;
  lastModifiedBy?: string;
  autoNumber?: number;
}

export type BaseViewType =
  | 'grid'
  | 'kanban'
  | 'calendar'
  | 'gallery'
  | 'gantt'
  | 'timeline'
  | 'form';

export type BaseFilterOperator =
  | 'is'
  | 'isNot'
  | 'contains'
  | 'notContains'
  | 'gt'
  | 'gte'
  | 'lt'
  | 'lte'
  | 'isEmpty'
  | 'isNotEmpty';

export type BaseFilterConjunction = 'and' | 'or';

export interface IBaseFilterRule {
  id: string;
  fieldId: string;
  operator: BaseFilterOperator;
  value?: unknown;
}

export interface IBaseSortRule {
  id: string;
  fieldId: string;
  direction: 'asc' | 'desc';
}

export interface IBaseGroupRule {
  fieldId: string;
  direction?: 'asc' | 'desc';
  collapsedValues?: string[];
}

export interface IBaseColorRule {
  id: string;
  fieldId: string;
  operator: BaseFilterOperator;
  value?: unknown;
  color: string;
  label?: string;
}

export type BaseSummaryType =
  | 'none'
  | 'count'
  | 'empty'
  | 'filled'
  | 'percentFilled'
  | 'sum'
  | 'avg'
  | 'min'
  | 'max';

export type BaseGanttZoom = 'day' | 'week' | 'month';

export interface IBaseFormFieldItem {
  fieldId: string;
  visible: boolean;
  required?: boolean;
  label?: string;
  placeholder?: string;
  helpText?: string;
}

export interface IBaseFormConfig {
  title: string;
  description?: string;
  headerColor?: string;
  submitButtonText?: string;
  successMessage?: string;
  fields: IBaseFormFieldItem[];
}

export interface IBaseView {
  id: string;
  name: string;
  type: BaseViewType;
  description?: string;
  filterConjunction?: BaseFilterConjunction;
  filters?: IBaseFilterRule[];
  sorts?: IBaseSortRule[];
  groups?: IBaseGroupRule[];
  colorRules?: IBaseColorRule[];
  hiddenFieldIds?: string[];
  summaryConfig?: Record<string, BaseSummaryType>;
  rowHeight?: 'compact' | 'medium' | 'tall';
  searchQuery?: string;
  // Kanban view options
  kanbanGroupFieldId?: string;
  kanbanSumFieldId?: string;
  cardVisibleFieldIds?: string[];
  // Calendar view options
  calendarDateFieldId?: string;
  calendarColorFieldId?: string;
  // Gallery view options
  galleryCoverFieldId?: string;
  galleryAccentColor?: string;
  // Gantt & Timeline view options
  ganttStartDateFieldId?: string;
  ganttEndDateFieldId?: string;
  ganttProgressFieldId?: string;
  ganttDependencyFieldId?: string;
  ganttGroupFieldId?: string;
  ganttZoom?: BaseGanttZoom;
  // Form view options
  formConfig?: IBaseFormConfig;
}

export interface IBaseTable {
  id: string;
  name: string;
  icon?: string;
  description?: string;
  primaryFieldId: string;
  fieldOrder: string[];
  fields: Record<string, IBaseField>;
  recordOrder: string[];
  records: Record<string, IBaseRecord>;
  viewOrder: string[];
  views: Record<string, IBaseView>;
  activeViewId: string;
  nextAutoNumber?: number;
}

export type BaseDashboardChartType = 'kpi' | 'bar' | 'line' | 'pie' | 'doughnut';

export type BaseDashboardAggregation = 'count' | 'sum' | 'avg' | 'min' | 'max';

export interface IBaseDashboardWidget {
  id: string;
  title: string;
  type: BaseDashboardChartType;
  tableId: string;
  groupByFieldId?: string;
  valueFieldId?: string;
  aggregation: BaseDashboardAggregation;
  color?: string;
  widthSpan?: 1 | 2;
  subtitle?: string;
}

export interface IBaseDashboard {
  id: string;
  name: string;
  widgets: IBaseDashboardWidget[];
}

export interface IBaseAutomationRule {
  id: string;
  name: string;
  tableId: string;
  enabled: boolean;
  trigger: 'recordCreated' | 'recordUpdated' | 'fieldMatches';
  triggerFieldId?: string;
  triggerValue?: unknown;
  action: 'updateRecord' | 'notify' | 'webhook';
  actionConfig?: Record<string, unknown>;
}

export interface IBaseUnitData {
  schema?: string;
  schemaVersion?: number;
  id: string;
  name: string;
  rev: number;
  activeTableId: string;
  activeViewId: string;
  activeDashboardId?: string;
  workspaceMode?: 'table' | 'dashboard';
  tableOrder: string[];
  tables: Record<string, IBaseTable>;
  dashboards?: IBaseDashboard[];
  automations?: IBaseAutomationRule[];
  collaborators?: IBasePerson[];
  metadata?: Record<string, unknown>;
}

export const BASE_SELECT_PALETTE: readonly string[] = [
  '#2563eb',
  '#059669',
  '#d97706',
  '#dc2626',
  '#7c3aed',
  '#0891b2',
  '#db2777',
  '#4f46e5',
  '#65a30d',
  '#475569',
] as const;

export const BASE_ROW_COLOR_PALETTE: readonly { label: string; color: string }[] = [
  { label: '柔和蓝', color: '#eff6ff' },
  { label: '翠绿底', color: '#ecfdf5' },
  { label: '暖琥珀', color: '#fffbeb' },
  { label: '警示红', color: '#fef2f2' },
  { label: '优雅紫', color: '#f5f3ff' },
  { label: '青碧底', color: '#ecfeff' },
] as const;
