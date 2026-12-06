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
  | 'form'
  | 'list'
  | 'pivot';

export type BasePivotAggregation = 'count' | 'sum' | 'avg' | 'min' | 'max';

export type BasePivotShowValuesAs =
  | 'normal'
  | 'percentOfGrandTotal'
  | 'percentOfRowTotal'
  | 'percentOfColumnTotal';

export type BasePivotDisplayMode = 'table' | 'chart' | 'chart-and-table';

export type BasePivotChartType = 'column' | 'bar' | 'line' | 'pie' | 'doughnut' | 'funnel';

export interface IBasePivotValueSpec {
  fieldId?: string;
  aggregation: BasePivotAggregation;
  label?: string;
  showValuesAs?: BasePivotShowValuesAs;
}

export interface IBasePivotViewConfig {
  rowFieldIds: string[];
  columnFieldIds: string[];
  valueSpecs: IBasePivotValueSpec[];
  displayMode: BasePivotDisplayMode;
  chartType?: BasePivotChartType;
  showGrandTotals?: boolean;
}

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
  visibleWhenConjunction?: BaseFilterConjunction;
  visibleWhen?: IBaseFilterRule[];
  conditionalRequired?: boolean;
}

export type IBaseFormFieldConfig = IBaseFormFieldItem;

export interface IBaseFormFieldRule {
  visibleWhenConjunction?: BaseFilterConjunction;
  visibleWhen?: IBaseFilterRule[];
  conditionalRequired?: boolean;
}

export interface IBaseFormConfig {
  title: string;
  description?: string;
  headerColor?: string;
  submitButtonText?: string;
  successMessage?: string;
  fields: IBaseFormFieldItem[];
  fieldRules?: Record<string, IBaseFormFieldRule>;
}

export interface IBaseDetailSection {
  id: string;
  title: string;
  collapsed?: boolean;
  fieldIds: string[];
}

export interface IBaseDetailLayout {
  columns?: 1 | 2;
  sections?: IBaseDetailSection[];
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
  // Hierarchical List / Tree view options
  listParentFieldId?: string;
  listCollapsedRecordIds?: string[];
  listBadgeFieldIds?: string[];
  // Pivot cross-tab & chart view options
  pivotConfig?: IBasePivotViewConfig;
  // Custom record detail drawer layout override
  detailLayout?: IBaseDetailLayout;
}

export interface IBaseRecordCommentReply {
  id: string;
  author: string;
  authorId?: string;
  text: string;
  createdAt: string;
}

export interface IBaseRecordComment {
  id: string;
  recordId: string;
  tableId: string;
  author: string;
  authorId?: string;
  text: string;
  mentions?: string[];
  resolved?: boolean;
  createdAt: string;
  replies: IBaseRecordCommentReply[];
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
  detailLayout?: IBaseDetailLayout;
  recordComments?: Record<string, IBaseRecordComment[]>;
}

export type BaseDashboardChartType =
  | 'kpi'
  | 'bar'
  | 'line'
  | 'pie'
  | 'doughnut'
  | 'funnel'
  | 'scatter'
  | 'pivotChart'
  | 'tableFilter'
  | 'text'
  | 'image'
  | 'formulaShape';

export type BaseDashboardAggregation = 'count' | 'sum' | 'avg' | 'min' | 'max';

export interface IBaseDashboardWidgetLayout {
  column: number;
  row: number;
  columnSpan: number;
  rowSpan: number;
}

export interface IBaseDashboardWidget {
  id: string;
  title: string;
  type: BaseDashboardChartType;
  tableId?: string;
  groupByFieldId?: string;
  xFieldId?: string;
  valueFieldId?: string;
  aggregation?: BaseDashboardAggregation;
  color?: string;
  widthSpan?: 1 | 2;
  layout?: IBaseDashboardWidgetLayout;
  subtitle?: string;
  // Pivot chart widget options
  pivotConfig?: Partial<IBasePivotViewConfig>;
  // Interactive global dashboard tableFilter options
  filterFieldId?: string;
  filterOperator?: 'is' | 'contains';
  selectedFilterValue?: string;
  // Rich markdown text widget options
  markdownContent?: string;
  // Image widget options
  imageUrl?: string;
  objectFit?: 'contain' | 'cover';
  // Table-level aggregate formula widget options (e.g. SUM({立项预算}) or COUNTIF({任务状态}, "已完成"))
  formulaExpression?: string;
}

export interface IBaseDashboard {
  id: string;
  name: string;
  widgets: IBaseDashboardWidget[];
}

export type BaseAutomationTriggerType =
  | 'recordCreated'
  | 'recordUpdated'
  | 'fieldChanged'
  | 'conditionMatched'
  | 'scheduled'
  | 'webhookReceived'
  | 'fieldMatches';

export type BaseAutomationStepType =
  | 'updateRecord'
  | 'createLinkedRecord'
  | 'evaluateTransform'
  | 'ifElse'
  | 'loopRecords'
  | 'httpWebhook'
  | 'notify';

export type BaseAutomationActionType = BaseAutomationStepType | 'webhook';

export interface IBaseAutomationStep {
  id: string;
  type: BaseAutomationStepType;
  name?: string;
  /** For 'updateRecord': map of fieldId or fieldName -> static value or `{字段名}` / `=FORMULA` */
  fieldUpdates?: Record<string, BaseCellValue>;
  /** For 'createLinkedRecord' */
  targetTableId?: string;
  linkBackFieldId?: string;
  recordCells?: Record<string, BaseCellValue>;
  /** For 'evaluateTransform': deterministic formula/aggregate derived variable expressions */
  expressions?: Record<string, string>;
  /** For 'evaluateTransform': optional mapping of target fieldId/fieldName -> variable name or template */
  targetFields?: Record<string, string>;
  /** For 'evaluateTransform': optional tableId for table-level aggregate functions */
  aggregateTableId?: string;
  /** For 'ifElse' */
  conditionConjunction?: BaseFilterConjunction;
  conditions?: IBaseFilterRule[];
  thenSteps?: IBaseAutomationStep[];
  elseSteps?: IBaseAutomationStep[];
  /** For 'loopRecords' */
  loopTableId?: string;
  loopConditionConjunction?: BaseFilterConjunction;
  loopConditions?: IBaseFilterRule[];
  loopSteps?: IBaseAutomationStep[];
  /** For 'httpWebhook' */
  webhookUrl?: string;
  webhookMethod?: 'GET' | 'POST' | 'PUT' | 'PATCH' | 'DELETE';
  webhookHeaders?: Record<string, string>;
  webhookBodyTemplate?: unknown;
  /** For 'notify' */
  notifyChannel?: string;
  notifyMessage?: string;
}

export interface IBaseAutomationRule {
  id: string;
  name: string;
  description?: string;
  tableId: string;
  enabled: boolean;
  trigger: BaseAutomationTriggerType;
  triggerFieldIds?: string[];
  /** Backward-compatible single field trigger */
  triggerFieldId?: string;
  triggerValue?: unknown;
  conditionConjunction?: BaseFilterConjunction;
  conditions?: IBaseFilterRule[];
  scheduleCron?: string;
  steps?: IBaseAutomationStep[];
  /** Backward-compatible legacy single action */
  action?: BaseAutomationActionType;
  actionConfig?: Record<string, unknown>;
}

export interface IBaseQueuedWebhook {
  id: string;
  ruleId: string;
  ruleName: string;
  url: string;
  method: string;
  headers?: Record<string, string>;
  body: unknown;
  timestamp: string;
}

export interface IBaseAutomationRunLog {
  id: string;
  ruleId: string;
  ruleName: string;
  tableId?: string;
  recordId?: string;
  trigger?: BaseAutomationTriggerType | 'manual';
  status: 'success' | 'skipped' | 'error';
  executedSteps: number;
  timestamp: string;
  summary: string;
  queuedWebhooks?: IBaseQueuedWebhook[];
}

export interface IBaseRowAccessRule {
  id: string;
  tableId: string;
  roles?: string[];
  userIds?: string[];
  allowAllRecords?: boolean;
  ownerFieldId?: string;
  filterConjunction?: BaseFilterConjunction;
  filters?: IBaseFilterRule[];
  restrictedFieldIds?: string[];
  maskMode?: 'mask' | 'hide';
  maskValue?: BaseCellValue;
}

export interface IBaseSyncMapping {
  sourceKeyField?: string;
  targetKeyField?: string;
  fieldMap?: Record<string, string>;
  sourceFilters?: IBaseFilterRule[];
  conflictStrategy?: 'latestWins' | 'sourceWins' | 'targetWins';
  syncTimestamp?: string;
}

export interface IBaseViewShareConfig {
  id: string;
  tableId: string;
  viewId: string;
  readOnly: true;
  allowSubmitForm?: boolean;
  allowExportCsv?: boolean;
  password?: string;
  allowedEmailDomains?: string[];
  expiresAt?: string;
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
  automationLogs?: IBaseAutomationRunLog[];
  queuedWebhooks?: IBaseQueuedWebhook[];
  collaborators?: IBasePerson[];
  accessRules?: IBaseRowAccessRule[];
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
