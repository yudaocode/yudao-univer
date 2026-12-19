export const UNIVER_BASE_SCHEMA = 'univer.base.unit.v1';
export const UNIVER_BASE_SCHEMA_VERSION = 1;
export const BASE_HIERARCHY_MAX_LEVELS = 5;

export type BaseId = string;
export type TableId = string;
export type FieldId = string;
export type RecordId = string;
export type ViewId = string;

/**
 * Runtime enum-compatible constant object for Univer Bases field types.
 * Preserves full compatibility with both `BaseFieldType.Progress` and string literals (`'progress'`, `'percent'`, etc.).
 */
export const BaseFieldType = {
  Text: 'text',
  SingleSelect: 'singleSelect',
  MultiSelect: 'multiSelect',
  Person: 'person',
  Group: 'group',
  Date: 'date',
  Attachment: 'attachment',
  Number: 'number',
  Checkbox: 'checkbox',
  Link: 'link',
  Formula: 'formula',
  Numbering: 'numbering',
  Phone: 'phone',
  Email: 'email',
  Progress: 'progress',
  Currency: 'currency',
  Rating: 'rating',
  RecordLink: 'recordLink',
  RecordId: 'recordId',
  CreatedBy: 'createdBy',
  UpdatedBy: 'updatedBy',
  CreatedAt: 'createdAt',
  UpdatedAt: 'updatedAt',
} as const;

// eslint-disable-next-line ts/no-namespace
export namespace BaseFieldType {
  export type Text = typeof BaseFieldType.Text;
  export type SingleSelect = typeof BaseFieldType.SingleSelect;
  export type MultiSelect = typeof BaseFieldType.MultiSelect;
  export type Person = typeof BaseFieldType.Person;
  export type Group = typeof BaseFieldType.Group;
  export type Date = typeof BaseFieldType.Date;
  export type Attachment = typeof BaseFieldType.Attachment;
  export type Number = typeof BaseFieldType.Number;
  export type Checkbox = typeof BaseFieldType.Checkbox;
  export type Link = typeof BaseFieldType.Link;
  export type Formula = typeof BaseFieldType.Formula;
  export type Numbering = typeof BaseFieldType.Numbering;
  export type Phone = typeof BaseFieldType.Phone;
  export type Email = typeof BaseFieldType.Email;
  export type Progress = typeof BaseFieldType.Progress;
  export type Currency = typeof BaseFieldType.Currency;
  export type Rating = typeof BaseFieldType.Rating;
  export type RecordLink = typeof BaseFieldType.RecordLink;
  export type RecordId = typeof BaseFieldType.RecordId;
  export type CreatedBy = typeof BaseFieldType.CreatedBy;
  export type UpdatedBy = typeof BaseFieldType.UpdatedBy;
  export type CreatedAt = typeof BaseFieldType.CreatedAt;
  export type UpdatedAt = typeof BaseFieldType.UpdatedAt;
}

export type BaseFieldType =
  | (typeof BaseFieldType)[keyof typeof BaseFieldType]
  // Extended & backward-compatible field types
  | 'url'
  | 'percent'
  | 'duration'
  | 'barcode'
  | 'button'
  | 'autoNumber'
  | 'createdTime'
  | 'lastModifiedTime'
  | 'lastModifiedBy'
  | 'lookup'
  | 'rollup'
  | 'count';

export const ALL_BASE_FIELD_TYPES: readonly BaseFieldType[] = [
  'text',
  'url',
  'email',
  'phone',
  'number',
  'currency',
  'percent',
  'progress',
  'date',
  'duration',
  'singleSelect',
  'multiSelect',
  'checkbox',
  'rating',
  'person',
  'group',
  'attachment',
  'barcode',
  'button',
  'autoNumber',
  'numbering',
  'recordId',
  'createdTime',
  'createdAt',
  'lastModifiedTime',
  'updatedAt',
  'createdBy',
  'lastModifiedBy',
  'updatedBy',
  'link',
  'recordLink',
  'lookup',
  'rollup',
  'count',
  'formula',
] as const;

export const COMPUTED_BASE_FIELD_TYPES: ReadonlySet<BaseFieldType> = new Set<BaseFieldType>([
  'autoNumber',
  'numbering',
  'recordId',
  'createdTime',
  'createdAt',
  'lastModifiedTime',
  'updatedAt',
  'createdBy',
  'lastModifiedBy',
  'updatedBy',
  'lookup',
  'rollup',
  'count',
  'formula',
]);

export function isComputedBaseField(type: BaseFieldType): boolean {
  return COMPUTED_BASE_FIELD_TYPES.has(type);
}

export const BaseViewType = {
  Grid: 'grid',
  Kanban: 'kanban',
  Calendar: 'calendar',
  Gantt: 'gantt',
  Gallery: 'gallery',
  Pivot: 'pivot',
} as const;

// eslint-disable-next-line ts/no-namespace
export namespace BaseViewType {
  export type Grid = typeof BaseViewType.Grid;
  export type Kanban = typeof BaseViewType.Kanban;
  export type Calendar = typeof BaseViewType.Calendar;
  export type Gantt = typeof BaseViewType.Gantt;
  export type Gallery = typeof BaseViewType.Gallery;
  export type Pivot = typeof BaseViewType.Pivot;
}

export type BaseViewType =
  | (typeof BaseViewType)[keyof typeof BaseViewType]
  | 'timeline'
  | 'form'
  | 'list';

export const BaseFieldKeyEnum = {
  Id: 'id',
  Name: 'name',
  Auto: 'auto',
} as const;

export type BaseFieldKeyEnum = (typeof BaseFieldKeyEnum)[keyof typeof BaseFieldKeyEnum];

export const BaseFilterConjunction = {
  AND: 'and',
  OR: 'or',
} as const;

export type BaseFilterConjunction =
  (typeof BaseFilterConjunction)[keyof typeof BaseFilterConjunction];

export const BaseFilterOperator = {
  IS: 'is',
  IS_NOT: 'isNot',
  CONTAINS: 'contains',
  NOT_CONTAINS: 'notContains',
  IS_EMPTY: 'isEmpty',
  IS_NOT_EMPTY: 'isNotEmpty',
  GREATER_THAN: 'greaterThan',
  GREATER_THAN_OR_EQUAL: 'greaterThanOrEqual',
  LESS_THAN: 'lessThan',
  LESS_THAN_OR_EQUAL: 'lessThanOrEqual',
  BEFORE: 'before',
  AFTER: 'after',
} as const;

export type BaseFilterOperator =
  | (typeof BaseFilterOperator)[keyof typeof BaseFilterOperator]
  | 'gt'
  | 'gte'
  | 'lt'
  | 'lte'
  | 'equals';

export const BaseSortDirection = {
  ASC: 'asc',
  DESC: 'desc',
} as const;

export type BaseSortDirection = (typeof BaseSortDirection)[keyof typeof BaseSortDirection];

export const BaseConditionalColorOperator = {
  IS: 'is',
  IS_NOT: 'isNot',
  CONTAINS: 'contains',
  NOT_CONTAINS: 'notContains',
  IS_EMPTY: 'isEmpty',
  IS_NOT_EMPTY: 'isNotEmpty',
  GREATER_THAN: 'greaterThan',
  LESS_THAN: 'lessThan',
  BEFORE: 'before',
  AFTER: 'after',
} as const;

export type BaseConditionalColorOperator =
  | (typeof BaseConditionalColorOperator)[keyof typeof BaseConditionalColorOperator]
  | BaseFilterOperator;

export const BaseConditionalColorTarget = {
  CELL: 'cell',
  ROW: 'row',
  COLUMN: 'column',
} as const;

export type BaseConditionalColorTarget =
  (typeof BaseConditionalColorTarget)[keyof typeof BaseConditionalColorTarget];

export const BaseConditionalDateMode = {
  EXACT: 'exact',
  TODAY: 'today',
  TOMORROW: 'tomorrow',
  YESTERDAY: 'yesterday',
  THIS_WEEK: 'thisWeek',
  LAST_WEEK: 'lastWeek',
  THIS_MONTH: 'thisMonth',
  LAST_MONTH: 'lastMonth',
  PAST_7_DAYS: 'past7',
  NEXT_7_DAYS: 'next7',
  PAST_30_DAYS: 'past30',
  NEXT_30_DAYS: 'next30',
} as const;

export type BaseConditionalDateMode =
  (typeof BaseConditionalDateMode)[keyof typeof BaseConditionalDateMode];

export const BaseEventSource = {
  UI: 'ui',
  Facade: 'facade',
  Remote: 'remote',
  Undo: 'undo',
  Redo: 'redo',
  Import: 'import',
} as const;

export type BaseEventSource = (typeof BaseEventSource)[keyof typeof BaseEventSource];

export const BaseHierarchyErrorCode = {
  InvalidField: 'invalidField',
  MissingRecord: 'missingRecord',
  SelfParent: 'selfParent',
  Cycle: 'cycle',
  MaxDepth: 'maxDepth',
  SortedView: 'sortedView',
} as const;

export type BaseHierarchyErrorCode =
  (typeof BaseHierarchyErrorCode)[keyof typeof BaseHierarchyErrorCode];

export class BaseHierarchyError extends Error {
  readonly code: BaseHierarchyErrorCode;

  constructor(code: BaseHierarchyErrorCode, message?: string) {
    super(message ?? `[UniverBases] Hierarchy error (${code})`);
    this.name = 'BaseHierarchyError';
    this.code = code;
    Object.setPrototypeOf(this, BaseHierarchyError.prototype);
  }
}

export const BaseHierarchyInvalidReason = {
  MissingParent: 'missingParent',
  SelfParent: 'selfParent',
  Cycle: 'cycle',
  MaxDepth: 'maxDepth',
} as const;

export type BaseHierarchyInvalidReason =
  (typeof BaseHierarchyInvalidReason)[keyof typeof BaseHierarchyInvalidReason];

export const BaseRecordLinkRole = {
  Parent: 'parent',
} as const;

export type BaseRecordLinkRole = (typeof BaseRecordLinkRole)[keyof typeof BaseRecordLinkRole];

export const ExchangeFormat = {
  XLSX: 'xlsx',
  CSV: 'csv',
  TSV: 'tsv',
} as const;

export type ExchangeFormat = (typeof ExchangeFormat)[keyof typeof ExchangeFormat];

export const ExchangeBaseImportMode = {
  AUTO: 'auto',
  TABLES: 'tables',
  SHEETS: 'sheets',
  HYBRID: 'hybrid',
} as const;

export type ExchangeBaseImportMode =
  (typeof ExchangeBaseImportMode)[keyof typeof ExchangeBaseImportMode];

export const ExchangeBaseExportMode = {
  TABLES: 'tables',
  RANGES: 'ranges',
} as const;

export type ExchangeBaseExportMode =
  (typeof ExchangeBaseExportMode)[keyof typeof ExchangeBaseExportMode];

export const ExchangeBaseFormulaPolicy = {
  CONVERT_THEN_VALUES: 'convertThenValues',
  FAIL: 'fail',
  VALUES: 'values',
  TEXT: 'text',
} as const;

export type ExchangeBaseFormulaPolicy =
  (typeof ExchangeBaseFormulaPolicy)[keyof typeof ExchangeBaseFormulaPolicy];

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
  avatar?: string;
}

export interface IBasePeopleOption {
  id: string;
  name: string;
  email?: string;
  avatar?: string;
  avatarColor?: string;
  department?: string;
}

export interface IBaseAttachment {
  id: string;
  name: string;
  size?: number;
  mimeType?: string;
  url?: string;
  width?: number;
  height?: number;
  sourceType?: string | number;
  source?: string;
  thumbnail?: string;
}

export interface IBaseHyperlinkValue {
  text?: string;
  url: string;
}

export interface IBaseFormulaExternalReference {
  qualifier: string;
  sourceUnitId: string;
  sourceUnitType?: number | string;
}

export type FieldConfig = Record<string, unknown>;

export interface IBaseFieldConfig {
  /** Options for `singleSelect` and `multiSelect` fields */
  options?: IBaseSelectOption[];
  /** Decimal precision for `number`, `currency`, `percent`, `rollup`, `formula` */
  precision?: number;
  /** Official decimal places config for `number` and `currency` */
  decimalPlaces?: number;
  /** Number or date display format pattern (e.g. `'#,##0.00'`, `'yyyy/mm/dd'`) */
  pattern?: string;
  numberFormat?: {
    type?: string;
    pattern?: string;
  };
  /** Currency symbol for `currency` fields (default `'¥'`) */
  currencySymbol?: string;
  /** Date format string (`'YYYY-MM-DD' | 'YYYY-MM-DD HH:mm' | 'YYYY/MM/DD'`) */
  dateFormat?: 'YYYY-MM-DD' | 'YYYY-MM-DD HH:mm' | 'YYYY/MM/DD' | string;
  includeTime?: boolean;
  hourCycle?: 'h12' | 'h24';
  /** Duration display format (`'h:mm' | 'h:mm:ss' | 'd:h:mm'`) */
  durationFormat?: 'h:mm' | 'h:mm:ss' | 'd:h:mm';
  /** Rating bounds */
  min?: number;
  max?: number;
  /** Max rating stars for `rating` fields (default `5`) */
  maxRating?: number;
  /** Progress range bounds (default `0..100`) */
  start?: number;
  end?: number;
  /** Barcode symbology for `barcode` fields */
  barcodeFormat?: 'CODE128' | 'EAN13' | 'QR';
  /** Action button config for `button` fields */
  buttonLabel?: string;
  buttonStyle?: 'primary' | 'default' | 'success' | 'warning';
  buttonActionType?: 'url' | 'webhook' | 'toast';
  buttonUrlTemplate?: string;
  /** Cross-table relation config for `link` / `recordLink` fields */
  linkedTableId?: string;
  targetTableId?: string;
  symmetricFieldId?: string;
  allowMultiple?: boolean;
  multiple?: boolean;
  displayFieldId?: string;
  pickerFieldIds?: string[];
  role?: BaseRecordLinkRole;
  relationRole?: BaseRecordLinkRole;
  allowSymmetric?: boolean;
  /** Person / Group provider */
  provider?: string;
  /** Computed relation config for `lookup`, `rollup`, and `count` fields */
  linkFieldId?: string;
  lookupFieldId?: string;
  rollupFunction?: BaseRollupFunction;
  /** Formula expression for `formula` fields, e.g. `{单价} * {数量}` or `=ROUND(...)` */
  formula?: string;
  externalReferences?: IBaseFormulaExternalReference[];
  [key: string]: unknown;
}

export type BasePrimitiveCellValue = string | number | boolean;

export type BaseCellPrimitiveValue = string | number | boolean | null;

export interface IBaseCellData {
  v?: BaseCellPrimitiveValue;
  t?: number | null;
  p?: Record<string, unknown> | null;
  f?: string | null;
  si?: string | null;
}

export type BaseCellMatrix = Record<number, Record<number, IBaseCellData>>;

export interface IBaseResources {
  multiValueSets?: Record<string, string[]>;
  memberSets?: Record<string, string[]>;
  attachmentSets?: Record<string, string[]>;
  attachments?: Record<string, Record<string, unknown>>;
}

export type BaseCellValue =
  | string
  | number
  | boolean
  | string[]
  | number[]
  | boolean[]
  | IBasePerson
  | IBasePerson[]
  | IBaseAttachment[]
  | IBaseHyperlinkValue
  | Record<string, unknown>
  | Record<string, unknown>[]
  | null
  | undefined;

export interface IBaseField {
  id: string;
  name: string;
  type: BaseFieldType;
  isPrimary?: boolean;
  width?: number;
  hidden?: boolean;
  required?: boolean;
  description?: string;
  defaultValue?: BaseCellValue;
  system?: boolean;
  readonly?: boolean;
  config?: IBaseFieldConfig;
}

export type IFieldSnapshot = IBaseField;

export interface IBaseRecord {
  id: string;
  cells: Record<string, BaseCellValue>;
  values?: Record<string, BaseCellValue>;
  orderKey?: string;
  createdAt?: number;
  updatedAt?: number;
  createdTime: string;
  lastModifiedTime: string;
  createdBy?: string;
  lastModifiedBy?: string;
  updatedBy?: string;
  autoNumber?: number;
}

export interface IRecordSnapshot {
  id: RecordId;
  values: Record<FieldId, BaseCellValue>;
  orderKey: string;
  createdAt: number;
  updatedAt: number;
  createdBy?: string;
  updatedBy?: string;
  cells?: Record<FieldId, BaseCellValue>;
  createdTime?: string;
  lastModifiedTime?: string;
  lastModifiedBy?: string;
  autoNumber?: number;
}

export type BasePivotAggregation = 'count' | 'sum' | 'avg' | 'min' | 'max';

export type BasePivotShowValuesAs =
  | 'normal'
  | 'percentOfGrandTotal'
  | 'percentOfRowTotal'
  | 'percentOfColumnTotal';

export type BasePivotDisplayMode = 'table' | 'chart' | 'chart-and-table';
export type BasePivotViewDisplayMode = BasePivotDisplayMode;

export type BasePivotChartType = 'column' | 'bar' | 'line' | 'pie' | 'doughnut' | 'funnel';

export interface IBasePivotChartConfig {
  type?: BasePivotChartType | string | number;
  title?: string | { text?: string; visible?: boolean };
  subtitle?: string | { text?: string; visible?: boolean };
  legend?: Record<string, unknown>;
  theme?: string;
  palette?: string[];
  appearance?: Record<string, unknown>;
  [key: string]: unknown;
}

export interface IBasePivotValueSpec {
  fieldId?: string;
  aggregation: BasePivotAggregation;
  label?: string;
  showValuesAs?: BasePivotShowValuesAs;
}

export interface IBasePivotViewConfig extends IBaseViewCommonConfig {
  rowFieldIds: string[];
  columnFieldIds: string[];
  valueSpecs: IBasePivotValueSpec[];
  displayMode: BasePivotDisplayMode;
  chartType?: BasePivotChartType;
  showGrandTotals?: boolean;
  chart?: IBasePivotChartConfig;
  pivot?: Partial<IBasePivotViewConfig> | Record<string, unknown>;
}

export interface IBaseFilterRule {
  id: string;
  fieldId: string;
  operator: BaseFilterOperator;
  value?: unknown;
  operand?: unknown;
}

export interface IFilterCondition {
  id?: string;
  fieldId: FieldId;
  operator: BaseFilterOperator;
  operand?: unknown;
  value?: unknown;
}

export interface IFilterConfig {
  conjunction?: BaseFilterConjunction;
  conditions?: IFilterCondition[];
  filters?: IFilterCondition[];
}

export interface IBaseSortRule {
  id: string;
  fieldId: string;
  direction: BaseSortDirection;
}

export interface ISortConfig {
  fieldId: FieldId;
  direction: BaseSortDirection;
  id?: string;
}

export interface IBaseGroupRule {
  fieldId: string;
  direction?: BaseSortDirection;
  hideEmptyGroup?: boolean;
  collapsedValues?: string[];
}

export type IGroupConfig = IBaseGroupRule;

export interface IBaseColorRule {
  id: string;
  fieldId: string;
  operator: BaseFilterOperator | BaseConditionalColorOperator;
  value?: unknown;
  operand?: unknown;
  target?: BaseConditionalColorTarget;
  dateMode?: BaseConditionalDateMode;
  color: string;
  label?: string;
}

export interface IBaseViewColorCondition {
  id: string;
  color: string;
  target?: BaseConditionalColorTarget;
  fieldId: FieldId;
  operator: BaseConditionalColorOperator;
  operand?: unknown;
  value?: unknown;
  dateMode?: BaseConditionalDateMode;
  enabled?: boolean;
  label?: string;
}

export interface IBaseConditionalColorRule extends IBaseViewColorCondition {
  target?: BaseConditionalColorTarget;
}

export interface IBaseConditionalColoringConfig {
  rules: IBaseConditionalColorRule[];
}

export interface IBaseViewCommonConfig {
  conditionalColoring?: IBaseConditionalColoringConfig | null;
}

export interface IViewFieldSetting {
  hidden?: boolean;
  visible?: boolean;
  width?: number;
  showInCard?: boolean;
  order?: number;
}

export interface IGridViewConfig extends IBaseViewCommonConfig {
  frozenFieldCount?: number;
  showRecordIndex?: boolean;
  rowHeight?: 'compact' | 'short' | 'medium' | 'tall' | 'extraTall';
}

export type KanbanCardLayoutMode = 'normal' | 'compose';

export interface ICardLayoutConfig {
  titleFieldId?: FieldId;
  coverFieldId?: FieldId | null;
  fieldIds: FieldId[];
}

export interface IKanbanFieldCardSetting {
  hidden?: boolean;
  order?: number;
}

export interface IKanbanColumnSetting {
  title?: string;
  color?: string;
  collapsed?: boolean;
}

export interface IKanbanViewConfig extends IBaseViewCommonConfig {
  groupFieldId?: FieldId;
  coverFieldId?: FieldId | null;
  cardLayout?: KanbanCardLayoutMode;
  showFieldNames?: boolean;
  fieldSettings?: Record<FieldId, IKanbanFieldCardSetting>;
  columnSettings?: Record<string, IKanbanColumnSetting>;
  card?: ICardLayoutConfig;
}

export interface ICalendarViewConfig extends IBaseViewCommonConfig {
  startDateFieldId?: FieldId;
  endDateFieldId?: FieldId;
  titleFieldId?: FieldId;
  colorFieldId?: FieldId;
  mode?: 'month' | 'week' | 'day';
  timeslotSize?: 'short' | 'medium' | 'long';
  timeZone?: 'local' | string;
  displayColor?:
    | { type: 'custom'; color: string }
    | { type: 'selectField'; fieldId: FieldId };
  fieldSettings?: Record<FieldId, { hidden?: boolean; order?: number }>;
}

export interface IGanttWorkingDaysConfig {
  weekdays: Array<1 | 2 | 3 | 4 | 5 | 6 | 7>;
  exceptions: Array<{
    id: string;
    date: number;
    name: string;
    type: 'off' | 'working';
  }>;
}

export interface IGanttViewConfig extends IBaseViewCommonConfig {
  startDateFieldId?: FieldId;
  endDateFieldId?: FieldId;
  titleFieldId?: FieldId;
  progressFieldId?: FieldId;
  dependencyFieldId?: FieldId;
  scale?: 'day' | 'week' | 'month' | 'quarter' | 'year';
  leftPaneWidth?: number;
  leftPaneCollapsed?: boolean;
  showTodayLine?: boolean;
  showWeekend?: boolean;
  displayColor?:
    | { type: 'custom'; color: string }
    | { type: 'selectField'; fieldId: FieldId }
    | { type: 'conditional'; rules: IBaseViewColorCondition[] };
  fieldSettings?: Record<FieldId, { hidden?: boolean; order?: number }>;
  workingDaysOnly?: boolean;
  workingDays?: IGanttWorkingDaysConfig;
}

export interface IBaseGanttViewConfig extends IGanttViewConfig {
  showPlanComparison?: boolean;
  planStartDateFieldId?: FieldId;
  planEndDateFieldId?: FieldId;
  planColor?: string;
  remainingColor?: string;
}

export interface IGalleryViewConfig extends IBaseViewCommonConfig {
  card?: ICardLayoutConfig;
  coverFieldId?: FieldId | null;
  cardLayout?: KanbanCardLayoutMode;
  showFieldNames?: boolean;
  fieldSettings?: Record<FieldId, IKanbanFieldCardSetting>;
  cardSize?: 'small' | 'medium' | 'large';
}

export type ViewSpecificConfig =
  | IGridViewConfig
  | IKanbanViewConfig
  | ICalendarViewConfig
  | IBaseGanttViewConfig
  | IGalleryViewConfig
  | IBasePivotViewConfig
  | (IBaseViewCommonConfig & Record<string, unknown>);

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

export type BaseGanttZoom = 'day' | 'week' | 'month' | 'quarter' | 'year';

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

export interface IBaseView<TConfig extends ViewSpecificConfig = ViewSpecificConfig> {
  id: string;
  tableId?: string;
  name: string;
  type: BaseViewType;
  description?: string;
  fieldOrder?: FieldId[];
  fieldSettings?: Record<FieldId, IViewFieldSetting>;
  filter?: IFilterConfig | null;
  sort?: ISortConfig[];
  group?: IGroupConfig[];
  config?: TConfig;
  filterConjunction?: BaseFilterConjunction;
  filters?: IBaseFilterRule[];
  sorts?: IBaseSortRule[];
  groups?: IBaseGroupRule[];
  colorRules?: IBaseColorRule[];
  hiddenFieldIds?: string[];
  summaryConfig?: Record<string, BaseSummaryType>;
  rowHeight?: 'compact' | 'short' | 'medium' | 'tall' | 'extraTall';
  searchQuery?: string;
  // Kanban view options
  kanbanGroupFieldId?: string;
  kanbanSumFieldId?: string;
  cardVisibleFieldIds?: string[];
  // Calendar view options
  calendarDateFieldId?: string;
  calendarEndDateFieldId?: string;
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

export type IViewSnapshot<TConfig extends ViewSpecificConfig = ViewSpecificConfig> =
  IBaseView<TConfig>;

export type IBasePivotViewSnapshot = IBaseView<IBasePivotViewConfig>;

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

export interface IBaseHierarchyChange {
  recordId: RecordId;
  fieldId?: FieldId;
  oldParentRecordId: RecordId | null;
  parentRecordId: RecordId | null;
}

export interface IBaseTable {
  id: string;
  name: string;
  formulaName?: string;
  icon?: string;
  description?: string;
  primaryFieldId: string;
  hierarchyFieldId?: string | null;
  hierarchyGeneration?: number;
  fieldOrder: string[];
  fields: Record<string, IBaseField>;
  recordOrder: string[];
  records: Record<string, IBaseRecord>;
  rowIndex?: Record<RecordId, number>;
  rowId?: Record<number, RecordId>;
  colIndex?: Record<FieldId, number>;
  colId?: Record<number, FieldId>;
  cellData?: BaseCellMatrix;
  resources?: IBaseResources;
  viewOrder: string[];
  views: Record<string, IBaseView>;
  activeViewId: string;
  nextAutoNumber?: number;
  detailLayout?: IBaseDetailLayout;
  recordComments?: Record<string, IBaseRecordComment[]>;
}

export type ITableSnapshot = IBaseTable;

export const BaseDashboardWidgetType = {
  PivotChart: 'pivotChart',
  TableFilter: 'tableFilter',
  Text: 'text',
  Image: 'image',
  FormulaShape: 'formulaShape',
  KPI: 'kpi',
  Bar: 'bar',
  Line: 'line',
  Pie: 'pie',
  Doughnut: 'doughnut',
  Funnel: 'funnel',
  Scatter: 'scatter',
} as const;

export type BaseDashboardWidgetType =
  (typeof BaseDashboardWidgetType)[keyof typeof BaseDashboardWidgetType];

export type BaseDashboardImageDisplayMode = 'contain' | 'cover';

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

export type IBaseDashboardLayout = IBaseDashboardWidgetLayout;

export interface IBaseDashboardWidgetAppearance {
  backgroundColor?: string;
  textColor?: string;
  alignment?: 'left' | 'center' | 'right';
}

export type IBaseDashboardTextAppearance = IBaseDashboardWidgetAppearance;
export type IBaseDashboardFormulaShapeAppearance = IBaseDashboardWidgetAppearance;

export interface IBaseFormulaShapeData {
  formula?: string;
  [key: string]: unknown;
}

export interface IBaseDashboardWidget {
  id: string;
  title?: string;
  type: BaseDashboardChartType | string;
  tableId?: string;
  pivotViewId?: string;
  groupByFieldId?: string;
  xFieldId?: string;
  valueFieldId?: string;
  aggregation?: BaseDashboardAggregation;
  color?: string;
  widthSpan?: 1 | 2;
  layout?: IBaseDashboardWidgetLayout;
  subtitle?: string;
  description?: string;
  // Pivot chart widget options
  pivotConfig?: Partial<IBasePivotViewConfig>;
  chart?: IBasePivotChartConfig;
  presentation?: Record<string, unknown>;
  // Interactive global dashboard tableFilter options
  filter?: IFilterConfig | null;
  filterFieldId?: string;
  filterOperator?: 'is' | 'contains';
  selectedFilterValue?: string;
  // Rich markdown / Doc Model text widget options
  markdownContent?: string;
  document?: {
    id?: string;
    body?: { dataStream?: string };
    documentStyle?: object;
  };
  appearance?: IBaseDashboardWidgetAppearance;
  // Image widget options
  imageUrl?: string;
  source?: string;
  sourceType?: string | number;
  alt?: string;
  displayMode?: 'contain' | 'cover';
  objectFit?: 'contain' | 'cover';
  // Table-level aggregate formula widget options
  formulaExpression?: string;
  shapeType?: string | number;
  shapeData?: IBaseFormulaShapeData;
}

export interface IBaseDashboard {
  id: string;
  name: string;
  widgets: IBaseDashboardWidget[];
  widgetOrder?: string[];
}

export interface IBaseDashboardSnapshot {
  id: string;
  name: string;
  widgets: Record<string, IBaseDashboardWidget>;
  widgetOrder: string[];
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

export type BaseUnitPermissionAction = number | string;

export interface IBaseObjectEditPolicy {
  edit: 'all' | 'owner' | 'members';
  collaborators?: unknown[];
  strategies?: unknown[];
}

export interface IBasePermissionsState {
  editable?: boolean;
  unitPoints?: Record<string, boolean>;
  objectEditable?: Record<string, boolean>;
  objectPolicies?: Record<string, IBaseObjectEditPolicy>;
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

export interface IBaseTableSchemaSnapshot {
  id: string;
  name: string;
  formulaName: string;
  description?: string;
  icon?: string;
  primaryFieldId: string;
  hierarchyFieldId: string;
  fieldOrder: string[];
  fields: Record<string, IBaseField>;
  viewOrder: string[];
  views: Record<string, IBaseView>;
  recordCount: number;
}

export interface IBaseSchemaSnapshot {
  id: string;
  name: string;
  schemaVersion: number;
  tableOrder: string[];
  tables: Record<string, IBaseTableSchemaSnapshot>;
  externalReferences?: Record<string, IBaseFormulaExternalReference[]>;
}

export interface IBaseUnitData {
  schema?: string;
  schemaVersion: number;
  id: string;
  name: string;
  rev: number;
  appVersion?: string;
  locale?: string;
  createdAt?: number;
  updatedAt?: number;
  createdBy?: string;
  resources?: unknown;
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
  permissions?: IBasePermissionsState;
  permissionsState?: IBasePermissionsState;
  externalReferences?: Record<string, IBaseFormulaExternalReference[]>;
  metadata?: Record<string, unknown>;
}

export type IBaseSnapshot = IBaseUnitData;

export function getBaseTablePermissionObjectId(
  unitOrTableId: string,
  tableId?: string
): string {
  const tid = tableId ?? unitOrTableId;
  return `base-object:table:${tid}`;
}

export function getBaseFieldPermissionObjectId(
  firstId: string,
  secondId?: string,
  thirdId?: string
): string {
  if (thirdId) return `base-object:field:${secondId}:${thirdId}`;
  return secondId
    ? `base-object:field:${firstId}:${secondId}`
    : `base-object:field:${firstId}`;
}

export function getBaseRecordPermissionObjectId(
  firstId: string,
  secondId?: string,
  thirdId?: string
): string {
  if (thirdId) return `base-object:record:${secondId}:${thirdId}`;
  return secondId
    ? `base-object:record:${firstId}:${secondId}`
    : `base-object:record:${firstId}`;
}

export function getBaseViewPermissionObjectId(
  firstId: string,
  secondId?: string,
  thirdId?: string
): string {
  if (thirdId) return `base-object:view:${secondId}:${thirdId}`;
  return secondId
    ? `base-object:view:${firstId}:${secondId}`
    : `base-object:view:${firstId}`;
}

export function getBaseDashboardPermissionObjectId(
  unitOrDashboardId: string,
  dashboardId?: string
): string {
  const did = dashboardId ?? unitOrDashboardId;
  return `base-object:dashboard:${did}`;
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
