import type { ISdtListItem } from '@univerjs/core';

export const YUDAO_DOCS_TEMPLATE_RESOURCE = 'YUDAO_DOCS_TEMPLATE_RESOURCE';
export const DOC_DRAWING_PLUGIN_RESOURCE = 'DOC_DRAWING_PLUGIN';
export const YUDAO_DOCS_CALLOUTS = 'YUDAO_DOCS_CALLOUTS';
export const YUDAO_DOCS_CODE_BLOCKS = 'YUDAO_DOCS_CODE_BLOCKS';
export const YUDAO_DOCS_CHARTS = 'YUDAO_DOCS_CHARTS';
export const YUDAO_DOCS_FOOTNOTES = 'YUDAO_DOCS_FOOTNOTES';
export const YUDAO_DOCS_MINI_SHEETS = 'YUDAO_DOCS_MINI_SHEETS';
export const YUDAO_DOCS_REVISIONS = 'YUDAO_DOCS_REVISIONS';
export const YUDAO_DOCS_SMARTART = 'YUDAO_DOCS_SMARTART';
export const YUDAO_DOCS_LINE_NUMBERING = 'YUDAO_DOCS_LINE_NUMBERING';
export const YUDAO_DOCS_CAPTIONS = 'YUDAO_DOCS_CAPTIONS';
export const YUDAO_DOCS_CROSS_REFS = 'YUDAO_DOCS_CROSS_REFS';

/**
 * Document working mode:
 * - `design`: full template authoring (edit body, insert/delete SDT controls, bind datasets & row loops)
 * - `form`: interactive form filling (fill unlocked SDT controls & text)
 * - `view`: strict read-only preview (typing, pasting, deleting, undo/redo, and SDT popups all disabled)
 */
export type DocWorkMode = 'design' | 'form' | 'view';

export type DocEmptyRowStrategy = 'keep-blank' | 'remove' | 'placeholder';

/**
 * Structured Document Tag (SDT) control types aligned with `@univerjs/core` `ISdtCustomRange`
 * and structured enterprise form, contract, and clinical EMR control capabilities.
 */
export type DocSdtControlKind =
  | 'text'
  | 'richText'
  | 'date'
  | 'dateRange'
  | 'dropDownList'
  | 'comboBox'
  | 'checkbox'
  | 'radio'
  | 'multiSelect'
  | 'cascader'
  | 'number'
  | 'repeatingSection'
  | 'repeatingSectionItem'
  | 'docPartObj'
  | 'picture'
  | 'group'
  | 'signature';

export type InsertableSdtKind =
  | 'richText'
  | 'text'
  | 'checkbox'
  | 'date'
  | 'dropDownList'
  | 'comboBox'
  | 'picture'
  | 'group'
  | 'repeatingSection'
  | 'docPartObj'
  | Exclude<DocSdtControlKind, 'repeatingSectionItem'>;

export enum SdtType {
  RICH_TEXT = 'richText',
  TEXT = 'text',
  CHECKBOX = 'checkbox',
  DATE = 'date',
  DROP_DOWN_LIST = 'dropDownList',
  COMBO_BOX = 'comboBox',
  PICTURE = 'picture',
  GROUP = 'group',
  REPEATING_SECTION = 'repeatingSection',
  REPEATING_SECTION_ITEM = 'repeatingSectionItem',
  DOC_PART_OBJ = 'docPartObj',
}

export type DocSdtKind = DocSdtControlKind;
export type DocSdtType = DocSdtControlKind;

export type DocUnderlineStyle = 'single' | 'double' | 'dashed' | 'dotted' | 'wave';

export interface IDocSdtOptionItem {
  label: string;
  value: string;
}

export interface IDocCascaderNode {
  label: string;
  value: string;
  children?: IDocCascaderNode[];
}

export type DocSdtLockPolicy =
  | 'unlocked'
  | 'sdtLocked'
  | 'contentLocked'
  | 'sdtContentLocked';

/**
 * Visual chrome rendering mode for SDT controls (Chinese contract & clinical form style):
 * - `'highlight'`: colored background box (default)
 * - `'underline'`: classic Chinese contract fill-in-the-blank bottom border `_______` without colored background box
 * - `'brackets'`: wraps display text with `prefix` / `postfix` (e.g. `【...】` or `{...}`) without background fill
 * - `'clean'`: hides control chrome on print/export
 */
export type DocSdtVisualChrome = 'highlight' | 'underline' | 'brackets' | 'clean';

/**
 * Built-in Chinese & standard format validator presets enforced during `validateDocForm`.
 */
export type DocSdtValidatorPreset =
  | 'idCard'
  | 'mobile'
  | 'creditCode'
  | 'email'
  | 'postalCode'
  | 'regex';

/**
 * Automatic risk/alert keyword highlighting rule.
 * Example: highlight red `#fee2e2` when a contract clause contains `"违约"` / `"无限连带"`, or EMR contains `"危急"` / `"阳性"`.
 */
export interface IDocSdtHighlightRule {
  keyword: string;
  backgroundColor?: string;
  textColor?: string;
  level?: 'warning' | 'danger';
  message?: string;
}

export interface IDocSdtControlSpec {
  id: string;
  kind: DocSdtControlKind;
  alias: string;
  tag: string;
  /** Shared semantic concept identifier for group-level cascade rules */
  conceptId?: string;
  /** Whether the control shell is allowed to be deleted (`false` blocks deletion unless forced) */
  deletable?: boolean;
  /** Multi-level hierarchical options tree when `kind === 'cascader'` */
  cascaderOptions?: IDocCascaderNode[];
  /** Path separator when `kind === 'cascader'` (default `' / '`) */
  cascaderSeparator?: string;
  placeholder?: string;
  bindingPath?: string;
  required?: boolean;
  lock: DocSdtLockPolicy;
  checked?: boolean;
  dateFormat?: string;
  listItems?: ISdtListItem[];
  /** Risk keyword auto-alert highlight rules */
  highlightRules?: IDocSdtHighlightRule[];
  /** Conditional visibility expression evaluated during dataset fill or live SDT edits, e.g. `payMode==stage` or `amount>50000` */
  visibleIf?: string;
  /** Cross-control reactive formula expression, e.g. `=price * qty`, `=CNMONEY(totalAmount)`, `=ROUND(amount * 0.13, 2)` */
  computedExpr?: string;
  /** Minimum value when `kind === 'number'` */
  min?: number;
  /** Maximum value when `kind === 'number'` */
  max?: number;
  /** Zone protection tag */
  zoneLock?: 'editableZone' | 'lockedZone';
  /** Visual chrome rendering mode (`highlight | underline | brackets | clean`) */
  visualChrome?: DocSdtVisualChrome;
  /** Optional prefix prepended to control display text (e.g. `¥` or `【`) */
  prefix?: string;
  /** Optional postfix appended to control display text (e.g. `元` or `】`) */
  postfix?: string;
  /** Built-in format validator preset (`idCard | mobile | creditCode | email | postalCode | regex`) */
  validatorPreset?: DocSdtValidatorPreset;
  /** Custom regular expression pattern when `validatorPreset === 'regex'` or custom regex validation is needed */
  validatorPattern?: string;
  /** Custom validation failure message */
  validatorMessage?: string;
  /** Multi-party co-signing allowed role IDs (e.g. `['partyA']` vs `['partyB']` vs `['lawyer']`) */
  editableRoles?: string[];
  /** Repeating section item template text when `kind === 'repeatingSection'` (supports `${field}` and `#{#list.field}`) */
  templateText?: string;
  /** Repeating section item insertion/deletion lock (`SdtType.REPEATING_SECTION`) */
  repeatingSection?: {
    sectionTitle?: string;
    doNotAllowInsertDelete?: boolean;
  };
  /** Convenience boolean flag mirroring `repeatingSection.doNotAllowInsertDelete` */
  doNotAllowInsertDelete?: boolean;
  /** Building block / Document Part metadata when `kind === 'docPartObj'` */
  docPart?: {
    gallery?: string;
    category?: string;
    unique?: boolean;
  };
  /** Multi-option checkbox mark symbol ('check' or 'cross') */
  checkboxMarkType?: 'check' | 'cross';
  /** Option layout direction for multi-option `checkbox` / `radio` */
  layoutDirection?: 'row' | 'column';
  /** Concise `{ label, value }` option items (normalized alongside `listItems`) */
  options?: IDocSdtOptionItem[];
  /** Conditional prefix rendered ONLY when control value is non-empty */
  preText?: string;
  /** Conditional postfix rendered ONLY when control value is non-empty */
  postText?: string;
  /** Minimum blank underline width in points when empty */
  minWidthPt?: number;
  /** Pad blank underline to `minWidthPt` when empty */
  underlineBlank?: boolean;
  /** Block clipboard paste into this control */
  pasteDisabled?: boolean;
  /** Tooltip / helper hint displayed in popup & inspector */
  hint?: string;
  /** Enable inline arithmetic calculator keypad in canvas popup */
  calculatorEnabled?: boolean;
  /** String length bounds */
  minLength?: number;
  maxLength?: number;
  /** Numeric integer & decimal precision rules */
  integer?: boolean;
  precision?: number;
  /** ISO date bounds (`YYYY-MM-DD`) */
  minDate?: string;
  maxDate?: string;
  /** Multi-option checked count bounds */
  minChecked?: number;
  maxChecked?: number;
  /** Optional display dimensions in points for `'picture'` / `'signature'` controls */
  widthPt?: number;
  heightPt?: number;
  /** Highlight flag applied by `HighlightInvalidDocSdtCommand` */
  invalidHighlight?: boolean;
}

export type IDocSdtControlMeta = IDocSdtControlSpec;
export type IDocInsertSdtSpec = Partial<IDocSdtControlSpec> & { alias: string };

export interface IDocResolvedSdtControl extends IDocSdtControlSpec {
  startIndex: number;
  endIndex: number;
  displayText: string;
  value: string | boolean;
  showingPlaceholder: boolean;
  matchedHighlight?: IDocSdtHighlightRule;
  /** Header or footer story `segmentId` (`undefined` when in main `body`) */
  segmentId?: string;
}

export interface IDocFormValidationIssue {
  controlId: string;
  alias: string;
  tag: string;
  message: string;
}

export interface IDocRiskAlertItem {
  controlId: string;
  alias: string;
  tag: string;
  keyword: string;
  level: 'warning' | 'danger';
  message: string;
  value: string;
}

export interface IDocFormValidationResult {
  valid: boolean;
  issues: IDocFormValidationIssue[];
  riskAlerts: IDocRiskAlertItem[];
  values: Record<string, string | boolean>;
}

export interface IDocCatalogItem {
  id?: string;
  level: 1 | 2 | 3 | 4 | 5 | 6;
  title: string;
  startIndex: number;
  endIndex: number;
  paragraphId?: string;
  pageNo?: number;
  subCatalog?: IDocCatalogItem[];
}

export interface IDocVersionSnapshot {
  id: string;
  unitId: string;
  label: string;
  createdAt: string;
  summary?: string;
  snapshot: import('@univerjs/core').IDocumentData;
}

export interface IDocDatasetField {
  key: string;
  label: string;
  kind?: DocSdtControlKind;
  sampleValue?: string | boolean;
  options?: ISdtListItem[];
}

export interface IDocDatasetGroup {
  id: string;
  name: string;
  fields: IDocDatasetField[];
}

/**
 * Row-level detail table loop configuration persisted inside `IDocumentData.resources`.
 */
export interface IDocTableRowLoopConfig {
  tableId: string;
  rowIndex: number;
  /** Dataset list/set key, e.g. `items` or `销售明细` */
  listKey: string;
  /** Repeat row 0 across page breaks (`w:tblHeader`). Default: `true` */
  repeatHeaderRow?: boolean;
  /** Strategy when `data[listKey]` has 0 items. Default: `'keep-blank'` */
  emptyStrategy?: DocEmptyRowStrategy;
  /** Text displayed in cell 0 when `emptyStrategy === 'placeholder'` */
  emptyPlaceholderText?: string;
}

export type IDocTableRowLoop = IDocTableRowLoopConfig;

export interface IDocTableRowSummary {
  rowIndex: number;
  cellTexts: string[];
  loopConfig?: IDocTableRowLoopConfig;
}

export interface IDocTableSummary {
  tableId: string;
  startIndex: number;
  endIndex: number;
  rowCount: number;
  colCount: number;
  repeatHeaderRow: boolean;
  headerRowCount?: number;
  rows: IDocTableRowSummary[];
}

export type DocTrackRevisionType = 'insert' | 'delete';
export type DocTrackRevisionStatus = 'pending' | 'accepted' | 'rejected';

export interface IDocTrackRevision {
  id: string;
  type: DocTrackRevisionType;
  author: string;
  createdAt: string;
  /** Inclusive start index in `body.dataStream` */
  startIndex: number;
  /** Exclusive end index in `body.dataStream` (`startIndex + text.length`) */
  endIndex: number;
  text: string;
  status: DocTrackRevisionStatus;
}

export interface IDocVisibilityClause {
  id: string;
  visibleIf: string;
  /** Optional linked SDT control ID when the conditional clause is an SDT control */
  controlId?: string;
  /** Original template text/paragraph backup used to restore hidden clauses when `visibleIf` becomes true again */
  cachedTemplateText: string;
  /** Optional backed-up SDT spec when restoring a hidden SDT clause */
  cachedSdtSpec?: IDocSdtControlSpec;
  /** Optional backed-up SDT value when restoring a hidden SDT clause */
  cachedSdtValue?: string | boolean;
  /** Character offset anchor in `body.dataStream` where the clause resides / should be restored */
  anchorOffset?: number;
  /** Optional preceding SDT control ID for relative restoration ordering */
  afterControlId?: string;
  /** Whether the clause is currently visible in the document body */
  currentlyVisible?: boolean;
}

export type DocAiRiskSeverity = 'high' | 'medium' | 'low';

export interface IDocAiRiskFinding {
  id?: string;
  severity: DocAiRiskSeverity;
  clauseTitle: string;
  excerpt: string;
  suggestion: string;
  category?:
    | 'unilateral_termination'
    | 'unlimited_liability'
    | 'missing_jurisdiction'
    | 'excessive_penalty'
    | 'blank_required_sdt'
    | 'custom';
}

export interface IDocAiCopilotContext {
  unitId: string;
  snapshot: import('@univerjs/core').IDocumentData;
  formValues: Record<string, string | boolean>;
  defaultAudit: () => IDocAiRiskFinding[];
  defaultDraft: (prompt: string) => string;
}

export interface IDocAiCopilotAdapter {
  name?: string;
  auditContract?: (text: string, ctx: IDocAiCopilotContext) => Promise<IDocAiRiskFinding[]>;
  draftClause?: (prompt: string, ctx: IDocAiCopilotContext) => Promise<string>;
}

export type DocMedicalFormulaKind =
  | 'dentalQuadrant'
  | 'menstrualHistory'
  | 'pupilLightReflex'
  | 'visualAcuity'
  | 'mathFraction';

export interface IDocMedicalFormulaSpec {
  id?: string;
  kind: DocMedicalFormulaKind;
  // 1) Dental quadrant (`dentalQuadrant`) & general 4-quadrant fields
  upperLeft?: string;
  upperRight?: string;
  lowerLeft?: string;
  lowerRight?: string;
  // 2) Menstrual history (`menstrualHistory`)
  menarcheAge?: string | number;
  durationDays?: string | number;
  cycleDays?: string | number;
  lastPeriodOrMenopause?: string | number;
  // 3) Pupil light reflex / visual acuity (`pupilLightReflex` / `visualAcuity`)
  rightEye?: string;
  leftEye?: string;
  od?: string;
  os?: string;
  intraocularPressureRight?: string;
  intraocularPressureLeft?: string;
  lightReflexRight?: string;
  lightReflexLeft?: string;
  // 4) Mathematical fraction & script (`mathFraction`)
  numerator?: string;
  denominator?: string;
  prefix?: string;
  superscript?: string;
  subscript?: string;
  /** Optional accent stroke/text color (hex) */
  color?: string;
}

export interface IDocEmbeddedMedicalFormulaEntry {
  blockId: string;
  spec: IDocMedicalFormulaSpec;
  widthPt: number;
  heightPt: number;
  plainSummary: string;
}

export interface IDocCodeBlockSpec {
  id?: string;
  code: string;
  language?: string;
}

export interface IDocEmbeddedCodeBlockEntry {
  id: string;
  language: string;
  code: string;
  startIndex: number;
  endIndex: number;
}

export type DocBarcodeBlockKind = 'qrcode' | 'barcode';

export interface IDocBarcodeBlockSpec {
  id?: string;
  kind: DocBarcodeBlockKind;
  /** Static content text when no dataset binding expression resolves */
  value?: string;
  /** Optional dataset binding path or `${field}` expression (e.g. `contractNo` or `${contract.url}`) */
  bindingPath?: string;
  /** Optional caption shown underneath barcode/QR */
  label?: string;
  widthPt?: number;
  heightPt?: number;
}

export interface IDocEmbeddedBarcodeEntry {
  blockId: string;
  spec: IDocBarcodeBlockSpec;
  widthPt: number;
  heightPt: number;
}

export interface IDocDocumentStats {
  charCount: number;
  nonWhitespaceCharCount: number;
  cjkCharCount: number;
  wordCount: number;
  paragraphCount: number;
  tableCount: number;
  sdtTotalCount: number;
  sdtRequiredCount: number;
  sdtFilledRequiredCount: number;
  completionRate: number;
}

export interface IDocFieldDiffItem {
  key: string;
  alias: string;
  beforeValue: string | boolean | undefined;
  afterValue: string | boolean | undefined;
}

export interface IDocSnapshotDiffResult {
  fieldDiffs: IDocFieldDiffItem[];
  textChanged: boolean;
  addedLength: number;
  removedLength: number;
}

// ============================================================================
// v1.6.204 Deep Word Document & Typesetting Enhancement Types
// ============================================================================

export type DocCalloutPreset = 'info' | 'warning' | 'success' | 'danger' | 'neutral';

export interface IDocCalloutBlock {
  id: string;
  preset: DocCalloutPreset;
  title?: string;
  text: string;
  backgroundColor?: string;
  borderColor?: string;
  textColor?: string;
  startIndex?: number;
  endIndex?: number;
}

export type IDocInsertCalloutSpec = Omit<IDocCalloutBlock, 'id' | 'preset'> & {
  id?: string;
  preset?: DocCalloutPreset;
};

export interface IDocQuoteBlock {
  id: string;
  text: string;
  citation?: string;
  lineColor?: string;
  borderColor?: string;
  textColor?: string;
  startIndex?: number;
  endIndex?: number;
}

export type IDocInsertQuoteSpec = Omit<IDocQuoteBlock, 'id'> & {
  id?: string;
};

export interface IDocLatexFormulaSpec {
  id: string;
  latex: string;
  displayMode?: boolean;
  fontSize?: number;
  color?: string;
  widthPt?: number;
  heightPt?: number;
}

export interface IDocInsertLatexFormulaSpec {
  id?: string;
  latex: string;
  displayMode?: boolean;
  fontSize?: number;
  color?: string;
}

export interface IDocLatexRenderOptions {
  displayMode?: boolean;
  fontSize?: number;
  color?: string;
}

export interface IDocLatexRenderResult {
  svg: string;
  dataUri: string;
  widthPt: number;
  heightPt: number;
  plainSummary: string;
}

export type DocInlineFormulaFormat = 'number' | 'currency' | 'percent' | 'cnmoney';

export interface IDocInlineFormula {
  id: string;
  formula: string;
  format?: DocInlineFormulaFormat;
  decimals?: number;
  numberFormat?: string;
  rawValue?: number | string | boolean | null;
  value?: string;
  startIndex?: number;
  endIndex?: number;
}

export interface IDocInsertInlineFormulaSpec {
  id?: string;
  formula: string;
  format?: DocInlineFormulaFormat;
  decimals?: number;
  numberFormat?: string;
}

export type DocExternalSheetData =
  | Record<string, unknown>
  | unknown[][];

export type DocExternalUnitsMap = Record<
  string,
  Record<string, DocExternalSheetData> | unknown[][]
>;

export interface IDocFormulaExternalContext {
  externalUnits?: DocExternalUnitsMap;
  variables?: Record<string, unknown>;
  [key: string]: unknown;
}

export interface IDocInsertLiveFormulaOptions {
  id?: string;
  offset?: number;
  format?: DocInlineFormulaFormat;
  decimals?: number;
  numberFormat?: string;
  externalUnits?: DocExternalUnitsMap;
  variables?: Record<string, unknown>;
  externalContext?: IDocFormulaExternalContext;
}

export type DocEmbeddedChartType =
  | 'bar'
  | 'column'
  | 'horizontalBar'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'scatter'
  | 'radar'
  | 'combo'
  | 'funnel'
  | 'waterfall'
  | 'treemap'
  | 'sunburst'
  | 'histogram'
  | 'boxplot'
  | 'pareto'
  | 'candlestick'
  | 'sankey'
  | 'heatmap'
  | 'gauge'
  | 'bubble'
  | 'stackedColumn'
  | 'stackedBar'
  | 'stackedArea'
  | 'rose';

export interface IDocChartSeries {
  name: string;
  values: number[];
  color?: string;
}

export interface IDocEmbeddedChart {
  id?: string;
  title: string;
  chartType: DocEmbeddedChartType;
  categories: string[];
  labels?: string[];
  series: IDocChartSeries[];
  width?: number;
  height?: number;
  showLegend?: boolean;
}

export type DocEmbeddedShapeKind =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'diamond'
  | 'arrow'
  | 'arrowRight'
  | 'calloutBox'
  | 'line';

export interface IDocConnectorEndpointBinding {
  shapeId: string;
  siteIndex: number;
}

export interface IDocConnectorPoint {
  x: number;
  y: number;
}

export interface IDocConnectorArrowSpec {
  type: number | string;
  size?: number | string;
}

export interface IDocConnectorData {
  startConnect?: IDocConnectorEndpointBinding | null;
  endConnect?: IDocConnectorEndpointBinding | null;
  startPoint?: IDocConnectorPoint;
  endPoint?: IDocConnectorPoint;
  startArrow?: IDocConnectorArrowSpec;
  endArrow?: IDocConnectorArrowSpec;
}

export interface IDocShapeAdjustHandle {
  name: string;
  type: 'xy' | 'polar';
  value: number;
  min: number;
  max: number;
  x: number;
  y: number;
  gdRefX?: string;
  gdRefY?: string;
  gdRefAng?: string;
  gdRefR?: string;
}

export interface IDocShapeConnectionSite {
  index: number;
  side: 'top' | 'right' | 'bottom' | 'left' | 'topLeft' | 'topRight' | 'bottomRight' | 'bottomLeft';
  x: number;
  y: number;
  angle: number;
}

export interface IDocEmbeddedShape {
  id?: string;
  shapeType?: DocEmbeddedShapeKind;
  /** Exact OOXML / Facade preset shape type string (e.g. `'roundRect'`, `'straightConnector1'`, `'bentConnector3'`) */
  presetShapeType?: string;
  /** Alias for `shapeType` */
  kind?: DocEmbeddedShapeKind;
  /** Alias for `shapeType` */
  shape?: DocEmbeddedShapeKind;
  text?: string;
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  textColor?: string;
  width?: number;
  height?: number;
  isConnector?: boolean;
  adjustValues?: Record<string, number>;
  connectorData?: IDocConnectorData;
  startConnect?: IDocConnectorEndpointBinding | null;
  endConnect?: IDocConnectorEndpointBinding | null;
  startPoint?: IDocConnectorPoint;
  endPoint?: IDocConnectorPoint;
  startArrow?: IDocConnectorArrowSpec;
  endArrow?: IDocConnectorArrowSpec;
}

export interface IDocRepeatingSectionSpec {
  id?: string;
  alias: string;
  tag?: string;
  bindingPath: string;
  templateText: string;
  emptyText?: string;
}

export interface IDocBookmark {
  id: string;
  name: string;
  startOffset: number;
  endOffset: number;
}

export interface IDocInsertBookmarkSpec {
  id?: string;
  name: string;
  startOffset: number;
  endOffset: number;
}

export interface IDocTableOfContentsSpec {
  title?: string;
  maxLevel?: number;
  showPageNumbers?: boolean;
  rightAlignPageNumbers?: boolean;
  mode?: 'entireTable' | 'pageNumbersOnly';
}

export interface IDocTableOfContentsEntry {
  id: string;
  title: string;
  maxLevel: number;
  showPageNumbers?: boolean;
  rightAlignPageNumbers?: boolean;
  startIndex: number;
  endIndex: number;
}

// ============================================================================
// v1.6.204 Wave 2 Layout, Typography, SmartArt, Fields, Building Blocks & IO Types
// ============================================================================

export type DocHorizontalDividerStyle = 'single' | 'double' | 'dashed';

export interface IDocParagraphBorderShadingSpec {
  topBorder?: string;
  bottomBorder?: string;
  leftBorder?: string;
  rightBorder?: string;
  shadingFill?: string;
  paddingPt?: number;
}

export type DocTabStopAlignment = 'left' | 'center' | 'right' | 'decimal' | 'bar';
export type DocTabStopLeader = 'none' | 'dot' | 'hyphen' | 'underscore';

export interface IDocTabStop {
  positionPt: number;
  alignment: DocTabStopAlignment;
  leader?: DocTabStopLeader;
}

export interface IDocCollapsedHeadingSlice {
  dataStream: string;
  paragraphs: import('@univerjs/core').IParagraph[];
  sectionBreaks: import('@univerjs/core').ISectionBreak[];
  tables: NonNullable<import('@univerjs/core').IDocumentBody['tables']>;
  customRanges: import('@univerjs/core').ICustomRange[];
  customBlocks: NonNullable<import('@univerjs/core').IDocumentBody['customBlocks']>;
  textRuns: import('@univerjs/core').ITextRun[];
  tableSourceEntries?: Record<string, import('@univerjs/core').ITable>;
}

export interface IDocCollapsedHeadingEntry {
  id: string;
  paragraphId: string;
  paragraphIndex: number;
  level: number;
  title: string;
  hiddenCharCount: number;
  cachedSlice: IDocCollapsedHeadingSlice;
}

export interface IDocFindReplaceOptions {
  matchCase?: boolean;
  wholeWord?: boolean;
  useRegex?: boolean;
  /** Optional 0-based match index to replace only a single occurrence instead of all matches */
  replaceIndex?: number;
  /** Skip matches inside locked SDTs, readonly DocAreas, locked table cells, or disabled Titles */
  respectLocks?: boolean;
}

export interface IDocReadabilityStatistics {
  charCount: number;
  charCountNoSpaces: number;
  wordCount: number;
  cjkCharCount: number;
  paragraphCount: number;
  tableCount: number;
  estimatedReadingMinutes: number;
}

export interface IDocCustomGlossaryRule {
  wrong: string;
  preferred: string;
  message?: string;
}

export type DocCustomGlossaryInput = Record<string, string> | IDocCustomGlossaryRule[];

export interface IDocTermDiagnostic {
  type: 'spelling' | 'terminology' | 'inconsistency';
  term: string;
  suggestion: string;
  offset: number;
  message: string;
}

export type DocSectionBreakKind = 'nextPage' | 'continuous' | 'evenPage' | 'oddPage';

export interface IDocColumnGroupOptions {
  gapPt?: number;
  widthRatios?: number[];
  equalWidth?: boolean;
  separatorLine?: boolean;
}

export interface IDocColumnGroupConfig {
  columnCount: 2 | 3 | 4 | 5;
  gapPt: number;
  widthRatios: number[];
  equalWidth: boolean;
  separatorLine: boolean;
}

export interface IDocParagraphPaginationSpec {
  keepLines?: boolean;
  keepNext?: boolean;
  widowControl?: boolean;
  pageBreakBefore?: boolean;
}

export type DocPageBorderStyle = 'none' | 'single' | 'double' | 'dashed';
export type DocPageBorderScope = 'allPages' | 'firstPageOnly';

export interface IDocPageBorderConfig {
  color: string;
  widthPt: number;
  marginPt?: number;
  style?: DocPageBorderStyle;
  scope?: DocPageBorderScope;
}

export interface IDocPageBorderAndGutterConfig {
  borderStyle?: DocPageBorderStyle;
  borderColor?: string;
  borderWidthPt?: number;
  borderMarginPt?: number;
  scope?: DocPageBorderScope;
  gutterPt?: number;
  gutterPosition?: 'left' | 'top';
}

export interface IDocSignatureSealInput {
  signerName: string;
  reason?: string;
  location?: string;
  signedAt?: string;
}

export interface IDocSignatureSealMetadata {
  algorithm: 'SHA-512';
  signerName: string;
  reason: string;
  location: string;
  signedAt: string;
  digestHex: string;
}

export interface IDocSignatureVerificationResult {
  valid: boolean;
  signed: boolean;
  signerName?: string;
  reason?: string;
  location?: string;
  signedAt?: string;
  digestHex?: string;
  computedDigestHex: string;
  signature?: IDocSignatureSealMetadata;
  failureReason?: string;
}

export type DocWatermarkLayer = 'behind' | 'front';

export interface IDocPrintConfig {
  watermarkText?: string;
  watermarkGapPt?: number;
  watermarkLayer?: DocWatermarkLayer;
  watermarkColor?: string;
  watermarkOpacity?: number;
  watermarkFontSizePt?: number;
  watermarkRotationDeg?: number;
  watermarkRepeat?: boolean;
  imageWatermarkDataUrl?: string;
  imageWatermarkOpacity?: number;
  imageWatermarkRotationDeg?: number;
  imageWatermarkRepeat?: boolean;
  imageWatermarkGapPt?: number;
  includeComments?: boolean;
  redHeaderTitle?: string;
  showPageFooter?: boolean;
  showLineNumbers?: boolean;
  lineNumberStart?: number;
  lineNumberCountBy?: number;
  lineNumberStep?: number;
  lineNumberRestart?: 'newPage' | 'newSection' | 'continuous';
  straddleSealText?: string;
  signatureImageDataUrl?: string;
  printFieldsOnly?: boolean;
  pageBorder?: IDocPageBorderConfig;
  gutterPt?: number;
  gutterPosition?: 'left' | 'top';
  autoHyphenation?: boolean;
  pagelessMode?: boolean;
  pageNumberFormat?: string;
  pageNumberType?: 'arabic' | 'chinese';
  pageNumberAlign?: 'left' | 'center' | 'right';
  fromPageNo?: number;
  startPageNo?: number;
}

export type DocImageWrapType =
  | 'inline'
  | 'square'
  | 'tight'
  | 'through'
  | 'polygon'
  | 'topAndBottom'
  | 'behindText'
  | 'inFrontOfText';

export interface IDocImageCropSpec {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export interface IDocImageTransformSpec {
  crop?: IDocImageCropSpec;
  rotationDeg?: number;
  wrapType?: DocImageWrapType;
  posOffsetH?: number;
  posOffsetV?: number;
  alignH?: 'left' | 'center' | 'right' | 'inside' | 'outside';
  alignV?: 'top' | 'center' | 'bottom' | 'inside' | 'outside';
  relativeFromH?: string;
  relativeFromV?: string;
  distT?: number;
  distB?: number;
  distL?: number;
  distR?: number;
  behindDoc?: boolean;
  wrapText?: string;
}

export type DocSmartArtLayout = 'process' | 'hierarchy' | 'cycle' | 'list' | 'pyramid' | 'matrix';

export interface IDocSmartArtNode {
  id: string;
  label: string;
  subLabel?: string;
  /** Optional alias for `subLabel` */
  subtitle?: string;
  parentId?: string;
  /** Optional nested child nodes (normalized alongside `parentId`) */
  children?: IDocSmartArtNode[];
  /** Optional per-node accent hex color */
  color?: string;
}

export interface IDocSmartArtSpec {
  id?: string;
  title?: string;
  layout: DocSmartArtLayout;
  nodes: IDocSmartArtNode[];
  accentColor?: string;
  width?: number;
  height?: number;
}

export type IDocSmartArtConfig = IDocSmartArtSpec;

export type DocLineNumberRestart = 'continuous' | 'newPage' | 'newSection';

export interface IDocLineNumberingConfig {
  enabled: boolean;
  countBy?: number;
  start?: number;
  restart?: DocLineNumberRestart;
  distanceDxa?: number;
}

export interface IDocReviewerCopyInput {
  author: string;
  date?: string;
  doc: import('@univerjs/core').IDocumentData;
}

export interface IDocReviewerDocxInput {
  author: string;
  date?: string;
  bytes: Uint8Array;
}

export type DocFieldType =
  | 'PAGE'
  | 'NUMPAGES'
  | 'SECTIONPAGES'
  | 'DATE'
  | 'TIME'
  | 'AUTHOR'
  | 'FILENAME'
  | 'SEQ'
  | 'REF'
  | 'DOCPROPERTY'
  | 'COMPANY'
  | 'TITLE'
  | 'XE'
  | 'INDEX'
  | 'TA'
  | 'TOA'
  | 'CITATION'
  | 'BIBLIOGRAPHY';

export interface IDocFieldContext {
  page?: number;
  numPages?: number;
  date?: string;
  time?: string;
  author?: string;
  fileName?: string;
  company?: string;
  title?: string;
  customProperties?: Record<string, string | number | boolean>;
}

export interface IDocFieldEntry {
  id: string;
  fieldType: DocFieldType;
  instructionArgs?: string;
  instrText: string;
  value: string;
  sourceKind?: 'simple' | 'complex';
  preserveStyle?: boolean;
  segmentId?: string;
  startIndex?: number;
  endIndex?: number;
}

export type DocCaptionCategoryKey = 'figure' | 'table' | 'equation';
export type DocCaptionCategory = DocCaptionCategoryKey | '图' | '表' | '公式';

export interface IDocCaptionEntry {
  id: string;
  category: DocCaptionCategory;
  prefixLabel: string;
  seqNumber: number;
  /** Alias synchronized with `seqNumber` for backward compatibility */
  number: number;
  title: string;
  anchorIndex: number;
  fullText: string;
  bookmarkName: string;
  fieldId: string;
  startIndex?: number;
  endIndex?: number;
}

export type DocCrossRefDisplayMode = 'labelAndNumber' | 'fullCaption' | 'pageNumber';

export interface IDocCrossReference {
  id: string;
  targetCaptionId: string;
  displayMode: DocCrossRefDisplayMode;
  renderedText: string;
  anchorIndex: number;
  bookmarkName?: string;
  fieldId?: string;
  startIndex?: number;
  endIndex?: number;
}

export interface IDocTableOfFiguresItem {
  captionId: string;
  category: DocCaptionCategoryKey;
  prefixLabel: string;
  seqNumber: number;
  title: string;
  labelAndNumber: string;
  fullCaption: string;
  pageNumber: number;
  anchorIndex: number;
  formattedLine: string;
}

export type CitationStyle =
  | 'GBT7714'
  | 'APA'
  | 'IEEE'
  | 'MLA'
  | 'Chicago'
  | 'Harvard'
  | 'Vancouver'
  | 'AMA'
  | 'Turabian'
  | 'Bluebook'
  | 'OSCOLA'
  | 'ACS';
export type DocCitationStyle = CitationStyle;

export const DOC_CITATION_STYLES: readonly CitationStyle[] = [
  'GBT7714',
  'APA',
  'IEEE',
  'MLA',
  'Chicago',
  'Harvard',
  'Vancouver',
  'AMA',
  'Turabian',
  'Bluebook',
  'OSCOLA',
  'ACS',
] as const;

export type DocCitationSourceType =
  | 'journal'
  | 'book'
  | 'conference'
  | 'online'
  | 'standard'
  | 'thesis'
  | 'report'
  | 'patent'
  | 'case'
  | 'statute'
  | 'regulation'
  | 'treatise';

export type DocAuthorityCategory =
  | 'cases'
  | 'statutes'
  | 'otherAuthorities'
  | 'rules'
  | 'treatises'
  | 'regulations'
  | 'constitutionalProvisions'
  | 'other';

export interface IDocAuthorityCitation {
  id: string;
  shortCitation: string;
  longCitation: string;
  category:
    | 'cases'
    | 'statutes'
    | 'otherAuthorities'
    | 'rules'
    | 'treatises'
    | 'regulations'
    | 'constitutionalProvisions';
  passim?: boolean;
  offset?: number;
  instrText?: string;
  pageNumber?: number;
  startIndex?: number;
  endIndex?: number;
}

export interface IDocMarkAuthorityCitationOptions {
  id?: string;
  shortCitation: string;
  longCitation?: string;
  category?: string;
  passim?: boolean;
  offset?: number;
}

export type DocTableOfAuthoritiesLeader = 'dot' | 'hyphen' | 'none';

export interface IDocInsertTableOfAuthoritiesOptions {
  category?: string | 'all';
  includePassim?: boolean;
  leader?: DocTableOfAuthoritiesLeader;
  offset?: number;
  title?: string;
  locale?: 'zh-CN' | 'en-US';
}

export interface IDocTableOfAuthoritiesBlockConfig {
  id: string;
  category: string | 'all';
  includePassim: boolean;
  leader: DocTableOfAuthoritiesLeader;
  title?: string;
  instrText: string;
  startIndex: number;
  endIndex: number;
}

export const YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE = 'YUDAO_DOCS_PERMISSION_CONFIG';

export interface IDocPersistedObjectLock {
  readOnly: boolean;
  editableRoles?: string[];
}

export interface IDocPermissionConfig {
  points?: Record<string, boolean>;
  objectLocks?: Record<string, IDocPersistedObjectLock>;
  docMode?: DocWorkMode;
  lastEditableMode?: DocWorkMode;
  activeRole?: string;
}

export interface IDocCitationSource {
  id: string;
  author: string;
  authors?: string[];
  title: string;
  year: string;
  publisher?: string;
  sourceType?: DocCitationSourceType | 'J' | 'M' | 'C' | 'EB/OL' | 'S' | 'D' | 'R' | 'P';
  type?: DocCitationSourceType | 'J' | 'M' | 'C' | 'EB/OL' | 'S' | 'D' | 'R' | 'P';
  journal?: string;
  conferenceName?: string;
  volume?: string;
  issue?: string;
  pages?: string;
  city?: string;
  url?: string;
  accessDate?: string;
  doi?: string;
  standardNumber?: string;
  tag?: string;
  authorityCategory?: DocAuthorityCategory;
  shortCitation?: string;
}

export interface IDocAuthorityEntryInput {
  id?: string;
  shortCitation?: string;
  longCitation: string;
  category?: DocAuthorityCategory;
  page?: number;
  pages?: number[];
}

export interface IDocAuthorityEntry {
  id: string;
  shortCitation: string;
  longCitation: string;
  category: DocAuthorityCategory;
  pages: number[];
  pageLabel: string;
  occurrences: number;
}

export interface IDocTableOfAuthoritiesSection {
  category: DocAuthorityCategory;
  heading: string;
  entries: IDocAuthorityEntry[];
}

export interface IDocTableOfAuthoritiesOptions {
  title?: string;
  categories?: DocAuthorityCategory[];
  usePassim?: boolean;
  passimThreshold?: number;
  entries?: IDocAuthorityEntryInput[];
  insertIntoSnapshot?: boolean;
  offset?: number;
  locale?: 'zh-CN' | 'en-US';
}

export interface IDocTableOfAuthoritiesResult {
  title: string;
  sections: IDocTableOfAuthoritiesSection[];
  entries: IDocAuthorityEntry[];
  lines: string[];
  text: string;
  snapshot: import('@univerjs/core').IDocumentData;
}

export interface IDocMarkIndexEntrySpec {
  id?: string;
  term: string;
  subEntry?: string;
  crossRefSee?: string;
  offset?: number;
  boldPage?: boolean;
  italicPage?: boolean;
}

export interface IDocIndexEntry {
  id: string;
  term: string;
  subEntry?: string;
  crossRefSee?: string;
  boldPage?: boolean;
  italicPage?: boolean;
  instrText: string;
  pageNumber: number;
  startIndex: number;
  endIndex: number;
}

export interface IDocTermIndexOptions {
  columns?: 1 | 2;
  title?: string;
  groupByInitial?: boolean;
  offset?: number;
}

export interface IDocTermIndexBlock {
  id: string;
  title: string;
  columns: 1 | 2;
  groupByInitial: boolean;
  instrText: string;
  lines: string[];
  startIndex: number;
  endIndex: number;
}

export interface IDocBuildingBlockSpec {
  id?: string;
  name: string;
  category: string;
  content: string;
  sdtSpecs?: Array<Partial<IDocSdtControlSpec> & { alias: string }>;
}

export interface IDocBuildingBlockEntry extends IDocBuildingBlockSpec {
  id: string;
}

export type DocMailMergeBatchFormat = 'docx' | 'pdf' | 'html';

export interface IDocMailMergeBatchResultItem {
  index: number;
  output: Uint8Array | string;
}

export interface IDocTemplateMetadata {
  datasets?: IDocDatasetGroup[];
  sampleData?: Record<string, unknown>;
  /** Keyed by `${tableId}:${rowIndex}` */
  tableRowLoops?: Record<string, IDocTableRowLoopConfig>;
  /** Contract Track Changes (`修订留痕模式`) switch */
  trackChangesEnabled?: boolean;
  /** Default author name recorded for Track Changes */
  trackAuthor?: string;
  /** Recorded insert/delete revisions (persisted & round-tripped with OOXML `<w:ins>` / `<w:del>`) */
  revisions?: IDocTrackRevision[];
  /** Live reactive conditional visibility clauses with `cachedTemplateText` backup */
  visibilityClauses?: IDocVisibilityClause[];
  /** Active co-signing role in `'form'` mode (e.g. `'partyA'` | `'partyB'` | `'lawyer'`) */
  activeRole?: string;
  /** Structured EMR / scientific formula drawing blocks keyed by `blockId` for re-editing & vector export */
  medicalFormulas?: Record<string, IDocEmbeddedMedicalFormulaEntry>;
  /** Embedded syntax-styled code blocks metadata */
  codeBlocks?: IDocEmbeddedCodeBlockEntry[];
  /** Embedded QR Matrix / Code128 barcode drawing blocks keyed by `blockId` (supports live dataset binding) */
  barcodeBlocks?: Record<string, IDocEmbeddedBarcodeEntry>;
  /** Shaded bordered callout blocks (`IDocCalloutBlock[]`) */
  callouts?: IDocCalloutBlock[];
  /** Left-bordered indented quote blocks (`IDocQuoteBlock[]`) */
  quotes?: IDocQuoteBlock[];
  /** General-purpose LaTeX mathematical formula drawing blocks keyed by `id` */
  latexFormulas?: Record<string, IDocLatexFormulaSpec>;
  /** Inline document data formula fields keyed by `id` */
  inlineFormulas?: Record<string, IDocInlineFormula>;
  /** Embedded SVG document charts keyed by `id` */
  docCharts?: Record<string, IDocEmbeddedChart & { id: string }>;
  /** Embedded SVG document shapes keyed by `id` */
  docShapes?: Record<string, IDocEmbeddedShape & { id: string }>;
  /** Repeating table header row counts keyed by `tableId` */
  tableRepeatHeaders?: Record<string, number>;
  /** Repeating section SDT template definitions keyed by control `id` */
  repeatingSections?: Record<string, IDocRepeatingSectionSpec & { id: string }>;
  /** Named OOXML document bookmarks (`<w:bookmarkStart>` / `<w:bookmarkEnd>`) */
  bookmarks?: IDocBookmark[];
  /** In-document generated Table of Contents block state */
  tocConfig?: IDocTableOfContentsEntry;
  /** Wave 2: Paragraph borders & shading keyed by `paragraphId` */
  paragraphBorders?: Record<string, IDocParagraphBorderShadingSpec>;
  /** Wave 2: Paragraph custom tab stops & leaders keyed by `paragraphId` */
  paragraphTabStops?: Record<string, IDocTabStop[]>;
  /** Wave 2: Paragraph pagination control (`keepLines/keepNext/widowControl/pageBreakBefore`) keyed by `paragraphId` */
  paragraphPagination?: Record<string, IDocParagraphPaginationSpec>;
  /** Wave 2: Currently collapsed headings with lossless cached slices */
  collapsedHeadings?: IDocCollapsedHeadingEntry[];
  /** Wave 2: Proportional multi-column group configuration (`2..5` columns) */
  columnGroupConfig?: IDocColumnGroupConfig;
  /** Wave 2: Section breaks recorded by `sectionId` or `paragraphId` */
  sectionBreakTypes?: Record<string, DocSectionBreakKind>;
  /** Wave 2: Page setup & print configuration (`pageBorder`, `gutterPt`, `autoHyphenation`, `pagelessMode`, `imageWatermarkDataUrl`) */
  printConfig?: IDocPrintConfig;
  /** Wave 2: Image crop, rotation & wrap transforms keyed by `drawingId` */
  imageTransforms?: Record<string, IDocImageTransformSpec>;
  /** Wave 2: Embedded SmartArt structured diagrams keyed by `id` */
  smartArts?: Record<string, IDocSmartArtSpec & { id: string }>;
  /** Wave 2: Word dynamic fields (`PAGE/NUMPAGES/DATE/TIME/AUTHOR/FILENAME/SEQ/REF`) keyed by `id` */
  docFields?: Record<string, IDocFieldEntry>;
  /** Wave 2: Auto-numbered captions (`图/表/公式`) */
  captions?: IDocCaptionEntry[];
  /** Wave 2: Citation sources for bibliography generation */
  citationSources?: IDocCitationSource[];
  /** Multi-standard bibliography style (`GBT7714 | APA | IEEE | MLA`) */
  citationStyle?: CitationStyle;
  /** Marked `XE` term index entries */
  indexEntries?: IDocIndexEntry[];
  /** Generated `INDEX` term index block configuration */
  termIndexConfig?: IDocTermIndexBlock;
  /** Wave 2: Reusable building blocks library */
  buildingBlocks?: IDocBuildingBlockEntry[];
  /** Batch 3: Named document sub-regions (`Area` / `Zone`) */
  docAreas?: IDocAreaRegion[];
  /** Batch 3: Document top corner badge on Page 1 */
  mainBadge?: IDocCornerBadge | null;
  /** Batch 3: Inline status pill label badges keyed by `id` */
  labelBadges?: Record<string, IDocLabelBadge>;
  /** Batch 3: Declarative cross-control & heading cascade rules */
  cascadeRules?: IDocCascadeRule[];
  /** Batch 3: Baseline control property snapshots for lossless cascade restoration */
  cascadeBaselines?: Record<string, IDocControlCascadeBaseline>;
  /** Batch 3: Baseline heading collapse states keyed by `headingTitle` */
  cascadeHeadingBaselines?: Record<string, { collapsed: boolean }>;
  /** Batch 3: Styled line-dash horizontal separators keyed by `id` */
  styledSeparators?: Record<string, IDocStyledSeparatorEntry>;
  /** Batch 3: Embedded iframe / video blocks keyed by `id` */
  embedBlocks?: Record<string, IDocEmbedBlock>;
  /** Batch 3: Static document macro variables (`{{MACRO_NAME}}` -> value) */
  macros?: Record<string, string>;
  /** Batch 3: Freehand graffiti vector annotation strokes */
  graffitiStrokes?: IDocGraffitiStroke[];
  /** Batch 3: Extended SDT control specs keyed by `id` for lossless `.docx` round-trip */
  sdtExtendedSpecs?: Record<
    string,
    Partial<IDocSdtControlSpec> & {
      id: string;
      tag: string;
      kind: DocSdtControlKind;
      sdtValue?: string | boolean;
      segmentId?: string;
    }
  >;
  /** Round 1: Footnote & Endnote numbering settings */
  noteSettings?: {
    footnote?: IDocNoteSettings;
    endnote?: IDocNoteSettings;
  };
  /** Round 1: Structured note entries cache */
  docNotes?: IDocNoteEntry[];
  /** Round 1: Document company metadata (`docProps/app.xml`) */
  company?: string;
  /** Round 1: Custom document properties (`docProps/custom.xml`) */
  customProperties?: Record<string, string | number | boolean>;
  /** Round 1: Copy / Paste governance policy */
  copyPastePolicy?: IDocCopyPastePolicy;
  /** Round 1: Per-section page orientation keyed by `paragraphId`, `sectionId`, or `'__trailing__'` */
  sectionOrientations?: Record<string, DocPageOrientation>;
  /** Round 1: Recorded command-level action macros */
  actionMacros?: IDocRecordedActionMacro[];
  /** Round 1: Paragraph text directions (`ltr | rtl | auto`) keyed by `paragraphId` */
  paragraphDirections?: Record<string, DocTextDirection>;
  /** Round 1: Table text directions (`ltr | rtl | auto`) keyed by `tableId` */
  tableDirections?: Record<string, DocTextDirection>;
  /** Round 1: Table border presets keyed by `tableId` */
  tableBorderPresets?: Record<string, DocTableBorderPreset>;
  /** Round 1: Table cell extended properties (`slashType`, `verticalAlign`, `locked`, `hint`) keyed by `${tableId}:${rowIndex}:${colIndex}` */
  tableCellProperties?: Record<string, IDocTableCellProperties>;
  /** Round 1: Multi-level list definitions keyed by `listId` */
  listDefinitions?: Record<string, { glyphType: DocListGlyphType; levels?: Record<number, DocListGlyphType> }>;
  /** Round 1: Task/checkbox list checked state keyed by `paragraphId` */
  listParagraphChecks?: Record<string, boolean>;
  /** Round 3: Document comment threads synchronized with `CustomRangeType.COMMENT` & `word/comments.xml` */
  comments?: IDocCommentThread[];
  /** Round 3: Structured Title concept block properties keyed by `paragraphId` */
  titleProperties?: Record<string, IDocTitleProperties>;
  /** Embedded live calculable mini-spreadsheets keyed by `id` */
  miniSheets?: Record<string, IDocMiniSheet>;
  /** Page margin line numbering configuration (`<w:lnNumType>`) */
  lineNumbering?: IDocLineNumberingConfig;
  /** Live cross-references targeting auto-numbered captions (`REF _RefCap_... \h`) */
  crossRefs?: IDocCrossReference[];
  /** Wave 4B: Unified Page Border & Binding Gutter configuration (`<w:pgBorders>` & `<w:pgMar w:gutter>`) */
  pageBorderAndGutter?: IDocPageBorderAndGutterConfig;
  /** Wave 4B: Pure-TS SHA-512 cryptographic document signature seal */
  signatureSeal?: IDocSignatureSealMetadata;
  /** v1.6.303: Persisted document permission points & object-level locks */
  permissionConfig?: IDocPermissionConfig;
  /** v1.6.303: Marked `TA` authority citations */
  authorityCitations?: IDocAuthorityCitation[];
  /** v1.6.303: Generated `TOA` Table of Authorities block configuration */
  toaConfig?: IDocTableOfAuthoritiesBlockConfig;
}

// ============================================================================
// v1.6.204 Batch 3 Sub-Regions, Badges, Cascade Engine & Particle Types
// ============================================================================

export type DocAreaMode = 'edit' | 'readonly' | 'form';

export interface IDocCornerBadge {
  text?: string;
  imageDataUrl?: string;
  leftPt?: number;
  topPt?: number;
  widthPt?: number;
  heightPt?: number;
  color?: string;
  backgroundColor?: string;
  borderColor?: string;
  position?: 'top-right' | 'top-left';
}

export interface IDocAreaHiddenSlice extends IDocCollapsedHeadingSlice {
  paragraphCount: number;
  drawingEntries?: Record<string, unknown>;
  beforeParagraphId?: string;
  insertedTempAnchorParaId?: string;
}

export interface IDocAreaRegion {
  id: string;
  name: string;
  mode: DocAreaMode;
  backgroundColor?: string;
  borderColor?: string;
  placeholder?: string;
  deletable?: boolean;
  hide?: boolean;
  startParagraphIndex: number;
  endParagraphIndex: number;
  startParagraphId?: string;
  endParagraphId?: string;
  startIndex?: number;
  endIndex?: number;
  badge?: IDocCornerBadge | null;
  cachedHiddenSlice?: IDocAreaHiddenSlice;
}

export interface IDocInsertAreaSpec {
  id?: string;
  name: string;
  text?: string;
  mode?: DocAreaMode;
  backgroundColor?: string;
  borderColor?: string;
  placeholder?: string;
  deletable?: boolean;
}

export interface IDocAreaValueResult {
  id: string;
  name: string;
  text: string;
  paragraphs: string[];
  sdtValues: Record<string, string | boolean>;
}

export type DocLabelBadgeTone = 'primary' | 'neutral' | 'success' | 'warning' | 'danger';

export interface IDocLabelBadge {
  id: string;
  text: string;
  tone: DocLabelBadgeTone;
  color: string;
  backgroundColor: string;
  borderColor: string;
  widthPt: number;
  heightPt: number;
}

export interface IDocInsertLabelBadgeSpec {
  id?: string;
  text: string;
  tone?: DocLabelBadgeTone;
  color?: string;
  backgroundColor?: string;
}

export interface IDocCascadeTargetEffects {
  hide?: boolean;
  required?: boolean;
  disabled?: boolean;
  deletable?: boolean;
  setValue?: string | boolean;
}

export interface IDocCascadeTarget {
  controlId?: string;
  conceptId?: string;
  headingTitle?: string;
  effects: IDocCascadeTargetEffects;
  /** Optional fallback effects applied when `conditionExpr` evaluates to `false` */
  elseEffects?: IDocCascadeTargetEffects;
}

export interface IDocCascadeRule {
  id: string;
  conditionExpr: string;
  targets: IDocCascadeTarget[];
  /** Optional rule-level fallback effects applied to `targets` when `conditionExpr` is `false` */
  elseEffects?: IDocCascadeTargetEffects;
  /** Optional explicit fallback targets/actions applied when `conditionExpr` is `false` */
  elseActions?: IDocCascadeTarget[];
}

export interface IDocControlCascadeBaseline {
  controlId: string;
  conceptId?: string;
  required: boolean;
  lock: DocSdtLockPolicy;
  deletable: boolean;
  visible: boolean;
  cachedSdtSpec?: IDocSdtControlSpec;
  cachedSdtValue?: string | boolean;
  anchorOffset?: number;
  afterControlId?: string;
}

export interface IDocCascadeEvaluationResult {
  snapshot: import('@univerjs/core').IDocumentData;
  iterations: number;
  hitMaxIterations: boolean;
  appliedRuleIds: string[];
  changed: boolean;
}

export type DocSeparatorDashStyle =
  | 'single'
  | 'double'
  | 'dot'
  | 'dashSmallGap'
  | 'dashLargeGap'
  | 'dashDot'
  | 'dashDotDot'
  | 'wavy';

export interface IDocStyledSeparatorEntry {
  id: string;
  dashStyle: DocSeparatorDashStyle;
  color: string;
  strokeWidthPt: number;
  spanWidthPt: number;
  paragraphId?: string;
}

export type DocEmbedBlockKind = 'iframe' | 'video';

export interface IDocEmbedBlock {
  id: string;
  kind: DocEmbedBlockKind;
  url: string;
  title: string;
  widthPt: number;
  heightPt: number;
  posterDataUrl?: string;
}

export interface IDocInsertEmbedBlockSpec {
  id?: string;
  kind: DocEmbedBlockKind;
  url: string;
  title?: string;
  widthPt?: number;
  heightPt?: number;
  posterDataUrl?: string;
}

export type DocMacroResolver =
  | string
  | number
  | boolean
  | ((ctx: { unitId?: string; snapshot: import('@univerjs/core').IDocumentData; now: Date }) => string | number | boolean);

export interface IDocGraffitiPoint {
  xPt: number;
  yPt: number;
}

export interface IDocGraffitiStroke {
  id: string;
  pageIndex: number;
  points: IDocGraffitiPoint[];
  color: string;
  widthPt: number;
}

export interface IDocAddGraffitiStrokeSpec {
  id?: string;
  pageIndex: number;
  points: IDocGraffitiPoint[];
  color?: string;
  widthPt?: number;
}

export type IDocReportTemplateMetadata = IDocTemplateMetadata;

export interface IDocImportWarning {
  code:
    | 'UNSUPPORTED_SHAPE'
    | 'UNSUPPORTED_TEXTBOX'
    | 'UNSUPPORTED_SMARTART'
    | 'UNSUPPORTED_FIELD'
    | 'UNSUPPORTED_NOTE'
    | 'UNSUPPORTED_COMMENT_TRACK'
    | 'UNSUPPORTED_EMBED'
    | 'MULTI_SECTION_FLATTENED'
    | 'FLOATING_IMAGE_INLINE'
    | 'COMPLEX_NUMBERING_SIMPLIFIED'
    | 'PCT_CELL_MARGIN_APPROXIMATED'
    | 'SERVER_IMPORT_WARNING'
    | (string & {});
  message: string;
  count?: number;
}

// ============================================================================
// Round 1 Notes, Lists, Bidi/RTL, Table Cell Slash, WordTool, Macros & Diff Types
// ============================================================================

export type DocNoteType = 'footnote' | 'endnote';
export type DocNoteNumberFormat = 'decimal' | 'lowerRoman' | 'circled';
export type DocNoteRestartRule = 'continuous' | 'eachPage' | 'eachSection';

export interface IDocNoteEntry {
  id: string;
  noteType: DocNoteType;
  number: number;
  formattedMark?: string;
  text: string;
  startIndex: number;
  endIndex?: number;
}

export interface IDocNoteSettings {
  numberFormat: DocNoteNumberFormat;
  startAt: number;
  restartRule: DocNoteRestartRule;
}

export type DocListGlyphType =
  | 'bullet'
  | 'decimal'
  | 'lowerLetter'
  | 'upperRoman'
  | 'chineseCounting'
  | 'checkbox';

export interface IDocListInsertSpec {
  listId?: string;
  glyphType?: DocListGlyphType;
  nestingLevel?: number;
  startOffset?: number;
  endOffset?: number;
  checked?: boolean;
  text?: string;
}

export interface IDocListParagraphInfo {
  paragraphId: string;
  paragraphIndex: number;
  startIndex: number;
  listId: string;
  nestingLevel: number;
  glyphType: DocListGlyphType;
  marker: string;
  checked?: boolean;
  text: string;
}

export type DocTextDirection = 'ltr' | 'rtl' | 'auto';

export interface IDocCopyPastePolicy {
  copyDisabled?: boolean;
  copyCopyrightSuffix?: string;
  pastePlainTextOnly?: boolean;
}

export type DocTableBorderPreset = 'all' | 'empty' | 'external' | 'internal' | 'dash';
export type DocTableCellSlashType = 'none' | 'forward' | 'back' | 'both';
export type DocTableAutoFitMode = 'content' | 'window';

export type DocCellBorderLineStyle = 'single' | 'double' | 'dashed' | 'dotted' | 'none';

export interface IDocCellBorderEdgeSpec {
  style?: DocCellBorderLineStyle;
  widthPt?: number;
  color?: string;
}

export type IDocTableBorderSide = IDocCellBorderEdgeSpec;

export interface IDocTableCellBorders {
  top?: IDocCellBorderEdgeSpec;
  bottom?: IDocCellBorderEdgeSpec;
  left?: IDocCellBorderEdgeSpec;
  right?: IDocCellBorderEdgeSpec;
  diagonalDown?: IDocTableBorderSide;
  diagonalUp?: IDocTableBorderSide;
}

export interface IDocTableCellProperties {
  slashType?: DocTableCellSlashType;
  diagonalDown?: IDocTableBorderSide;
  diagonalUp?: IDocTableBorderSide;
  formula?: string;
  verticalAlign?: 'top' | 'center' | 'bottom';
  locked?: boolean;
  hint?: string;
  backgroundColor?: string;
  borders?: IDocTableCellBorders;
}

export type DocPageOrientation = 'portrait' | 'landscape';

export interface IDocCleanUpFormattingOptions {
  removeConsecutiveBlankParagraphs?: boolean;
  trimLeadingWhitespace?: boolean;
  firstLineIndentTwoChars?: boolean;
  normalizePunctuation?: boolean;
}

export interface IDocCleanUpFormattingResult {
  removedBlankParagraphs: number;
  trimmedParagraphs: number;
  indentedParagraphs: number;
  normalizedPunctuationCount: number;
}

export interface IDocActionMacroStep {
  commandId: string;
  params?: Record<string, unknown>;
  timestamp: number;
}

export interface IDocRecordedActionMacro {
  id: string;
  name: string;
  createdAt: string;
  steps: IDocActionMacroStep[];
}

export interface IDocSignatureStrokePoint {
  x: number;
  y: number;
}

export interface IDocSignatureStroke {
  points: IDocSignatureStrokePoint[];
  color: string;
  lineWidth: number;
}

export interface IDocVisualComparisonOptions {
  baseAuthor?: string;
  revisedAuthor?: string;
  createdAt?: string;
}

export interface IDocVisualComparisonResult {
  snapshot: import('@univerjs/core').IDocumentData;
  revisions: IDocTrackRevision[];
  insertCount: number;
  deleteCount: number;
}

// ============================================================================
// Round 3 Hyperlinks, Comments, Extensibility, Multi-Option Hit, Title & Events
// ============================================================================

export interface IDocHyperlinkEntry {
  id: string;
  url: string;
  text: string;
  tooltip?: string;
  isInternalAnchor: boolean;
  anchor?: string;
  startIndex: number;
  endIndex: number;
}

export interface IDocInsertHyperlinkSpec {
  id?: string;
  url: string;
  text?: string;
  tooltip?: string;
  startOffset?: number;
  endOffset?: number;
}

export interface IDocUpdateHyperlinkSpec {
  url?: string;
  text?: string;
  tooltip?: string;
}

export interface IDocCommentReply {
  id: string;
  author: string;
  createdAt: string;
  initials?: string;
  content: string;
}

export interface IDocCommentThread {
  id: string;
  author: string;
  createdAt: string;
  initials?: string;
  content: string;
  quoteText?: string;
  resolved?: boolean;
  startIndex: number;
  endIndex: number;
  replies: IDocCommentReply[];
}

export interface IDocAddCommentSpec {
  id?: string;
  author?: string;
  initials?: string;
  createdAt?: string;
  content: string;
  startOffset?: number;
  endOffset?: number;
}

export interface IDocReplyCommentSpec {
  id?: string;
  author?: string;
  initials?: string;
  createdAt?: string;
  content: string;
}

export interface IDocContextMenuContext {
  isReadonly: boolean;
  mode: DocWorkMode;
  editorHasSelection: boolean;
  selectedText: string;
  startOffset: number;
  endOffset: number;
  isInTable: boolean;
  activeSdtControl: IDocResolvedSdtControl | null;
  zone: 'body' | 'header' | 'footer';
}

export interface IDocContextMenuItem {
  key: string;
  name?: string;
  shortCut?: string;
  isDivider?: boolean;
  icon?: string;
  childMenus?: IDocContextMenuItem[];
  when?: (ctx: IDocContextMenuContext) => boolean;
  callback?: (docApi: any, ctx: IDocContextMenuContext) => void;
}

export interface IDocShortcutItem {
  key: string;
  ctrl?: boolean;
  meta?: boolean;
  mod?: boolean;
  shift?: boolean;
  alt?: boolean;
  isGlobal?: boolean;
  when?: (ctx: IDocContextMenuContext) => boolean;
  callback: (docApi: any, ctx: IDocContextMenuContext) => void;
}

export interface IDocMultiOptionSpan {
  index: number;
  label: string;
  value: string;
  checked: boolean;
  startIndex: number;
  endIndex: number;
}

export interface IDocTitleProperties {
  conceptId: string;
  deletable?: boolean;
  disabled?: boolean;
}

export interface IDocInsertTitleSpec {
  id?: string;
  text: string;
  level?: 1 | 2 | 3 | 4 | 5 | 6;
  offset?: number;
  titleProperties: IDocTitleProperties;
}

export interface IDocTitleEntry {
  id: string;
  paragraphId: string;
  paragraphIndex: number;
  level: 1 | 2 | 3 | 4 | 5 | 6;
  text: string;
  sectionText: string;
  startIndex: number;
  endIndex: number;
  conceptId: string;
  deletable: boolean;
  disabled: boolean;
}

export interface IDocBeforeSaveEvent {
  unitId: string;
  snapshot: import('@univerjs/core').IDocumentData;
  cancel: () => void;
  readonly canceled: boolean;
}

export interface IDocSavedEvent {
  unitId: string;
  snapshot: import('@univerjs/core').IDocumentData;
}

export interface IDocControlChangeEvent {
  unitId: string;
  controlId: string | null;
  previousControlId: string | null;
  control: IDocResolvedSdtControl | null;
}

export interface IDocControlValueChangeEvent {
  unitId: string;
  controlId: string;
  tag: string;
  previousValue: string | boolean | undefined;
  value: string | boolean;
  control: IDocResolvedSdtControl | null;
}

export interface IDocModeChangeEvent {
  unitId: string;
  mode: DocWorkMode;
}

export interface IDocContentChangeEvent {
  unitId: string;
  snapshot: import('@univerjs/core').IDocumentData;
}

export type DocInlinePlaceholderSyntax = 'both' | 'dollar' | 'hash';

export interface IDocParsedBindingKey {
  rawKey: string;
  datasetCode?: string;
  fieldPath: string;
}

export interface IDocInlinePlaceholderMatch {
  token: string;
  rawKey: string;
  syntax: 'dollar' | 'hash';
  index: number;
  datasetCode?: string;
  fieldPath: string;
}

export interface IDocTemplateBindingEntry {
  source: 'sdt' | 'placeholder';
  scope: 'body' | 'header' | 'footer';
  segmentId?: string;
  rawKey: string;
  datasetCode?: string;
  fieldPath: string;
  controlId?: string;
  controlType?: string;
}

export interface IDocTemplateSummary {
  datasetCodes: string[];
  bindings: IDocTemplateBindingEntry[];
  tableRowLoops: IDocTableRowLoop[];
  metadataKeys: string[];
  sdtCount: number;
  placeholderCount: number;
  hasDynamicPageFields: boolean;
}

export type DocTemplateProtocolErrorCode = 'UNSUPPORTED_ROW_LOOP_STRUCTURE';

export class DocTemplateProtocolError extends Error {
  readonly code: DocTemplateProtocolErrorCode;
  readonly tableId?: string;
  readonly rowIndex?: number;

  constructor(
    code: DocTemplateProtocolErrorCode,
    message: string,
    details?: { tableId?: string; rowIndex?: number }
  ) {
    super(message);
    this.name = 'DocTemplateProtocolError';
    this.code = code;
    this.tableId = details?.tableId;
    this.rowIndex = details?.rowIndex;
  }
}

// ============================================================================
// Rich Block Enhancements, Markdown Shortcuts, Mini-Spreadsheet & Table Pro Types
// ============================================================================

export type DocSupportedCodeLanguage =
  | 'typescript'
  | 'javascript'
  | 'python'
  | 'java'
  | 'sql'
  | 'json'
  | 'html/css'
  | 'html'
  | 'css'
  | 'bash'
  | 'go'
  | 'rust';

export interface IDocMiniSheetCell {
  raw: string;
  value?: string | number;
  bold?: boolean;
  bg?: string;
  numFmt?: string;
}

export interface IDocMiniSheet {
  id: string;
  title: string;
  rows: number;
  cols: number;
  cells: Record<string, IDocMiniSheetCell>;
  anchorIndex?: number;
  tableId?: string;
}

export type IDocInsertMiniSheetSpec = Partial<Omit<IDocMiniSheet, 'id'>> & {
  id?: string;
};

export type DocMarkdownShortcutKind =
  | 'heading'
  | 'blockquote'
  | 'codeBlock'
  | 'callout'
  | 'checklist'
  | 'divider';

export interface IDocMarkdownShortcutMatch {
  kind: DocMarkdownShortcutKind;
  trigger: string;
  headingLevel?: 1 | 2 | 3 | 4 | 5 | 6;
  language?: string;
  calloutPreset?: DocCalloutPreset;
  checked?: boolean;
  remainingText: string;
}

export interface IDocDelimitedTableData {
  rows: string[][];
  rowCount: number;
  colCount: number;
  delimiter: string;
}



