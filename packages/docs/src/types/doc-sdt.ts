import type { ISdtListItem } from '@univerjs/core';

export const YUDAO_DOCS_TEMPLATE_RESOURCE = 'YUDAO_DOCS_TEMPLATE_RESOURCE';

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
 * and `canvas-editor` structured form/contract/EMR control capabilities.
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
  | 'number'
  | 'repeatingSection';

export type DocSdtLockPolicy =
  | 'unlocked'
  | 'sdtLocked'
  | 'contentLocked'
  | 'sdtContentLocked';

/**
 * Visual chrome rendering mode for SDT controls (`canvas-editor` & Chinese contract parity):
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
 * Automatic risk/alert keyword highlighting rule (`canvas-editor` control highlight rule parity).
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
  /** Zone protection tag (`canvas-editor` Area parity) */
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
  level: 1 | 2 | 3 | 4 | 5 | 6;
  title: string;
  startIndex: number;
  endIndex: number;
  paragraphId?: string;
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
  value?: string;
  startIndex?: number;
  endIndex?: number;
}

export interface IDocInsertInlineFormulaSpec {
  id?: string;
  formula: string;
  format?: DocInlineFormulaFormat;
  decimals?: number;
}

export type DocEmbeddedChartType = 'bar' | 'horizontalBar' | 'line' | 'area' | 'pie' | 'doughnut';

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
  series: IDocChartSeries[];
  width?: number;
  height?: number;
}

export type DocEmbeddedShapeKind = 'rect' | 'roundRect' | 'ellipse' | 'diamond' | 'arrow';

export interface IDocEmbeddedShape {
  id?: string;
  shapeType?: DocEmbeddedShapeKind;
  /** Alias for `shapeType` */
  kind?: DocEmbeddedShapeKind;
  text?: string;
  fillColor?: string;
  strokeColor?: string;
  textColor?: string;
  width?: number;
  height?: number;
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
}

export interface IDocTableOfContentsEntry {
  id: string;
  title: string;
  maxLevel: number;
  startIndex: number;
  endIndex: number;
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
    | 'COMPLEX_NUMBERING_SIMPLIFIED';
  message: string;
  count?: number;
}
