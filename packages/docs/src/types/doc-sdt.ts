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
