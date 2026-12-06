import {
  CellValueType,
  type ICellData,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  type Nullable,
} from '@univerjs/core';
import {
  type BaseCellValue,
  formatBaseCellValue,
  type IBaseField,
  type IBaseRecord,
  type IBaseTable,
  type IBaseUnitData,
  isComputedBaseField,
  resolveBaseCellValue,
  runBaseAutomationsInPlaceSync,
} from '@yudaocode/univer-bases';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  evaluateBasicSheetFormulas,
  evaluateWorkbookFormulas,
  parseA1Range,
} from '@yudaocode/univer-sheets';
import { deepCloneSnapshot } from './history-compare';

export interface IHtmlDataBindingWorkbookInit {
  snapshot: Partial<IWorkbookData>;
  defaultSheetId?: string;
}

export interface IHtmlDataBindingOptions {
  defaultUnitId?: string;
  defaultSheetId?: string;
  container?: HTMLElement;
  workbooks?: Record<string, Partial<IWorkbookData> | IHtmlDataBindingWorkbookInit>;
  bases?: Record<string, IBaseUnitData>;
}

export interface IMountBoundHtmlViewOptions extends Omit<IHtmlDataBindingOptions, 'container'> {
  html?: string;
  engine?: IHtmlDataBindingEngine;
}

export interface IRegisterWorkbookBindingOptions {
  defaultSheetId?: string;
  isDefault?: boolean;
}

export interface IRegisterBaseBindingOptions {
  isDefault?: boolean;
}

export interface IBoundCellState {
  unitId: string;
  sheetId: string;
  cellA1: string;
  row: number;
  col: number;
  rawValue: unknown;
  displayText: string;
  formula: string | null;
  kind?: 'sheet' | 'base';
  tableId?: string;
  recordId?: string;
  fieldId?: string;
}

export interface IBoundRangeState {
  unitId: string;
  sheetId: string;
  rangeA1: string;
  values: unknown[][];
  displayGrid: string[][];
  headers: string[];
  rowCount: number;
  colCount: number;
}

export type HtmlBindingKind =
  | 'cell-text'
  | 'cell-model'
  | 'cell-subscribe'
  | 'range-subscribe'
  | 'range-text';

export interface IInspectedBoundElement {
  element: unknown;
  tagName: string;
  elementId?: string;
  bindingType: HtmlBindingKind;
  spec: string;
  valid: boolean;
  resolvedUnitId?: string;
  resolvedTarget?: string;
}

export interface IInspectedBrokenBindingRef {
  spec: string;
  bindingType: HtmlBindingKind | 'subscriber';
  reason: string;
  elementId?: string;
}

export interface IHtmlDataBindingInspection {
  boundElements: IInspectedBoundElement[];
  activeSpecs: string[];
  brokenRefs: IInspectedBrokenBindingRef[];
  listenerCounts: {
    domInputListeners: number;
    cellSubscribers: number;
    rangeSubscribers: number;
    total: number;
  };
  registeredWorkbooks: string[];
  registeredBases: string[];
  paused: boolean;
  disposed: boolean;
}

export interface IInsertRowsResult {
  unitId: string;
  sheetId: string;
  insertedRowIndex: number;
  insertedCount: number;
}

export interface IHtmlDataBindingEngine {
  registerWorkbook(
    unitId: string,
    workbookSnapshot: Partial<IWorkbookData>,
    options?: IRegisterWorkbookBindingOptions
  ): IWorkbookData;
  registerBase(
    unitId: string,
    baseSnapshot: IBaseUnitData,
    options?: IRegisterBaseBindingOptions
  ): IBaseUnitData;
  getWorkbookSnapshot(unitId?: string): IWorkbookData | undefined;
  getBaseSnapshot(unitId?: string): IBaseUnitData | undefined;
  bindContainer(container: HTMLElement): () => void;
  getCellState(spec: string): IBoundCellState;
  getRangeState(spec: string): IBoundRangeState;
  setCellValue(spec: string, value: unknown): void;
  queuePendingCellEdit(spec: string, value: unknown): void;
  insertRowsWithValues(rangeSpec: string, rows: unknown[][]): IInsertRowsResult;
  onCellChange(spec: string, listener: (state: IBoundCellState) => void): () => void;
  onRangeChange(spec: string, listener: (state: IBoundRangeState) => void): () => void;
  flush(): void;
  prepareToLeave(): void;
  resume(): void;
  isPaused(): boolean;
  inspect(): IHtmlDataBindingInspection;
  dispose(): void;
}

export interface IBoundHtmlViewHandle extends IHtmlDataBindingEngine {
  readonly container: HTMLElement;
  readonly engine: IHtmlDataBindingEngine;
  querySelector(selector: string): any;
  querySelectorAll(selector: string): any[];
}

export interface IWindowUniverBindingBridge {
  subscribeCellById(
    elementId: string,
    callback: (state: IBoundCellState) => void
  ): () => void;
  subscribeRangeById(
    elementId: string,
    callback: (state: IBoundRangeState) => void
  ): () => void;
  getCellState(specOrElementId: string): IBoundCellState;
  getRangeState(specOrElementId: string): IBoundRangeState;
  setCellValue(specOrElementId: string, value: unknown): void;
  insertRowsWithValues(rangeSpecOrElementId: string, rows: unknown[][]): IInsertRowsResult;
}

export interface IRenderHtmlViewOptions {
  container: HTMLElement;
  html: string;
  loadEngine?: (
    unitId: string,
    signal?: AbortSignal
  ) =>
    | Promise<IHtmlDataBindingEngine | Partial<IWorkbookData> | IBaseUnitData>
    | IHtmlDataBindingEngine
    | Partial<IWorkbookData>
    | IBaseUnitData;
  engine?: IHtmlDataBindingEngine;
  onError?: (error: Error) => void;
  signal?: AbortSignal;
  targetWindow?: Record<string, unknown>;
}

export interface IRenderedHtmlViewHandle {
  readonly container: HTMLElement;
  readonly engine: IHtmlDataBindingEngine;
  readonly bindingBridge: IWindowUniverBindingBridge;
  flush(): void;
  prepareToLeave(): void;
  resume(): void;
  inspect: {
    open(): IHtmlDataBindingInspection & { opened: true };
  };
  dispose(): void;
}

interface IDomElementLike {
  tagName?: string;
  nodeName?: string;
  id?: string;
  type?: string;
  value?: string;
  checked?: boolean;
  textContent?: string | null;
  innerHTML?: string;
  dataset?: Record<string, string | undefined>;
  attributes?: Record<string, string> | Array<{ name: string; value: string }>;
  children?: IDomElementLike[] | ArrayLike<IDomElementLike>;
  childNodes?: IDomElementLike[] | ArrayLike<IDomElementLike>;
  getAttribute?: (name: string) => string | null;
  setAttribute?: (name: string, value: string) => void;
  addEventListener?: (type: string, listener: (ev?: any) => void) => void;
  removeEventListener?: (type: string, listener: (ev?: any) => void) => void;
  dispatchEvent?: (event: any) => boolean | void;
  querySelector?: (selector: string) => any;
  querySelectorAll?: (selector: string) => any;
}

interface IParsedSheetCellTarget {
  kind: 'sheet-cell';
  rawSpec: string;
  unitId: string;
  sheetKey: string;
  sheetId: string;
  row: number;
  col: number;
  cellA1: string;
}

interface IParsedSheetRangeTarget {
  kind: 'sheet-range';
  rawSpec: string;
  unitId: string;
  sheetKey: string;
  sheetId: string;
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
  rangeA1: string;
}

interface IParsedBaseCellTarget {
  kind: 'base-cell';
  rawSpec: string;
  unitId: string;
  tableId: string;
  recordId: string;
  fieldId: string;
}

type ResolvedCellTarget = IParsedSheetCellTarget | IParsedBaseCellTarget;

const BINDING_ATTR_DEFS: ReadonlyArray<{
  attr: string;
  datasetKey: string;
  kind: HtmlBindingKind;
}> = [
  { attr: 'data-univer-cell-text', datasetKey: 'univerCellText', kind: 'cell-text' },
  { attr: 'data-univer-cell-model', datasetKey: 'univerCellModel', kind: 'cell-model' },
  { attr: 'data-univer-cell-subscribe', datasetKey: 'univerCellSubscribe', kind: 'cell-subscribe' },
  {
    attr: 'data-univer-range-subscribe',
    datasetKey: 'univerRangeSubscribe',
    kind: 'range-subscribe',
  },
  { attr: 'data-univer-range-text', datasetKey: 'univerRangeText', kind: 'range-text' },
];

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function safeDecodeBindingSegment(raw: string | undefined): string | undefined {
  if (raw === undefined) return undefined;
  if (!raw.includes('%')) return raw;
  try {
    return decodeURIComponent(raw);
  } catch {
    return raw;
  }
}

function readDomAttr(el: IDomElementLike, attrName: string, datasetKey: string): string | null {
  if (typeof el.getAttribute === 'function') {
    const val = el.getAttribute(attrName);
    if (val !== null && val !== undefined) return val;
  }
  if (el.dataset && typeof el.dataset[datasetKey] === 'string') {
    return el.dataset[datasetKey]!;
  }
  if (el.attributes && !Array.isArray(el.attributes) && typeof el.attributes === 'object') {
    const rec = el.attributes as Record<string, unknown>;
    if (typeof rec[attrName] === 'string') return rec[attrName] as string;
  }
  return null;
}

function walkDomSubtree(root: IDomElementLike, visitor: (el: IDomElementLike) => void): void {
  if (!root || typeof root !== 'object') return;
  const visited = new Set<IDomElementLike>();

  const traverse = (node: IDomElementLike) => {
    if (!node || typeof node !== 'object' || visited.has(node)) return;
    visited.add(node);
    visitor(node);

    const listSource = node.children ?? node.childNodes;
    if (listSource && typeof (listSource as ArrayLike<IDomElementLike>).length === 'number') {
      const len = (listSource as ArrayLike<IDomElementLike>).length;
      for (let i = 0; i < len; i++) {
        const child = (listSource as ArrayLike<IDomElementLike>)[i];
        if (child) traverse(child);
      }
    }
  };

  traverse(root);
}

function collectMatchingDomElements(
  containers: Iterable<IDomElementLike>,
  attrName: string,
  datasetKey: string
): Array<{ el: IDomElementLike; rawSpec: string }> {
  const results: Array<{ el: IDomElementLike; rawSpec: string }> = [];
  const seen = new Set<IDomElementLike>();

  for (const container of containers) {
    // Include container itself if it carries the attribute
    const selfVal = readDomAttr(container, attrName, datasetKey);
    if (selfVal !== null && !seen.has(container)) {
      seen.add(container);
      results.push({ el: container, rawSpec: selfVal });
    }

    if (typeof container.querySelectorAll === 'function') {
      try {
        const nodeList = container.querySelectorAll(`[${attrName}]`);
        if (nodeList && typeof nodeList.length === 'number') {
          for (let i = 0; i < nodeList.length; i++) {
            const item = nodeList[i] as IDomElementLike;
            if (!item || seen.has(item)) continue;
            const v = readDomAttr(item, attrName, datasetKey);
            if (v !== null) {
              seen.add(item);
              results.push({ el: item, rawSpec: v });
            }
          }
        }
      } catch {
        // Fallback to manual tree walk below
      }
    }

    walkDomSubtree(container, (node) => {
      if (seen.has(node)) return;
      const v = readDomAttr(node, attrName, datasetKey);
      if (v !== null) {
        seen.add(node);
        results.push({ el: node, rawSpec: v });
      }
    });
  }

  return results;
}

function createDomCustomEvent(eventName: string, detail: unknown): any {
  if (typeof CustomEvent === 'function') {
    return new CustomEvent(eventName, { detail, bubbles: true });
  }
  return {
    type: eventName,
    detail,
    bubbles: true,
  };
}

function resolveCellStyle(
  workbook: Partial<IWorkbookData>,
  cell: Nullable<ICellData> | undefined
): Nullable<IStyleData> | undefined {
  if (!cell?.s) return undefined;
  if (typeof cell.s === 'string') {
    return workbook.styles?.[cell.s];
  }
  return cell.s;
}

function formatNumberWithSimplePattern(num: number, pattern?: string): string {
  if (!Number.isFinite(num)) return String(num);
  if (!pattern || pattern === 'General' || pattern === '@') {
    return String(num);
  }
  const clean = pattern.split(';')[0].trim();
  if (clean.includes('%')) {
    const decMatch = clean.match(/\.([0#]+)/);
    const decimals = decMatch ? decMatch[1].length : 0;
    return `${(num * 100).toFixed(decimals)}%`;
  }
  const currencyMatch = clean.match(/^([$¥€£])/);
  const prefix = currencyMatch ? currencyMatch[1] : '';
  const decMatch = clean.match(/\.([0#]+)/);
  const decimals = decMatch ? decMatch[1].length : 0;
  const useGrouping = clean.includes(',');
  const formatted = useGrouping
    ? num.toLocaleString('en-US', {
        minimumFractionDigits: decimals,
        maximumFractionDigits: decimals,
      })
    : decimals > 0
      ? num.toFixed(decimals)
      : String(Math.round(num * 1e9) / 1e9);
  return `${prefix}${formatted}`;
}

function formatSheetCellDisplayText(
  workbook: Partial<IWorkbookData>,
  cell: Nullable<ICellData> | undefined
): { rawValue: unknown; displayText: string; formula: string | null } {
  if (!cell) {
    return { rawValue: null, displayText: '', formula: null };
  }
  const formula = cell.f ? String(cell.f) : null;
  const richText = cell.p?.body?.dataStream?.replace(/\r\n$/, '');
  const rawValue =
    cell.v !== undefined && cell.v !== null
      ? cell.v
      : richText !== undefined && richText.length > 0
        ? richText
        : null;

  if (rawValue === null || rawValue === undefined || rawValue === '') {
    return { rawValue: rawValue === '' ? '' : null, displayText: '', formula };
  }

  if (cell.t === CellValueType.BOOLEAN || typeof rawValue === 'boolean') {
    const b = rawValue === true || rawValue === 1 || String(rawValue).toUpperCase() === 'TRUE';
    return { rawValue: b, displayText: b ? 'TRUE' : 'FALSE', formula };
  }

  if (typeof rawValue === 'number') {
    const style = resolveCellStyle(workbook, cell);
    const pattern = style?.n?.pattern;
    return {
      rawValue,
      displayText: formatNumberWithSimplePattern(rawValue, pattern),
      formula,
    };
  }

  return {
    rawValue,
    displayText: String(rawValue),
    formula,
  };
}

function buildCellDataFromInput(value: unknown, existing?: Nullable<ICellData>): ICellData {
  const preservedStyle = existing?.s !== undefined ? { s: deepCloneSnapshot(existing.s) } : {};
  if (value === null || value === undefined || value === '') {
    return { ...preservedStyle };
  }
  if (typeof value === 'boolean') {
    return {
      ...preservedStyle,
      v: value ? 1 : 0,
      t: CellValueType.BOOLEAN,
    };
  }
  if (typeof value === 'number' && Number.isFinite(value)) {
    return {
      ...preservedStyle,
      v: value,
      t: CellValueType.NUMBER,
    };
  }
  const str = String(value);
  if (str.trim().startsWith('=')) {
    return {
      ...preservedStyle,
      f: str.trim(),
    };
  }
  const trimmed = str.trim();
  if (trimmed !== '' && /^-?(?:\d+\.?\d*|\.\d+)$/.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) {
      return {
        ...preservedStyle,
        v: num,
        t: CellValueType.NUMBER,
      };
    }
  }
  return {
    ...preservedStyle,
    v: str,
    t: CellValueType.STRING,
  };
}

function readInputControlValue(el: IDomElementLike): unknown {
  const tag = String(el.tagName ?? el.nodeName ?? '').toUpperCase();
  const inputType = String(el.type ?? readDomAttr(el, 'type', 'type') ?? '').toLowerCase();

  if (inputType === 'checkbox') {
    return Boolean(el.checked);
  }
  const rawVal = el.value ?? '';
  if (inputType === 'number' || inputType === 'range') {
    const trimmed = String(rawVal).trim();
    if (trimmed === '') return null;
    const parsed = Number(trimmed);
    return Number.isFinite(parsed) ? parsed : rawVal;
  }
  if (tag === 'SELECT' || tag === 'TEXTAREA' || tag === 'INPUT') {
    return rawVal;
  }
  return rawVal;
}

function writeInputControlValue(el: IDomElementLike, state: IBoundCellState): void {
  const inputType = String(el.type ?? readDomAttr(el, 'type', 'type') ?? '').toLowerCase();
  if (inputType === 'checkbox') {
    const nextChecked =
      state.rawValue === true ||
      state.rawValue === 1 ||
      state.displayText.toUpperCase() === 'TRUE' ||
      state.displayText === '1';
    el.checked = nextChecked;
    return;
  }
  const nextValue =
    inputType === 'number' || inputType === 'range'
      ? state.rawValue !== null && state.rawValue !== undefined
        ? String(state.rawValue)
        : ''
      : state.rawValue !== null && state.rawValue !== undefined && typeof state.rawValue === 'number'
        ? String(state.rawValue)
        : state.displayText;

  if (el.value !== nextValue) {
    el.value = nextValue;
  }
}

function shiftFormulaOnRowInsert(
  formula: string,
  expandedRow1Based: number,
  delta: number
): string {
  if (delta === 0) return formula;
  const savedRanges: string[] = [];
  const RANGE_TOK = '__UNIVER_BIND_RNG_';

  // 1. Widen/shift A1:B3 ranges
  const withRanges = formula.replace(
    /(?<![A-Za-z0-9_#])(\$?[A-Za-z]{1,3})(\$?)(\d+):(\$?[A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_]|\s*\()/g,
    (_m, c1, d1, r1s, c2, d2, r2s) => {
      const r1 = Number(r1s);
      const r2 = Number(r2s);
      const nextR1 = d1 === '$' ? r1 : r1 > expandedRow1Based ? Math.max(1, r1 + delta) : r1;
      const nextR2 =
        d2 === '$' ? r2 : r2 >= expandedRow1Based ? Math.max(nextR1, r2 + delta) : r2;
      const idx = savedRanges.length;
      savedRanges.push(`${c1}${d1}${nextR1}:${c2}${d2}${nextR2}`);
      return `${RANGE_TOK}${idx}__`;
    }
  );

  // 2. Shift standalone cell refs strictly below expandedRow1Based (e.g. =B4*B5 -> =B6*B7)
  const withCells = withRanges.replace(
    /(?<![A-Za-z0-9_#:])(\$?[A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_:]|\s*\()/g,
    (full, colPart, rowDollar, rowDigits) => {
      if (rowDollar === '$') return full;
      const r = Number(rowDigits);
      if (r > expandedRow1Based) {
        return `${colPart}${Math.max(1, r + delta)}`;
      }
      return full;
    }
  );

  return withCells.replace(/__UNIVER_BIND_RNG_(\d+)__/g, (_m, idxStr) => savedRanges[Number(idxStr)] ?? _m);
}

function evaluateWorkbookAllSheets(wb: IWorkbookData): void {
  const sheets = wb.sheets ?? {};
  // Evaluate intra-sheet formulas first, then cross-sheet formulas if present
  for (const sheet of Object.values(sheets)) {
    if (!sheet?.cellData) continue;
    evaluateBasicSheetFormulas(
      sheet.cellData as Record<number, Record<number, ICellData>>,
      undefined,
      sheet.mergeData
    );
  }
  let hasSheetBangRef = false;
  for (const sheet of Object.values(sheets)) {
    for (const row of Object.values(sheet?.cellData ?? {})) {
      for (const rawCell of Object.values(row ?? {})) {
        const cell = rawCell as ICellData | null | undefined;
        if (cell?.f && cell.f.includes('!')) {
          hasSheetBangRef = true;
          break;
        }
      }
      if (hasSheetBangRef) break;
    }
    if (hasSheetBangRef) break;
  }
  if (hasSheetBangRef) {
    try {
      evaluateWorkbookFormulas(wb);
    } catch {
      // Keep intra-sheet evaluated results on fallback
    }
  }
}

// ============================================================================
// Lightweight Headless HTML Parser for SSR / Node `mountBoundHtmlView`
// ============================================================================

class HeadlessBoundElement implements IDomElementLike {
  tagName: string;
  nodeName: string;
  id = '';
  type = '';
  value = '';
  checked = false;
  textContent: string | null = '';
  dataset: Record<string, string | undefined> = {};
  children: HeadlessBoundElement[] = [];
  private _attrs = new Map<string, string>();
  private _listeners = new Map<string, Set<(ev?: any) => void>>();
  private _innerHtml = '';

  constructor(tagName: string, attrs: Record<string, string> = {}) {
    this.tagName = tagName.toUpperCase();
    this.nodeName = this.tagName;
    for (const [k, v] of Object.entries(attrs)) {
      this.setAttribute(k, v);
    }
  }

  get innerHTML(): string {
    return this._innerHtml;
  }

  set innerHTML(markup: string) {
    this._innerHtml = markup;
    this.children = parseHeadlessHtmlFragment(markup);
  }

  getAttribute(name: string): string | null {
    return this._attrs.has(name) ? this._attrs.get(name)! : null;
  }

  setAttribute(name: string, val: string): void {
    const str = String(val);
    this._attrs.set(name, str);
    if (name === 'id') this.id = str;
    if (name === 'type') this.type = str;
    if (name === 'value') this.value = str;
    if (name === 'checked') this.checked = str !== 'false';
    if (name.startsWith('data-')) {
      const camel = name
        .slice(5)
        .replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase());
      this.dataset[camel] = str;
    }
  }

  addEventListener(type: string, listener: (ev?: any) => void): void {
    const set = this._listeners.get(type) ?? new Set();
    set.add(listener);
    this._listeners.set(type, set);
  }

  removeEventListener(type: string, listener: (ev?: any) => void): void {
    this._listeners.get(type)?.delete(listener);
  }

  dispatchEvent(event: any): boolean {
    const evType = typeof event === 'string' ? event : String(event?.type ?? '');
    const set = this._listeners.get(evType);
    if (set) {
      for (const fn of Array.from(set)) {
        fn(typeof event === 'object' && event ? { target: this, ...event } : { type: evType, target: this });
      }
    }
    return true;
  }

  querySelectorAll(selector: string): HeadlessBoundElement[] {
    const matched: HeadlessBoundElement[] = [];
    const visit = (node: HeadlessBoundElement) => {
      for (const child of node.children) {
        if (matchesSimpleSelector(child, selector)) {
          matched.push(child);
        }
        visit(child);
      }
    };
    visit(this);
    return matched;
  }

  querySelector(selector: string): HeadlessBoundElement | null {
    return this.querySelectorAll(selector)[0] ?? null;
  }
}

function matchesSimpleSelector(el: HeadlessBoundElement, selector: string): boolean {
  const s = selector.trim();
  if (!s) return false;
  if (s.startsWith('#')) {
    return el.id === s.slice(1);
  }
  const attrExact = /^\[([A-Za-z0-9_-]+)(?:=["']?([^"'\]]*)["']?)?\]$/.exec(s);
  if (attrExact) {
    const val = el.getAttribute(attrExact[1]);
    if (val === null) return false;
    return attrExact[2] === undefined ? true : val === attrExact[2];
  }
  const tagWithAttr = /^([A-Za-z0-9]+)\[([A-Za-z0-9_-]+)\]$/.exec(s);
  if (tagWithAttr) {
    return (
      el.tagName === tagWithAttr[1].toUpperCase() && el.getAttribute(tagWithAttr[2]) !== null
    );
  }
  return el.tagName === s.toUpperCase();
}

const VOID_HTML_TAGS = new Set(['INPUT', 'IMG', 'BR', 'HR', 'META', 'LINK']);

function parseHeadlessHtmlFragment(html: string): HeadlessBoundElement[] {
  const rootStack: HeadlessBoundElement[] = [];
  const topNodes: HeadlessBoundElement[] = [];
  const tagRegex = /<!--[\s\S]*?-->|<\/([A-Za-z0-9-]+)\s*>|<([A-Za-z0-9-]+)([^>]*?)(\/?)>|([^<]+)/g;

  let m: RegExpExecArray | null;
  while ((m = tagRegex.exec(html)) !== null) {
    if (m[1]) {
      // Closing tag
      const closeTag = m[1].toUpperCase();
      while (rootStack.length > 0) {
        const popped = rootStack.pop()!;
        if (popped.tagName === closeTag) break;
      }
    } else if (m[2]) {
      // Opening tag
      const tag = m[2].toUpperCase();
      const rawAttrs = m[3] ?? '';
      const selfClosing = Boolean(m[4]) || VOID_HTML_TAGS.has(tag);
      const attrs: Record<string, string> = {};
      const attrRegex = /([A-Za-z0-9_:-]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g;
      let am: RegExpExecArray | null;
      while ((am = attrRegex.exec(rawAttrs)) !== null) {
        const key = am[1];
        const val = am[2] ?? am[3] ?? am[4] ?? '';
        attrs[key] = val;
      }
      const node = new HeadlessBoundElement(tag, attrs);
      if (rootStack.length > 0) {
        rootStack[rootStack.length - 1].children.push(node);
      } else {
        topNodes.push(node);
      }
      if (!selfClosing) {
        rootStack.push(node);
      }
    } else if (m[5]) {
      // Text node
      const txt = m[5];
      if (rootStack.length > 0) {
        const parent = rootStack[rootStack.length - 1];
        parent.textContent = `${parent.textContent ?? ''}${txt}`;
        if (parent.tagName === 'TEXTAREA') {
          parent.value = parent.textContent ?? '';
        }
      }
    }
  }
  return topNodes;
}

// ============================================================================
// Core Multi-Unit Two-Way HTML Data Binding Engine
// ============================================================================

export function createHtmlDataBindingEngine(
  options: IHtmlDataBindingOptions = {}
): IHtmlDataBindingEngine {
  const workbooks = new Map<
    string,
    { snapshot: IWorkbookData; defaultSheetId?: string }
  >();
  const bases = new Map<string, IBaseUnitData>();
  const boundContainers = new Set<IDomElementLike>();

  let defaultUnitId: string | undefined = options.defaultUnitId;
  const globalDefaultSheetId: string | undefined = options.defaultSheetId;
  let paused = false;
  let disposed = false;
  let syncing = false;

  const pendingEdits = new Map<string, unknown>();
  const attachedDomListeners = new Map<
    IDomElementLike,
    { rawSpec: string; cleanup: () => void }
  >();
  const lastDispatchedCellSig = new WeakMap<object, string>();
  const lastDispatchedRangeSig = new WeakMap<object, string>();

  const cellSubscribers = new Set<{
    rawSpec: string;
    lastSig: string;
    listener: (state: IBoundCellState) => void;
  }>();

  const rangeSubscribers = new Set<{
    rawSpec: string;
    lastSig: string;
    listener: (state: IBoundRangeState) => void;
  }>();

  function resolveEffectiveWorkbookEntry(
    requestedUnitId?: string
  ): { unitId: string; snapshot: IWorkbookData; defaultSheetId?: string } | null {
    if (requestedUnitId) {
      const direct = workbooks.get(requestedUnitId);
      if (direct) return { unitId: requestedUnitId, ...direct };
      for (const [uid, entry] of workbooks.entries()) {
        if (entry.snapshot.id === requestedUnitId || entry.snapshot.name === requestedUnitId) {
          return { unitId: uid, ...entry };
        }
      }
      return null;
    }
    if (defaultUnitId && workbooks.has(defaultUnitId)) {
      const d = workbooks.get(defaultUnitId)!;
      return { unitId: defaultUnitId, ...d };
    }
    const first = workbooks.entries().next();
    if (!first.done) {
      return { unitId: first.value[0], ...first.value[1] };
    }
    return null;
  }

  function resolveSheetInWorkbook(
    wb: IWorkbookData,
    sheetToken: string | undefined,
    unitDefaultSheetId?: string
  ): { sheetKey: string; sheet: Partial<IWorksheetData> } | null {
    const sheets = wb.sheets ?? {};
    const cleanToken = sheetToken?.trim().replace(/^'(.*)'$/, '$1').replace(/''/g, "'");

    if (cleanToken) {
      if (sheets[cleanToken]) {
        return { sheetKey: cleanToken, sheet: sheets[cleanToken] };
      }
      for (const [k, sh] of Object.entries(sheets)) {
        if (sh?.id === cleanToken || sh?.name === cleanToken) {
          return { sheetKey: k, sheet: sh };
        }
      }
      return null;
    }

    const fallbackId =
      unitDefaultSheetId ??
      globalDefaultSheetId ??
      wb.sheetOrder?.[0] ??
      Object.keys(sheets)[0];

    if (fallbackId && sheets[fallbackId]) {
      return { sheetKey: fallbackId, sheet: sheets[fallbackId] };
    }
    if (fallbackId) {
      for (const [k, sh] of Object.entries(sheets)) {
        if (sh?.id === fallbackId || sh?.name === fallbackId) {
          return { sheetKey: k, sheet: sh };
        }
      }
    }
    const firstKey = Object.keys(sheets)[0];
    return firstKey ? { sheetKey: firstKey, sheet: sheets[firstKey] } : null;
  }

  function resolveBaseTarget(
    rawSpec: string
  ):
    | {
        ok: true;
        target: IParsedBaseCellTarget;
        base: IBaseUnitData;
        table: IBaseTable;
        record: IBaseRecord;
        field: IBaseField;
      }
    | { ok: false; reason: string } {
    // Format: base:unitId:tableId:recordId:fieldId
    const parts = rawSpec.trim().split(':');
    if (parts.length < 5 || parts[0] !== 'base') {
      return {
        ok: false,
        reason: `Invalid Base cell spec "${rawSpec}": expected "base:<unitId>:<tableId>:<recordId>:<fieldId>".`,
      };
    }
    const [, rawUnitToken, rawTableToken, rawRecordToken, ...fieldParts] = parts;
    const unitToken = safeDecodeBindingSegment(rawUnitToken) ?? rawUnitToken;
    const tableToken = safeDecodeBindingSegment(rawTableToken) ?? rawTableToken;
    const recordToken = safeDecodeBindingSegment(rawRecordToken) ?? rawRecordToken;
    const rawFieldToken = fieldParts.join(':').trim();
    const fieldToken = safeDecodeBindingSegment(rawFieldToken) ?? rawFieldToken;
    const base =
      bases.get(unitToken) ??
      Array.from(bases.values()).find((b) => b.id === unitToken || b.name === unitToken);
    if (!base) {
      return { ok: false, reason: `Base unit "${unitToken}" is not registered.` };
    }
    const resolvedUnitId =
      bases.has(unitToken)
        ? unitToken
        : Array.from(bases.entries()).find(([, b]) => b === base)?.[0] ?? base.id;

    const tables = base.tables ?? {};
    const table =
      tables[tableToken] ??
      Object.values(tables).find((t) => t?.id === tableToken || t?.name === tableToken);
    if (!table) {
      return {
        ok: false,
        reason: `Table "${tableToken}" not found in Base "${resolvedUnitId}".`,
      };
    }

    const record = table.records?.[recordToken];
    if (!record) {
      return {
        ok: false,
        reason: `Record "${recordToken}" not found in Base table "${table.id}".`,
      };
    }

    const field =
      table.fields?.[fieldToken] ??
      Object.values(table.fields ?? {}).find(
        (f) => f?.id === fieldToken || f?.name === fieldToken
      );
    if (!field) {
      return {
        ok: false,
        reason: `Field "${fieldToken}" not found in Base table "${table.id}".`,
      };
    }

    return {
      ok: true,
      target: {
        kind: 'base-cell',
        rawSpec,
        unitId: resolvedUnitId,
        tableId: table.id,
        recordId: record.id,
        fieldId: field.id,
      },
      base,
      table,
      record,
      field,
    };
  }

  function splitSheetBindingQualifier(rawSpec: string): {
    unitToken?: string;
    sheetToken?: string;
    refToken: string;
  } | null {
    const trimmed = rawSpec.trim();
    if (!trimmed) return null;

    // 1. Check `unitId:'Sheet Name'!Ref` or `'Sheet Name'!Ref` or `unitId:SheetName!Ref` or `SheetName!Ref`
    const bangIdx = trimmed.lastIndexOf('!');
    if (bangIdx > 0) {
      const left = trimmed.slice(0, bangIdx).trim();
      const refToken = trimmed.slice(bangIdx + 1).trim();
      if (!refToken) return null;

      // Check if `left` starts with `<unitId>:'...'` or `<unitId>:<sheetName>`
      if (!left.startsWith("'")) {
        const colonIdx = left.indexOf(':');
        if (colonIdx > 0) {
          return {
            unitToken: safeDecodeBindingSegment(left.slice(0, colonIdx).trim()),
            sheetToken: safeDecodeBindingSegment(left.slice(colonIdx + 1).trim()),
            refToken,
          };
        }
      }
      return {
        sheetToken: safeDecodeBindingSegment(left),
        refToken,
      };
    }

    // 2. Colon-delimited `unitId:sheetId:A1` or `unitId:sheetId:A1:D10` or `A1:D10` or `sheetId:A1`
    const segments = trimmed.split(':').map((s) => s.trim());
    if (segments.some((s) => !s)) return null;

    if (segments.length === 1) {
      return { refToken: segments[0] };
    }
    if (segments.length === 2) {
      // Could be A1:D10 range, or sheetId:A1
      if (a1ToCellCoords(segments[0]) && a1ToCellCoords(segments[1])) {
        return { refToken: `${segments[0]}:${segments[1]}` };
      }
      return { sheetToken: safeDecodeBindingSegment(segments[0]), refToken: segments[1] };
    }
    if (segments.length === 3) {
      // Either `unitId:sheetId:A1` OR `sheetId:A1:D10`
      const decodedSeg0 = safeDecodeBindingSegment(segments[0]) ?? segments[0];
      if (
        !workbooks.has(segments[0]) &&
        !workbooks.has(decodedSeg0) &&
        a1ToCellCoords(segments[1]) &&
        a1ToCellCoords(segments[2])
      ) {
        return {
          sheetToken: decodedSeg0,
          refToken: `${segments[1]}:${segments[2]}`,
        };
      }
      return {
        unitToken: decodedSeg0,
        sheetToken: safeDecodeBindingSegment(segments[1]),
        refToken: segments[2],
      };
    }
    if (segments.length === 4) {
      // `unitId:sheetId:A1:D10`
      return {
        unitToken: safeDecodeBindingSegment(segments[0]),
        sheetToken: safeDecodeBindingSegment(segments[1]),
        refToken: `${segments[2]}:${segments[3]}`,
      };
    }
    return null;
  }

  function resolveCellSpec(
    rawSpec: string
  ):
    | {
        ok: true;
        target: ResolvedCellTarget;
      }
    | { ok: false; reason: string } {
    const trimmed = String(rawSpec ?? '').trim();
    if (!trimmed) {
      return { ok: false, reason: 'Empty binding specification.' };
    }
    if (trimmed.startsWith('base:')) {
      const baseRes = resolveBaseTarget(trimmed);
      if (!baseRes.ok) return baseRes;
      return { ok: true, target: baseRes.target };
    }

    const parts = splitSheetBindingQualifier(trimmed);
    if (!parts) {
      return { ok: false, reason: `Malformed cell binding spec "${rawSpec}".` };
    }

    const coords = a1ToCellCoords(parts.refToken.replace(/\$/g, ''));
    if (!coords) {
      return { ok: false, reason: `Invalid A1 cell coordinate "${parts.refToken}" in "${rawSpec}".` };
    }

    const wbEntry = resolveEffectiveWorkbookEntry(parts.unitToken);
    if (!wbEntry) {
      return {
        ok: false,
        reason: parts.unitToken
          ? `Workbook "${parts.unitToken}" is not registered.`
          : 'No workbook registered in binding engine.',
      };
    }

    const sheetEntry = resolveSheetInWorkbook(
      wbEntry.snapshot,
      parts.sheetToken,
      wbEntry.defaultSheetId
    );
    if (!sheetEntry) {
      return {
        ok: false,
        reason: `Worksheet "${parts.sheetToken ?? wbEntry.defaultSheetId ?? ''}" not found in workbook "${wbEntry.unitId}".`,
      };
    }

    const canonicalSheetId = sheetEntry.sheet.id ?? sheetEntry.sheetKey;
    return {
      ok: true,
      target: {
        kind: 'sheet-cell',
        rawSpec: trimmed,
        unitId: wbEntry.unitId,
        sheetKey: sheetEntry.sheetKey,
        sheetId: canonicalSheetId,
        row: coords.row,
        col: coords.col,
        cellA1: cellCoordsToA1(coords.row, coords.col),
      },
    };
  }

  function resolveRangeSpec(
    rawSpec: string
  ):
    | {
        ok: true;
        target: IParsedSheetRangeTarget;
      }
    | { ok: false; reason: string } {
    const trimmed = String(rawSpec ?? '').trim();
    if (!trimmed) {
      return { ok: false, reason: 'Empty range binding specification.' };
    }
    const parts = splitSheetBindingQualifier(trimmed);
    if (!parts) {
      return { ok: false, reason: `Malformed range binding spec "${rawSpec}".` };
    }

    const cleanRef = parts.refToken.replace(/\$/g, '');
    const parsedRange = cleanRef.includes(':')
      ? parseA1Range(cleanRef)
      : (() => {
          const single = a1ToCellCoords(cleanRef);
          return single
            ? {
                startRow: single.row,
                endRow: single.row,
                startColumn: single.col,
                endColumn: single.col,
              }
            : null;
        })();

    if (!parsedRange) {
      return { ok: false, reason: `Invalid A1 range "${parts.refToken}" in "${rawSpec}".` };
    }

    const wbEntry = resolveEffectiveWorkbookEntry(parts.unitToken);
    if (!wbEntry) {
      return {
        ok: false,
        reason: parts.unitToken
          ? `Workbook "${parts.unitToken}" is not registered.`
          : 'No workbook registered in binding engine.',
      };
    }

    const sheetEntry = resolveSheetInWorkbook(
      wbEntry.snapshot,
      parts.sheetToken,
      wbEntry.defaultSheetId
    );
    if (!sheetEntry) {
      return {
        ok: false,
        reason: `Worksheet "${parts.sheetToken ?? ''}" not found in workbook "${wbEntry.unitId}".`,
      };
    }

    const canonicalSheetId = sheetEntry.sheet.id ?? sheetEntry.sheetKey;
    const rangeA1 =
      parsedRange.startRow === parsedRange.endRow &&
      parsedRange.startColumn === parsedRange.endColumn
        ? cellCoordsToA1(parsedRange.startRow, parsedRange.startColumn)
        : `${cellCoordsToA1(parsedRange.startRow, parsedRange.startColumn)}:${cellCoordsToA1(
            parsedRange.endRow,
            parsedRange.endColumn
          )}`;

    return {
      ok: true,
      target: {
        kind: 'sheet-range',
        rawSpec: trimmed,
        unitId: wbEntry.unitId,
        sheetKey: sheetEntry.sheetKey,
        sheetId: canonicalSheetId,
        startRow: parsedRange.startRow,
        endRow: parsedRange.endRow,
        startCol: parsedRange.startColumn,
        endCol: parsedRange.endColumn,
        rangeA1,
      },
    };
  }

  function computeCellStateFromTarget(target: ResolvedCellTarget): IBoundCellState {
    if (target.kind === 'base-cell') {
      const base = bases.get(target.unitId)!;
      const table = base.tables[target.tableId]!;
      const record = table.records[target.recordId]!;
      const field = table.fields[target.fieldId]!;
      const resolvedVal = resolveBaseCellValue(base, table.id, record, field);
      const displayText = formatBaseCellValue(base, table.id, field, resolvedVal);
      const rowIdx = Math.max(0, (table.recordOrder ?? []).indexOf(record.id));
      const colIdx = Math.max(0, (table.fieldOrder ?? []).indexOf(field.id));
      return {
        kind: 'base',
        unitId: target.unitId,
        sheetId: table.id,
        tableId: table.id,
        recordId: record.id,
        fieldId: field.id,
        cellA1: `${record.id}:${field.id}`,
        row: rowIdx,
        col: colIdx,
        rawValue: resolvedVal ?? null,
        displayText: displayText ?? '',
        formula: field.type === 'formula' ? (field.config?.formula ?? null) : null,
      };
    }

    const wbEntry = workbooks.get(target.unitId)!;
    const sheet = wbEntry.snapshot.sheets?.[target.sheetKey];
    const cell = sheet?.cellData?.[target.row]?.[target.col];
    const formatted = formatSheetCellDisplayText(wbEntry.snapshot, cell);
    return {
      kind: 'sheet',
      unitId: target.unitId,
      sheetId: target.sheetId,
      cellA1: target.cellA1,
      row: target.row,
      col: target.col,
      rawValue: formatted.rawValue,
      displayText: formatted.displayText,
      formula: formatted.formula,
    };
  }

  function computeRangeStateFromTarget(target: IParsedSheetRangeTarget): IBoundRangeState {
    const wbEntry = workbooks.get(target.unitId)!;
    const sheet = wbEntry.snapshot.sheets?.[target.sheetKey];
    const values: unknown[][] = [];
    const displayGrid: string[][] = [];

    for (let r = target.startRow; r <= target.endRow; r++) {
      const rowVals: unknown[] = [];
      const rowDisp: string[] = [];
      for (let c = target.startCol; c <= target.endCol; c++) {
        const cell = sheet?.cellData?.[r]?.[c];
        const formatted = formatSheetCellDisplayText(wbEntry.snapshot, cell);
        rowVals.push(formatted.rawValue);
        rowDisp.push(formatted.displayText);
      }
      values.push(rowVals);
      displayGrid.push(rowDisp);
    }

    const headers = displayGrid.length > 0 ? [...displayGrid[0]] : [];
    return {
      unitId: target.unitId,
      sheetId: target.sheetId,
      rangeA1: target.rangeA1,
      values,
      displayGrid,
      headers,
      rowCount: values.length,
      colCount: values[0]?.length ?? 0,
    };
  }

  function canonicalCellTargetKey(target: ResolvedCellTarget): string {
    if (target.kind === 'base-cell') {
      return `base:${target.unitId}:${target.tableId}:${target.recordId}:${target.fieldId}`;
    }
    return `sheet:${target.unitId}:${target.sheetId}:${target.cellA1}`;
  }

  function writeResolvedTarget(target: ResolvedCellTarget, nextValue: unknown): void {
    if (target.kind === 'base-cell') {
      const base = bases.get(target.unitId);
      const table = base?.tables?.[target.tableId];
      const record = table?.records?.[target.recordId];
      const field = table?.fields?.[target.fieldId];
      if (!base || !table || !record || !field) return;
      if (isComputedBaseField(field.type)) {
        throw new Error(`Cannot write directly to computed Base field "${field.name}" (${field.type}).`);
      }

      const prevCells = { ...record.cells };
      let coerced: BaseCellValue = nextValue as BaseCellValue;
      if (
        (field.type === 'number' ||
          field.type === 'currency' ||
          field.type === 'percent' ||
          field.type === 'rating') &&
        typeof nextValue === 'string' &&
        nextValue.trim() !== ''
      ) {
        const parsed = Number(nextValue.trim());
        if (Number.isFinite(parsed)) coerced = parsed;
      } else if (field.type === 'checkbox') {
        coerced =
          nextValue === true ||
          nextValue === 1 ||
          String(nextValue).toUpperCase() === 'TRUE' ||
          String(nextValue) === '1';
      }

      record.cells = {
        ...record.cells,
        [field.id]: coerced,
      };
      record.lastModifiedTime = new Date().toISOString().replace('T', ' ').slice(0, 19);
      base.rev = (base.rev ?? 1) + 1;
      if ((base.automations?.length ?? 0) > 0) {
        runBaseAutomationsInPlaceSync(base, {
          trigger: 'recordUpdated',
          tableId: table.id,
          recordId: record.id,
          changedFieldIds: [field.id],
          previousCells: prevCells,
        });
      }
      return;
    }

    const wbEntry = workbooks.get(target.unitId);
    const sheet = wbEntry?.snapshot.sheets?.[target.sheetKey];
    if (!wbEntry || !sheet) return;
    sheet.cellData = sheet.cellData ?? {};
    sheet.cellData[target.row] = sheet.cellData[target.row] ?? {};
    const existing = sheet.cellData[target.row][target.col];
    sheet.cellData[target.row][target.col] = buildCellDataFromInput(nextValue, existing);
    evaluateWorkbookAllSheets(wbEntry.snapshot);
  }

  function detachAllDomInputListeners(): void {
    for (const entry of attachedDomListeners.values()) {
      entry.cleanup();
    }
    attachedDomListeners.clear();
  }

  function attachDomInputListeners(): void {
    if (disposed || paused) return;
    detachAllDomInputListeners();
    const modelNodes = collectMatchingDomElements(
      boundContainers,
      'data-univer-cell-model',
      'univerCellModel'
    );

    for (const { el, rawSpec } of modelNodes) {
      if (typeof el.addEventListener !== 'function') continue;
      const resolved = resolveCellSpec(rawSpec);
      if (!resolved.ok) continue;

      const onDomChange = () => {
        if (disposed || syncing) return;
        const domVal = readInputControlValue(el);
        if (paused) {
          pendingEdits.set(rawSpec, domVal);
          return;
        }
        syncing = true;
        try {
          const fresh = resolveCellSpec(rawSpec);
          if (fresh.ok) {
            writeResolvedTarget(fresh.target, domVal);
          }
        } finally {
          syncing = false;
        }
        syncAllToDomAndSubscribers(el, true);
      };

      el.addEventListener('input', onDomChange);
      el.addEventListener('change', onDomChange);
      attachedDomListeners.set(el, {
        rawSpec,
        cleanup: () => {
          el.removeEventListener?.('input', onDomChange);
          el.removeEventListener?.('change', onDomChange);
        },
      });
    }
  }

  function syncAllToDomAndSubscribers(
    activeSourceEl?: IDomElementLike,
    forceEvenIfPaused = false
  ): void {
    if (disposed || syncing || (paused && !forceEvenIfPaused)) return;
    syncing = true;
    try {
      // 1. data-univer-cell-text
      const textNodes = collectMatchingDomElements(
        boundContainers,
        'data-univer-cell-text',
        'univerCellText'
      );
      for (const { el, rawSpec } of textNodes) {
        const res = resolveCellSpec(rawSpec);
        if (!res.ok) continue;
        const st = computeCellStateFromTarget(res.target);
        if (el.textContent !== st.displayText) {
          el.textContent = st.displayText;
        }
      }

      // 2. data-univer-cell-model
      const modelNodes = collectMatchingDomElements(
        boundContainers,
        'data-univer-cell-model',
        'univerCellModel'
      );
      for (const { el, rawSpec } of modelNodes) {
        if (el === activeSourceEl) continue;
        const res = resolveCellSpec(rawSpec);
        if (!res.ok) continue;
        const st = computeCellStateFromTarget(res.target);
        writeInputControlValue(el, st);
      }

      // 3. data-univer-cell-subscribe (dispatches 'univer:cell-change' DOM CustomEvent on change)
      const cellSubNodes = collectMatchingDomElements(
        boundContainers,
        'data-univer-cell-subscribe',
        'univerCellSubscribe'
      );
      for (const { el, rawSpec } of cellSubNodes) {
        const res = resolveCellSpec(rawSpec);
        if (!res.ok) continue;
        const st = computeCellStateFromTarget(res.target);
        const sig = JSON.stringify([st.rawValue, st.displayText, st.formula]);
        if (lastDispatchedCellSig.get(el as object) !== sig) {
          lastDispatchedCellSig.set(el as object, sig);
          el.dispatchEvent?.(createDomCustomEvent('univer:cell-change', st));
        }
      }

      // 4. data-univer-range-text
      const rangeTextNodes = collectMatchingDomElements(
        boundContainers,
        'data-univer-range-text',
        'univerRangeText'
      );
      for (const { el, rawSpec } of rangeTextNodes) {
        const res = resolveRangeSpec(rawSpec);
        if (!res.ok) continue;
        const st = computeRangeStateFromTarget(res.target);
        const htmlRows = st.displayGrid
          .map(
            (r, ri) =>
              `<tr>${r
                .map((c) =>
                  ri === 0 ? `<th>${escapeHtml(c)}</th>` : `<td>${escapeHtml(c)}</td>`
                )
                .join('')}</tr>`
          )
          .join('');
        el.innerHTML = `<table data-univer-bound-range="${escapeHtml(st.rangeA1)}"><tbody>${htmlRows}</tbody></table>`;
      }

      // 5. data-univer-range-subscribe (dispatches 'univer:range-change' DOM CustomEvent on change)
      const rangeSubNodes = collectMatchingDomElements(
        boundContainers,
        'data-univer-range-subscribe',
        'univerRangeSubscribe'
      );
      for (const { el, rawSpec } of rangeSubNodes) {
        const res = resolveRangeSpec(rawSpec);
        if (!res.ok) continue;
        const st = computeRangeStateFromTarget(res.target);
        const sig = JSON.stringify([st.values, st.displayGrid]);
        if (lastDispatchedRangeSig.get(el as object) !== sig) {
          lastDispatchedRangeSig.set(el as object, sig);
          el.dispatchEvent?.(createDomCustomEvent('univer:range-change', st));
        }
      }

      // 6. Programmatic cell subscribers
      for (const sub of Array.from(cellSubscribers)) {
        const res = resolveCellSpec(sub.rawSpec);
        if (!res.ok) continue;
        const st = computeCellStateFromTarget(res.target);
        const sig = JSON.stringify([st.rawValue, st.displayText, st.formula]);
        if (sig !== sub.lastSig) {
          sub.lastSig = sig;
          sub.listener(st);
        }
      }

      // 7. Programmatic range subscribers
      for (const sub of Array.from(rangeSubscribers)) {
        const res = resolveRangeSpec(sub.rawSpec);
        if (!res.ok) continue;
        const st = computeRangeStateFromTarget(res.target);
        const sig = JSON.stringify([st.values, st.displayGrid]);
        if (sig !== sub.lastSig) {
          sub.lastSig = sig;
          sub.listener(st);
        }
      }
    } finally {
      syncing = false;
    }
  }

  const engine: IHtmlDataBindingEngine = {
    registerWorkbook(unitId, workbookSnapshot, regOptions) {
      const cleanId = unitId.trim();
      if (!cleanId) {
        throw new Error('registerWorkbook requires a non-empty unitId.');
      }
      const cloned = deepCloneSnapshot(workbookSnapshot) as IWorkbookData;
      cloned.id = cloned.id || cleanId;
      cloned.sheets = cloned.sheets ?? {};
      cloned.sheetOrder = cloned.sheetOrder ?? Object.keys(cloned.sheets);
      evaluateWorkbookAllSheets(cloned);

      workbooks.set(cleanId, {
        snapshot: cloned,
        defaultSheetId: regOptions?.defaultSheetId,
      });
      if (regOptions?.isDefault || !defaultUnitId) {
        defaultUnitId = cleanId;
      }

      attachDomInputListeners();
      syncAllToDomAndSubscribers();
      return deepCloneSnapshot(cloned);
    },

    registerBase(unitId, baseSnapshot, regOptions) {
      const cleanId = unitId.trim();
      if (!cleanId) {
        throw new Error('registerBase requires a non-empty unitId.');
      }
      const cloned = deepCloneSnapshot(baseSnapshot);
      cloned.id = cloned.id || cleanId;
      bases.set(cleanId, cloned);
      if (regOptions?.isDefault && !defaultUnitId) {
        defaultUnitId = cleanId;
      }

      attachDomInputListeners();
      syncAllToDomAndSubscribers();
      return deepCloneSnapshot(cloned);
    },

    getWorkbookSnapshot(unitId) {
      const entry = resolveEffectiveWorkbookEntry(unitId);
      return entry ? deepCloneSnapshot(entry.snapshot) : undefined;
    },

    getBaseSnapshot(unitId) {
      if (unitId) {
        const direct = bases.get(unitId);
        return direct ? deepCloneSnapshot(direct) : undefined;
      }
      const first = bases.values().next();
      return !first.done ? deepCloneSnapshot(first.value) : undefined;
    },

    bindContainer(container) {
      const domNode = container as unknown as IDomElementLike;
      boundContainers.add(domNode);
      attachDomInputListeners();
      syncAllToDomAndSubscribers();
      return () => {
        boundContainers.delete(domNode);
        attachDomInputListeners();
      };
    },

    getCellState(spec) {
      const res = resolveCellSpec(spec);
      if (!res.ok) {
        throw new Error(res.reason);
      }
      return computeCellStateFromTarget(res.target);
    },

    getRangeState(spec) {
      const res = resolveRangeSpec(spec);
      if (!res.ok) {
        throw new Error(res.reason);
      }
      return computeRangeStateFromTarget(res.target);
    },

    setCellValue(spec, value) {
      if (disposed) return;
      if (paused) {
        pendingEdits.set(spec, value);
        return;
      }
      const res = resolveCellSpec(spec);
      if (!res.ok) {
        throw new Error(res.reason);
      }
      writeResolvedTarget(res.target, value);
      syncAllToDomAndSubscribers(undefined, true);
    },

    queuePendingCellEdit(spec, value) {
      if (disposed) return;
      pendingEdits.set(spec, value);
    },

    insertRowsWithValues(rangeSpec, rows) {
      if (disposed) {
        throw new Error('Cannot insertRowsWithValues on a disposed HtmlDataBindingEngine.');
      }
      const res = resolveRangeSpec(rangeSpec);
      if (!res.ok) {
        throw new Error(res.reason);
      }
      const target = res.target;
      const wbEntry = workbooks.get(target.unitId)!;
      const sheet = wbEntry.snapshot.sheets?.[target.sheetKey];
      if (!sheet) {
        throw new Error(`Worksheet "${target.sheetKey}" not found.`);
      }

      const rowDelta = Array.isArray(rows) ? rows.length : 0;
      const insertAtRow =
        target.endRow > target.startRow ? target.endRow + 1 : target.startRow;

      if (rowDelta > 0) {
        const srcCells = sheet.cellData ?? {};
        const nextCells: Record<number, Record<number, ICellData>> = {};
        const existingRows = Object.keys(srcCells)
          .map(Number)
          .filter((n) => Number.isFinite(n))
          .sort((a, b) => a - b);

        // 1-based anchor row so aggregate formulas covering the range (e.g. SUM(B2:B3)) widen cleanly
        const expandedRow1Based =
          target.endRow > target.startRow
            ? target.endRow + 1
            : Math.max(1, insertAtRow);

        for (const r of existingRows) {
          const dstRow = r < insertAtRow ? r : r + rowDelta;
          const clonedRow: Record<number, ICellData> = {};
          for (const [ck, rawCell] of Object.entries(srcCells[r] ?? {})) {
            const c = Number(ck);
            if (!Number.isFinite(c) || !rawCell) continue;
            const clonedCell = deepCloneSnapshot(rawCell as ICellData);
            if (clonedCell.f) {
              clonedCell.f = shiftFormulaOnRowInsert(
                clonedCell.f,
                expandedRow1Based,
                rowDelta
              );
            }
            clonedRow[c] = clonedCell;
          }
          nextCells[dstRow] = clonedRow;
        }

        rows.forEach((rowValues, rIdx) => {
          const dstRow = insertAtRow + rIdx;
          nextCells[dstRow] = nextCells[dstRow] ?? {};
          (rowValues ?? []).forEach((val, cIdx) => {
            nextCells[dstRow][target.startCol + cIdx] = buildCellDataFromInput(val);
          });
        });

        sheet.cellData = nextCells;
        sheet.rowCount = Math.max(sheet.rowCount ?? 50, insertAtRow + rowDelta + 16);

        // Widen bound DOM range attributes & programmatic range subscribers covering the expanded table range
        const widenRangeSpecIfMatching = (rawSpecStr: string): string => {
          const rRes = resolveRangeSpec(rawSpecStr);
          if (
            !rRes.ok ||
            rRes.target.unitId !== target.unitId ||
            rRes.target.sheetKey !== target.sheetKey
          ) {
            return rawSpecStr;
          }
          // Convert 0-based rows to 1-based for shiftFormulaOnRowInsert range widening
          const start1 = rRes.target.startRow + 1;
          const end1 = rRes.target.endRow + 1;
          if (end1 < expandedRow1Based) return rawSpecStr;
          const nextStart0 =
            start1 > expandedRow1Based ? rRes.target.startRow + rowDelta : rRes.target.startRow;
          const nextEnd0 = rRes.target.endRow + rowDelta;
          const nextRangeA1 = `${cellCoordsToA1(nextStart0, rRes.target.startCol)}:${cellCoordsToA1(
            nextEnd0,
            rRes.target.endCol
          )}`;
          return `${rRes.target.unitId}:${rRes.target.sheetKey}:${nextRangeA1}`;
        };

        for (const attrDef of [
          { attr: 'data-univer-range-subscribe', datasetKey: 'univerRangeSubscribe' },
          { attr: 'data-univer-range-text', datasetKey: 'univerRangeText' },
        ]) {
          const matchedDom = collectMatchingDomElements(
            boundContainers,
            attrDef.attr,
            attrDef.datasetKey
          );
          for (const { el, rawSpec } of matchedDom) {
            const widened = widenRangeSpecIfMatching(rawSpec);
            if (widened !== rawSpec) {
              el.setAttribute?.(attrDef.attr, widened);
              if (el.dataset) el.dataset[attrDef.datasetKey] = widened;
            }
          }
        }

        for (const sub of rangeSubscribers) {
          sub.rawSpec = widenRangeSpecIfMatching(sub.rawSpec);
        }

        // Also shift downstream bound cell attributes & cellSubscribers (row >= insertAtRow -> row + rowDelta)
        const shiftCellSpecIfDownstream = (rawSpecStr: string): string => {
          const cRes = resolveCellSpec(rawSpecStr);
          if (
            !cRes.ok ||
            cRes.target.kind !== 'sheet-cell' ||
            cRes.target.unitId !== target.unitId ||
            cRes.target.sheetKey !== target.sheetKey ||
            cRes.target.row < insertAtRow
          ) {
            return rawSpecStr;
          }
          const nextCellA1 = cellCoordsToA1(cRes.target.row + rowDelta, cRes.target.col);
          return `${cRes.target.unitId}:${cRes.target.sheetKey}:${nextCellA1}`;
        };

        for (const attrDef of [
          { attr: 'data-univer-cell-text', datasetKey: 'univerCellText' },
          { attr: 'data-univer-cell-model', datasetKey: 'univerCellModel' },
          { attr: 'data-univer-cell-subscribe', datasetKey: 'univerCellSubscribe' },
        ]) {
          const matchedDom = collectMatchingDomElements(
            boundContainers,
            attrDef.attr,
            attrDef.datasetKey
          );
          for (const { el, rawSpec } of matchedDom) {
            const shifted = shiftCellSpecIfDownstream(rawSpec);
            if (shifted !== rawSpec) {
              el.setAttribute?.(attrDef.attr, shifted);
              if (el.dataset) el.dataset[attrDef.datasetKey] = shifted;
            }
          }
        }

        for (const sub of cellSubscribers) {
          sub.rawSpec = shiftCellSpecIfDownstream(sub.rawSpec);
        }

        if (!paused) {
          attachDomInputListeners();
        }
        evaluateWorkbookAllSheets(wbEntry.snapshot);
        syncAllToDomAndSubscribers(undefined, true);
      }

      return {
        unitId: target.unitId,
        sheetId: target.sheetId,
        insertedRowIndex: insertAtRow,
        insertedCount: rowDelta,
      };
    },

    onCellChange(spec, listener) {
      const res = resolveCellSpec(spec);
      let initialSig = '';
      if (res.ok) {
        const st = computeCellStateFromTarget(res.target);
        initialSig = JSON.stringify([st.rawValue, st.displayText, st.formula]);
      }
      const entry = { rawSpec: spec, lastSig: initialSig, listener };
      cellSubscribers.add(entry);
      return () => {
        cellSubscribers.delete(entry);
      };
    },

    onRangeChange(spec, listener) {
      const res = resolveRangeSpec(spec);
      let initialSig = '';
      if (res.ok) {
        const st = computeRangeStateFromTarget(res.target);
        initialSig = JSON.stringify([st.values, st.displayGrid]);
      }
      const entry = { rawSpec: spec, lastSig: initialSig, listener };
      rangeSubscribers.add(entry);
      return () => {
        rangeSubscribers.delete(entry);
      };
    },

    flush() {
      if (disposed) return;
      if (pendingEdits.size > 0) {
        const entries = Array.from(pendingEdits.entries());
        pendingEdits.clear();
        for (const [spec, val] of entries) {
          const res = resolveCellSpec(spec);
          if (res.ok) {
            writeResolvedTarget(res.target, val);
          }
        }
      }
      syncAllToDomAndSubscribers(undefined, true);
    },

    prepareToLeave() {
      if (disposed) return;
      // Capture any uncommitted DOM input edits into pendingEdits before detaching listeners
      const modelNodes = collectMatchingDomElements(
        boundContainers,
        'data-univer-cell-model',
        'univerCellModel'
      );
      for (const { el, rawSpec } of modelNodes) {
        const res = resolveCellSpec(rawSpec);
        if (!res.ok) continue;
        const st = computeCellStateFromTarget(res.target);
        const domVal = readInputControlValue(el);
        const inputType = String(el.type ?? readDomAttr(el, 'type', 'type') ?? '').toLowerCase();
        const differs =
          inputType === 'checkbox'
            ? Boolean(domVal) !==
              (st.rawValue === true ||
                st.rawValue === 1 ||
                st.displayText.toUpperCase() === 'TRUE')
            : domVal !== null &&
              String(domVal) !== st.displayText &&
              String(domVal) !== String(st.rawValue ?? '');
        if (differs) {
          pendingEdits.set(rawSpec, domVal);
        }
      }

      detachAllDomInputListeners();
      paused = true;
    },

    resume() {
      if (disposed) return;
      paused = false;
      this.flush();
      attachDomInputListeners();
    },

    isPaused: () => paused,

    inspect() {
      const boundElements: IInspectedBoundElement[] = [];
      const activeSpecsSet = new Set<string>();
      const brokenRefs: IInspectedBrokenBindingRef[] = [];

      for (const def of BINDING_ATTR_DEFS) {
        const matched = collectMatchingDomElements(boundContainers, def.attr, def.datasetKey);
        const isRange = def.kind === 'range-subscribe' || def.kind === 'range-text';
        for (const { el, rawSpec } of matched) {
          const tagName = String(el.tagName ?? el.nodeName ?? 'UNKNOWN').toUpperCase();
          const elementId = el.id || readDomAttr(el, 'id', 'id') || undefined;
          if (isRange) {
            const res = resolveRangeSpec(rawSpec);
            if (res.ok) {
              activeSpecsSet.add(`range:${res.target.unitId}:${res.target.sheetId}:${res.target.rangeA1}`);
              boundElements.push({
                element: el,
                tagName,
                ...(elementId ? { elementId } : {}),
                bindingType: def.kind,
                spec: rawSpec,
                valid: true,
                resolvedUnitId: res.target.unitId,
                resolvedTarget: `${res.target.sheetId}!${res.target.rangeA1}`,
              });
            } else {
              boundElements.push({
                element: el,
                tagName,
                ...(elementId ? { elementId } : {}),
                bindingType: def.kind,
                spec: rawSpec,
                valid: false,
              });
              brokenRefs.push({
                spec: rawSpec,
                bindingType: def.kind,
                reason: res.reason,
                ...(elementId ? { elementId } : {}),
              });
            }
          } else {
            const res = resolveCellSpec(rawSpec);
            if (res.ok) {
              activeSpecsSet.add(canonicalCellTargetKey(res.target));
              boundElements.push({
                element: el,
                tagName,
                ...(elementId ? { elementId } : {}),
                bindingType: def.kind,
                spec: rawSpec,
                valid: true,
                resolvedUnitId: res.target.unitId,
                resolvedTarget:
                  res.target.kind === 'base-cell'
                    ? `${res.target.tableId}:${res.target.recordId}:${res.target.fieldId}`
                    : `${res.target.sheetId}!${res.target.cellA1}`,
              });
            } else {
              boundElements.push({
                element: el,
                tagName,
                ...(elementId ? { elementId } : {}),
                bindingType: def.kind,
                spec: rawSpec,
                valid: false,
              });
              brokenRefs.push({
                spec: rawSpec,
                bindingType: def.kind,
                reason: res.reason,
                ...(elementId ? { elementId } : {}),
              });
            }
          }
        }
      }

      for (const sub of cellSubscribers) {
        const res = resolveCellSpec(sub.rawSpec);
        if (res.ok) {
          activeSpecsSet.add(canonicalCellTargetKey(res.target));
        } else {
          brokenRefs.push({
            spec: sub.rawSpec,
            bindingType: 'subscriber',
            reason: res.reason,
          });
        }
      }

      for (const sub of rangeSubscribers) {
        const res = resolveRangeSpec(sub.rawSpec);
        if (res.ok) {
          activeSpecsSet.add(
            `range:${res.target.unitId}:${res.target.sheetId}:${res.target.rangeA1}`
          );
        } else {
          brokenRefs.push({
            spec: sub.rawSpec,
            bindingType: 'subscriber',
            reason: res.reason,
          });
        }
      }

      const domInputListeners = attachedDomListeners.size;
      const cellSubCount = cellSubscribers.size;
      const rangeSubCount = rangeSubscribers.size;

      return {
        boundElements,
        activeSpecs: Array.from(activeSpecsSet),
        brokenRefs,
        listenerCounts: {
          domInputListeners,
          cellSubscribers: cellSubCount,
          rangeSubscribers: rangeSubCount,
          total: domInputListeners + cellSubCount + rangeSubCount,
        },
        registeredWorkbooks: Array.from(workbooks.keys()),
        registeredBases: Array.from(bases.keys()),
        paused,
        disposed,
      };
    },

    dispose() {
      if (disposed) return;
      disposed = true;
      detachAllDomInputListeners();
      pendingEdits.clear();
      cellSubscribers.clear();
      rangeSubscribers.clear();
      boundContainers.clear();
    },
  };

  if (options.workbooks) {
    for (const [uid, wbOrInit] of Object.entries(options.workbooks)) {
      if (
        wbOrInit &&
        typeof wbOrInit === 'object' &&
        'snapshot' in wbOrInit &&
        wbOrInit.snapshot &&
        typeof wbOrInit.snapshot === 'object'
      ) {
        const init = wbOrInit as IHtmlDataBindingWorkbookInit;
        engine.registerWorkbook(uid, init.snapshot, {
          defaultSheetId: init.defaultSheetId,
          isDefault: uid === options.defaultUnitId,
        });
      } else {
        engine.registerWorkbook(uid, wbOrInit as Partial<IWorkbookData>, {
          isDefault: uid === options.defaultUnitId,
        });
      }
    }
  }

  if (options.bases) {
    for (const [uid, baseSnap] of Object.entries(options.bases)) {
      engine.registerBase(uid, baseSnap, {
        isDefault: uid === options.defaultUnitId,
      });
    }
  }

  if (options.container) {
    engine.bindContainer(options.container);
  }

  return engine;
}

/**
 * Mounts an HTML template or existing DOM container with reactive multi-unit two-way data binding
 * across Univer Workbooks and Bases.
 */
export function mountBoundHtmlView(
  container: HTMLElement,
  options: IMountBoundHtmlViewOptions = {}
): IBoundHtmlViewHandle {
  const domContainer = container as unknown as IDomElementLike;

  if (typeof options.html === 'string') {
    if (
      typeof Element !== 'undefined' &&
      container instanceof Element
    ) {
      container.innerHTML = options.html;
    } else {
      domContainer.innerHTML = options.html;
      if (!domContainer.children || (domContainer.children as ArrayLike<unknown>).length === 0) {
        const parsedChildren = parseHeadlessHtmlFragment(options.html);
        domContainer.children = parsedChildren;
        if (typeof domContainer.querySelectorAll !== 'function') {
          const virtualRoot = new HeadlessBoundElement('DIV');
          virtualRoot.children = parsedChildren;
          domContainer.querySelectorAll = (sel: string) => virtualRoot.querySelectorAll(sel);
          domContainer.querySelector = (sel: string) => virtualRoot.querySelector(sel);
        }
      }
    }
  }

  const engine =
    options.engine ??
    createHtmlDataBindingEngine({
      defaultUnitId: options.defaultUnitId,
      defaultSheetId: options.defaultSheetId,
      workbooks: options.workbooks,
      bases: options.bases,
    });

  if (options.engine) {
    if (options.workbooks) {
      for (const [uid, wbOrInit] of Object.entries(options.workbooks)) {
        if (wbOrInit && typeof wbOrInit === 'object' && 'snapshot' in wbOrInit) {
          const init = wbOrInit as IHtmlDataBindingWorkbookInit;
          engine.registerWorkbook(uid, init.snapshot, {
            defaultSheetId: init.defaultSheetId,
            isDefault: uid === options.defaultUnitId,
          });
        } else {
          engine.registerWorkbook(uid, wbOrInit as Partial<IWorkbookData>, {
            isDefault: uid === options.defaultUnitId,
          });
        }
      }
    }
    if (options.bases) {
      for (const [uid, baseSnap] of Object.entries(options.bases)) {
        engine.registerBase(uid, baseSnap);
      }
    }
  }

  const unbindContainer = engine.bindContainer(container);

  return {
    container,
    engine,
    registerWorkbook: engine.registerWorkbook.bind(engine),
    registerBase: engine.registerBase.bind(engine),
    getWorkbookSnapshot: engine.getWorkbookSnapshot.bind(engine),
    getBaseSnapshot: engine.getBaseSnapshot.bind(engine),
    bindContainer: engine.bindContainer.bind(engine),
    getCellState: engine.getCellState.bind(engine),
    getRangeState: engine.getRangeState.bind(engine),
    setCellValue: engine.setCellValue.bind(engine),
    queuePendingCellEdit: engine.queuePendingCellEdit.bind(engine),
    insertRowsWithValues: engine.insertRowsWithValues.bind(engine),
    onCellChange: engine.onCellChange.bind(engine),
    onRangeChange: engine.onRangeChange.bind(engine),
    flush: engine.flush.bind(engine),
    prepareToLeave: engine.prepareToLeave.bind(engine),
    resume: engine.resume.bind(engine),
    isPaused: engine.isPaused.bind(engine),
    inspect: engine.inspect.bind(engine),
    querySelector: (selector: string) => domContainer.querySelector?.(selector) ?? null,
    querySelectorAll: (selector: string) =>
      Array.from(domContainer.querySelectorAll?.(selector) ?? []),
    dispose() {
      unbindContainer();
      if (!options.engine) {
        engine.dispose();
      }
    },
  };
}

function findDomElementByIdInContainers(
  containers: Iterable<IDomElementLike>,
  elementId: string,
  targetWindow?: Record<string, unknown>
): IDomElementLike | null {
  const cleanId = elementId.trim().replace(/^#/, '');
  if (!cleanId) return null;

  for (const container of containers) {
    if (container.id === cleanId || readDomAttr(container, 'id', 'id') === cleanId) {
      return container;
    }
    if (typeof container.querySelector === 'function') {
      try {
        const hit = container.querySelector(`#${cleanId}`) as IDomElementLike | null;
        if (hit) return hit;
      } catch {
        // Fallback to manual tree walk below
      }
    }
    let found: IDomElementLike | null = null;
    walkDomSubtree(container, (node) => {
      if (found) return;
      if (node.id === cleanId || readDomAttr(node, 'id', 'id') === cleanId) {
        found = node;
      }
    });
    if (found) return found;
  }

  const docLike = (targetWindow?.document ?? (globalThis as Record<string, unknown>).document) as
    | { getElementById?: (id: string) => unknown }
    | undefined;
  if (docLike && typeof docLike.getElementById === 'function') {
    const byId = docLike.getElementById(cleanId) as IDomElementLike | null;
    if (byId) return byId;
  }

  return null;
}

function readCellBindingSpecFromElement(el: IDomElementLike): string | null {
  return (
    readDomAttr(el, 'data-univer-cell-subscribe', 'univerCellSubscribe') ??
    readDomAttr(el, 'data-univer-cell-text', 'univerCellText') ??
    readDomAttr(el, 'data-univer-cell-model', 'univerCellModel') ??
    readDomAttr(el, 'data-univer-cell', 'univerCell')
  );
}

function readRangeBindingSpecFromElement(el: IDomElementLike): string | null {
  return (
    readDomAttr(el, 'data-univer-range-subscribe', 'univerRangeSubscribe') ??
    readDomAttr(el, 'data-univer-range-text', 'univerRangeText') ??
    readDomAttr(el, 'data-univer-range', 'univerRange')
  );
}

/**
 * Installs a `window.univerBinding` bridge over an `IHtmlDataBindingEngine`,
 * emitting initial state synchronously upon `subscribeCellById` / `subscribeRangeById` registration
 * and emitting subsequent updates whenever bound cell/range values change.
 */
export function installWindowUniverBindingBridge(
  engine: IHtmlDataBindingEngine,
  options?: {
    targetWindow?: Record<string, unknown>;
    containers?: Iterable<HTMLElement>;
  }
): {
  bridge: IWindowUniverBindingBridge;
  dispose: () => void;
} {
  const hostObj =
    options?.targetWindow ??
    (typeof window !== 'undefined'
      ? (window as unknown as Record<string, unknown>)
      : (globalThis as unknown as Record<string, unknown>));
  const hadPrevious = Object.prototype.hasOwnProperty.call(hostObj, 'univerBinding');
  const previousBridge = hostObj.univerBinding;
  const activeDisposers = new Set<() => void>();

  const getContainers = (): IDomElementLike[] => {
    const list: IDomElementLike[] = [];
    if (options?.containers) {
      for (const c of options.containers) {
        list.push(c as unknown as IDomElementLike);
      }
    }
    return list;
  };

  const resolveCellSpecOrElement = (specOrElementId: string): string => {
    const el = findDomElementByIdInContainers(getContainers(), specOrElementId, hostObj);
    if (el) {
      const attrSpec = readCellBindingSpecFromElement(el);
      if (attrSpec) return attrSpec;
    }
    return specOrElementId;
  };

  const resolveRangeSpecOrElement = (specOrElementId: string): string => {
    const el = findDomElementByIdInContainers(getContainers(), specOrElementId, hostObj);
    if (el) {
      const attrSpec = readRangeBindingSpecFromElement(el);
      if (attrSpec) return attrSpec;
    }
    return specOrElementId;
  };

  const bridge: IWindowUniverBindingBridge = {
    subscribeCellById(elementId, callback) {
      const el = findDomElementByIdInContainers(getContainers(), elementId, hostObj);
      const spec = el ? readCellBindingSpecFromElement(el) : null;
      const resolvedSpec = spec ?? elementId;
      const initialState = engine.getCellState(resolvedSpec);
      callback(initialState);
      const unsub = engine.onCellChange(resolvedSpec, callback);
      activeDisposers.add(unsub);
      return () => {
        activeDisposers.delete(unsub);
        unsub();
      };
    },

    subscribeRangeById(elementId, callback) {
      const el = findDomElementByIdInContainers(getContainers(), elementId, hostObj);
      const spec = el ? readRangeBindingSpecFromElement(el) : null;
      const resolvedSpec = spec ?? elementId;
      const initialState = engine.getRangeState(resolvedSpec);
      callback(initialState);
      const unsub = engine.onRangeChange(resolvedSpec, callback);
      activeDisposers.add(unsub);
      return () => {
        activeDisposers.delete(unsub);
        unsub();
      };
    },

    getCellState(specOrElementId) {
      return engine.getCellState(resolveCellSpecOrElement(specOrElementId));
    },

    getRangeState(specOrElementId) {
      return engine.getRangeState(resolveRangeSpecOrElement(specOrElementId));
    },

    setCellValue(specOrElementId, value) {
      engine.setCellValue(resolveCellSpecOrElement(specOrElementId), value);
    },

    insertRowsWithValues(rangeSpecOrElementId, rows) {
      return engine.insertRowsWithValues(resolveRangeSpecOrElement(rangeSpecOrElementId), rows);
    },
  };

  hostObj.univerBinding = bridge;

  return {
    bridge,
    dispose() {
      for (const unsub of Array.from(activeDisposers)) {
        unsub();
      }
      activeDisposers.clear();
      if (hostObj.univerBinding === bridge) {
        if (hadPrevious) {
          hostObj.univerBinding = previousBridge;
        } else {
          delete hostObj.univerBinding;
        }
      }
    },
  };
}

function extractUnitIdsFromBindingHtml(html: string): string[] {
  const parsedRoot = new HeadlessBoundElement('DIV');
  parsedRoot.innerHTML = html;
  const unitIds = new Set<string>();

  for (const def of BINDING_ATTR_DEFS) {
    const matched = collectMatchingDomElements([parsedRoot], def.attr, def.datasetKey);
    for (const { rawSpec } of matched) {
      const trimmed = rawSpec.trim();
      if (!trimmed) continue;
      if (trimmed.startsWith('base:')) {
        const parts = trimmed.split(':');
        if (parts[1]) {
          const decoded = safeDecodeBindingSegment(parts[1].trim());
          if (decoded) unitIds.add(decoded);
        }
        continue;
      }
      const bangIdx = trimmed.lastIndexOf('!');
      if (bangIdx > 0) {
        const left = trimmed.slice(0, bangIdx).trim();
        if (!left.startsWith("'")) {
          const colonIdx = left.indexOf(':');
          if (colonIdx > 0) {
            const decoded = safeDecodeBindingSegment(left.slice(0, colonIdx).trim());
            if (decoded) unitIds.add(decoded);
          }
        }
        continue;
      }
      const segs = trimmed.split(':').map((s) => s.trim());
      if (segs.length === 4) {
        const decoded = safeDecodeBindingSegment(segs[0]);
        if (decoded) unitIds.add(decoded);
      } else if (segs.length === 3) {
        const isSheetRange = Boolean(a1ToCellCoords(segs[1]) && a1ToCellCoords(segs[2]));
        if (!isSheetRange) {
          const decoded = safeDecodeBindingSegment(segs[0]);
          if (decoded) unitIds.add(decoded);
        }
      }
    }
  }

  return Array.from(unitIds);
}

function isHtmlDataBindingEngineInstance(val: unknown): val is IHtmlDataBindingEngine {
  return Boolean(
    val &&
      typeof val === 'object' &&
      typeof (val as IHtmlDataBindingEngine).getCellState === 'function' &&
      typeof (val as IHtmlDataBindingEngine).bindContainer === 'function'
  );
}

function createBindingAbortError(signal?: AbortSignal): Error {
  if (signal?.reason instanceof Error) {
    return signal.reason;
  }
  if (typeof DOMException === 'function') {
    return new DOMException('HTML view rendering was aborted.', 'AbortError');
  }
  const err = new Error('HTML view rendering was aborted.');
  err.name = 'AbortError';
  return err;
}

/**
 * Renders an isolated/bound HTML view with async `loadEngine(unitId, signal)` resolution,
 * `AbortSignal` cancellation, `window.univerBinding` bridge installation, and `{ flush, prepareToLeave, resume, inspect: { open }, dispose }`.
 */
export async function renderHtmlView(
  options: IRenderHtmlViewOptions
): Promise<IRenderedHtmlViewHandle> {
  const { container, html, loadEngine, onError, signal, targetWindow } = options;

  if (signal?.aborted) {
    throw createBindingAbortError(signal);
  }

  let primaryEngine: IHtmlDataBindingEngine | null = options.engine ?? null;
  let ownsEngine = !options.engine;

  if (loadEngine) {
    const referencedUnitIds = extractUnitIdsFromBindingHtml(html);
    const unitIdsToLoad = referencedUnitIds.length > 0 ? referencedUnitIds : ['default'];

    for (const uid of unitIdsToLoad) {
      if (signal?.aborted) {
        if (ownsEngine && primaryEngine) primaryEngine.dispose();
        throw createBindingAbortError(signal);
      }

      try {
        const loaded = await loadEngine(uid, signal);
        if (signal?.aborted) {
          if (ownsEngine && primaryEngine) primaryEngine.dispose();
          throw createBindingAbortError(signal);
        }

        if (isHtmlDataBindingEngineInstance(loaded)) {
          if (!primaryEngine) {
            primaryEngine = loaded;
            ownsEngine = false;
          } else if (primaryEngine !== loaded) {
            const snap = loaded.getWorkbookSnapshot(uid) ?? loaded.getWorkbookSnapshot();
            if (snap) {
              primaryEngine.registerWorkbook(uid, snap);
            }
            const baseSnap = loaded.getBaseSnapshot(uid) ?? loaded.getBaseSnapshot();
            if (baseSnap) {
              primaryEngine.registerBase(uid, baseSnap);
            }
          }
        } else if (loaded && typeof loaded === 'object') {
          if (!primaryEngine) {
            primaryEngine = createHtmlDataBindingEngine();
            ownsEngine = true;
          }
          if ('tables' in (loaded as Record<string, unknown>)) {
            const baseSnap = loaded as IBaseUnitData;
            primaryEngine.registerBase(uid === 'default' ? baseSnap.id || uid : uid, baseSnap);
          } else {
            const wbSnap = loaded as Partial<IWorkbookData>;
            primaryEngine.registerWorkbook(uid === 'default' ? wbSnap.id || uid : uid, wbSnap);
          }
        }
      } catch (err) {
        if (signal?.aborted || (err instanceof Error && err.name === 'AbortError')) {
          if (ownsEngine && primaryEngine) primaryEngine.dispose();
          throw err instanceof Error ? err : createBindingAbortError(signal);
        }
        const normalizedErr = err instanceof Error ? err : new Error(String(err));
        if (onError) {
          onError(normalizedErr);
        } else {
          if (ownsEngine && primaryEngine) primaryEngine.dispose();
          throw normalizedErr;
        }
      }
    }
  }

  if (signal?.aborted) {
    if (ownsEngine && primaryEngine) primaryEngine.dispose();
    throw createBindingAbortError(signal);
  }

  const finalEngine = primaryEngine ?? createHtmlDataBindingEngine();
  const mounted = mountBoundHtmlView(container, {
    html,
    engine: finalEngine,
  });

  const bridgeHandle = installWindowUniverBindingBridge(finalEngine, {
    targetWindow,
    containers: [container],
  });

  let disposed = false;
  const disposeView = () => {
    if (disposed) return;
    disposed = true;
    signal?.removeEventListener?.('abort', onAbort);
    bridgeHandle.dispose();
    mounted.dispose();
    if (ownsEngine) {
      finalEngine.dispose();
    }
  };

  const onAbort = () => {
    disposeView();
  };
  signal?.addEventListener?.('abort', onAbort, { once: true });

  return {
    container,
    engine: finalEngine,
    bindingBridge: bridgeHandle.bridge,
    flush: () => mounted.flush(),
    prepareToLeave: () => mounted.prepareToLeave(),
    resume: () => mounted.resume(),
    inspect: {
      open() {
        const domLike = container as unknown as IDomElementLike;
        domLike.setAttribute?.('data-univer-inspect-open', 'true');
        return {
          ...mounted.inspect(),
          opened: true as const,
        };
      },
    },
    dispose: disposeView,
  };
}
