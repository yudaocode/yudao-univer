import type {
  ICellData,
  IDocumentData,
  IRange,
  IStyleData,
  IWorkbookData,
  IWorksheetData,
  Nullable,
} from '@univerjs/core';
import {
  formatBaseCellValue,
  type IBaseUnitData,
  isCellValueEmpty,
  isComputedBaseField,
  resolveBaseCellValue,
} from '@yudaocode/univer-bases';
import {
  type IBoardConnectorElement,
  type IBoardElement,
  type IBoardMindmapElement,
  type IBoardUnitData,
  isMindmapNodeCollapsedHidden,
} from '@yudaocode/univer-boards';
import { listDocSdtControls, listDocTables } from '@yudaocode/univer-docs';
import {
  type IPdfBarcodeElement,
  type IPdfElementTransform,
  type IPdfPageElement,
  type IPdfTableElement,
  type IPdfTextElement,
  type IPdfUnitData,
  wrapPdfTextLines,
} from '@yudaocode/univer-pdfs';
import {
  cellCoordsToA1,
  computeGs1Mod10CheckDigit,
  extractCellPlaceholders,
} from '@yudaocode/univer-sheets';
import type {
  ISlideElement,
  ISlideSmartArtItem,
  ISlideTableElement,
  ISlideTextElement,
  ISlideUnitData,
} from '@yudaocode/univer-slides';
import { isSheetCellNonEmpty } from './history-compare';
import type { DesignerType } from './types';

export type VisualHealthSeverity = 'error' | 'warning';

export type VisualHealthIssueCode =
  | 'FORMULA_ERROR'
  | 'UNEXPANDED_PLACEHOLDER'
  | 'TEXT_CLIPPING_OVERFLOW'
  | 'UNFILLED_REQUIRED_SDT'
  | 'EMPTY_REQUIRED_FIELD'
  | 'EMPTY_TABLE_HEADER'
  | 'INVALID_BARCODE_PAYLOAD'
  | 'DUPLICATE_FORM_FIELD_KEY'
  | 'OUT_OF_PAGE_BOUNDS'
  | 'OVERLAPPING_ELEMENTS'
  | 'TINY_FONT_SIZE'
  | 'BROKEN_RELATIONAL_REF'
  | 'DANGLING_CONNECTOR_REF';

export interface IPdfElementAABB {
  left: number;
  top: number;
  right: number;
  bottom: number;
  width: number;
  height: number;
}

export interface IVisualHealthIssueLocation {
  sheetId?: string;
  sheetName?: string;
  row?: number;
  col?: number;
  cellA1?: string;
  controlId?: string;
  tableId?: string;
  pageId?: string;
  slideId?: string;
  viewId?: string;
  recordId?: string;
  elementId?: string;
  otherElementId?: string;
  fieldKey?: string;
}

export interface IVisualHealthIssue {
  code: VisualHealthIssueCode;
  severity: VisualHealthSeverity;
  unitType: DesignerType;
  message: string;
  location: IVisualHealthIssueLocation;
}

export interface IVisualHealthReport {
  unitType: DesignerType;
  healthy: boolean;
  errorCount: number;
  warningCount: number;
  issues: IVisualHealthIssue[];
}

const EXCEL_FORMULA_ERRORS = [
  '#REF!',
  '#DIV/0!',
  '#VALUE!',
  '#NAME?',
  '#N/A',
  '#NUM!',
  '#SPILL!',
] as const;

const TEMPLATE_PLACEHOLDER_REGEX = /(?:\$\{[^{}]+\}|#\{[^{}]+\})/g;

function estimateTextPixelWidth(text: string, fontSizePt: number): number {
  let width = 8; // cell horizontal padding
  for (const ch of text) {
    const code = ch.codePointAt(0) ?? 0;
    const isCjkOrWide =
      (code >= 0x2e80 && code <= 0x9fff) ||
      (code >= 0xf900 && code <= 0xfaff) ||
      (code >= 0xff00 && code <= 0xffef);
    width += isCjkOrWide ? fontSizePt * 1.2 : fontSizePt * 0.65;
  }
  return width;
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

function isCellTextWrapping(
  style: Nullable<IStyleData> | undefined,
  cell: Nullable<ICellData> | undefined
): boolean {
  // WrapStrategy.WRAP === 3 in @univerjs/core
  if (style?.tb === 3) return true;
  if ((style as Record<string, unknown> | undefined)?.wrapText === true) return true;
  if ((cell?.custom as Record<string, unknown> | undefined)?.wrap === true) return true;
  return false;
}

function findContainingMerge(
  merges: IRange[] | undefined,
  row: number,
  col: number
): IRange | undefined {
  if (!merges) return undefined;
  return merges.find(
    (m) => row >= m.startRow && row <= m.endRow && col >= m.startColumn && col <= m.endColumn
  );
}

function resolveSpanWidthPx(
  sheet: Partial<IWorksheetData>,
  startCol: number,
  endCol: number
): number {
  const defaultWidth = sheet.defaultColumnWidth ?? 88;
  let total = 0;
  for (let c = startCol; c <= endCol; c++) {
    total += sheet.columnData?.[c]?.w ?? defaultWidth;
  }
  return total;
}

function inspectExcelHealth(workbook: Partial<IWorkbookData>): IVisualHealthIssue[] {
  const issues: IVisualHealthIssue[] = [];
  const sheets = workbook?.sheets ?? {};

  for (const [sheetKey, sheet] of Object.entries(sheets)) {
    if (!sheet) continue;
    const sheetId = sheet.id ?? sheetKey;
    const sheetName = sheet.name ?? sheetId;
    const cellData = sheet.cellData ?? {};

    for (const [rKey, rowObj] of Object.entries(cellData)) {
      const r = Number(rKey);
      if (!Number.isFinite(r) || !rowObj) continue;

      for (const [cKey, rawCell] of Object.entries(rowObj as Record<string, Nullable<ICellData>>)) {
        const c = Number(cKey);
        const cell = rawCell as ICellData | null | undefined;
        if (!Number.isFinite(c) || !cell) continue;
        const cellA1 = cellCoordsToA1(r, c);
        const rawValStr =
          cell.v !== undefined && cell.v !== null
            ? String(cell.v)
            : (cell.p?.body?.dataStream?.replace(/\r\n$/, '') ?? '');
        const upperVal = rawValStr.trim().toUpperCase();
        const upperFormula = (cell.f ?? '').toUpperCase();

        // 1. Formula error tokens
        const matchedFormulaErr = EXCEL_FORMULA_ERRORS.find(
          (tok) => upperVal === tok || upperFormula.includes(tok)
        );
        if (matchedFormulaErr) {
          issues.push({
            code: 'FORMULA_ERROR',
            severity: 'error',
            unitType: 'excel',
            message: `Formula error ${matchedFormulaErr} in ${sheetName}!${cellA1}`,
            location: { sheetId, sheetName, row: r, col: c, cellA1 },
          });
        }

        // 2. Unexpanded ${...} / #{...} placeholders
        const placeholders = extractCellPlaceholders(cell);
        const regexMatches = rawValStr.match(TEMPLATE_PLACEHOLDER_REGEX) ?? [];
        const allPlaceholders = Array.from(new Set([...placeholders, ...regexMatches]));
        if (allPlaceholders.length > 0) {
          issues.push({
            code: 'UNEXPANDED_PLACEHOLDER',
            severity: 'warning',
            unitType: 'excel',
            message: `Unexpanded placeholder ${allPlaceholders.join(', ')} in ${sheetName}!${cellA1}`,
            location: { sheetId, sheetName, row: r, col: c, cellA1 },
          });
        }

        // 3. Long non-wrapping text exceeding column width when right neighbor is non-empty
        if (typeof cell.v === 'string' || cell.p?.body?.dataStream) {
          const text = rawValStr;
          if (text.length > 0 && !matchedFormulaErr) {
            const style = resolveCellStyle(workbook, cell);
            if (!isCellTextWrapping(style, cell)) {
              const merge = findContainingMerge(sheet.mergeData, r, c);
              // Only evaluate anchor cell when merged
              if (!merge || (merge.startRow === r && merge.startColumn === c)) {
                const endCol = merge ? merge.endColumn : c;
                const availableWidth = resolveSpanWidthPx(sheet, c, endCol);
                const fontSizePt = style?.fs ?? 11;
                const estimatedWidth = estimateTextPixelWidth(text, fontSizePt);
                const rightNeighbor = cellData[r]?.[endCol + 1];
                const rightOccupied = Boolean(
                  rightNeighbor &&
                    isSheetCellNonEmpty(rightNeighbor) &&
                    ((rightNeighbor.v !== undefined &&
                      rightNeighbor.v !== null &&
                      String(rightNeighbor.v).trim() !== '') ||
                      Boolean(rightNeighbor.f) ||
                      Boolean(rightNeighbor.p?.body?.dataStream?.replace(/\r\n$/, '').trim()))
                );

                if (estimatedWidth > availableWidth && rightOccupied) {
                  issues.push({
                    code: 'TEXT_CLIPPING_OVERFLOW',
                    severity: 'warning',
                    unitType: 'excel',
                    message: `Text in ${sheetName}!${cellA1} (~${Math.round(estimatedWidth)}px) exceeds column width (${availableWidth}px) and is clipped by non-empty neighbor ${cellCoordsToA1(r, endCol + 1)}.`,
                    location: { sheetId, sheetName, row: r, col: c, cellA1 },
                  });
                }
              }
            }
          }
        }
      }
    }
  }

  return issues;
}

function inspectWordHealth(doc: Partial<IDocumentData>): IVisualHealthIssue[] {
  const issues: IVisualHealthIssue[] = [];
  const dataStream = doc?.body?.dataStream ?? '';

  // 1. Unfilled required SDT controls
  const resolvedControls = listDocSdtControls(doc as IDocumentData);
  const seenRequiredIds = new Set<string>();

  for (const ctrl of resolvedControls) {
    if (!ctrl.required) continue;
    seenRequiredIds.add(ctrl.id);
    const unfilled =
      ctrl.showingPlaceholder ||
      ctrl.value === '' ||
      ctrl.value === false ||
      (typeof ctrl.value === 'string' && ctrl.value.trim() === '') ||
      (ctrl.placeholder !== undefined && String(ctrl.value).trim() === ctrl.placeholder.trim());

    if (unfilled) {
      issues.push({
        code: 'UNFILLED_REQUIRED_SDT',
        severity: 'error',
        unitType: 'word',
        message: `Required SDT control "${ctrl.alias || ctrl.tag || ctrl.id}" is unfilled.`,
        location: { controlId: ctrl.id },
      });
    }
  }

  // Fallback inspection for customRanges that carry required:true in lightweight snapshots
  for (const range of doc?.body?.customRanges ?? []) {
    const rangeId = range.rangeId;
    if (seenRequiredIds.has(rangeId)) continue;
    const props = (range.properties ?? {}) as Record<string, unknown>;
    if (props.required === true) {
      const spanText = dataStream.slice(range.startIndex, (range.endIndex ?? range.startIndex) + 1);
      const placeholder = typeof props.placeholder === 'string' ? props.placeholder : '';
      const showingPlaceholder =
        props.showingPlaceholder === true ||
        spanText.trim() === '' ||
        (placeholder !== '' && spanText.trim() === placeholder.trim());
      if (showingPlaceholder) {
        issues.push({
          code: 'UNFILLED_REQUIRED_SDT',
          severity: 'error',
          unitType: 'word',
          message: `Required SDT control "${String(props.alias ?? rangeId)}" is unfilled.`,
          location: { controlId: rangeId },
        });
      }
    }
  }

  // 2. Unresolved ${...} / #{...} tokens
  const unresolvedMatches = dataStream.match(TEMPLATE_PLACEHOLDER_REGEX) ?? [];
  for (const token of Array.from(new Set(unresolvedMatches))) {
    issues.push({
      code: 'UNEXPANDED_PLACEHOLDER',
      severity: 'warning',
      unitType: 'word',
      message: `Unresolved placeholder token ${token} in document body.`,
      location: {},
    });
  }

  // 3. Empty table headers
  const parsedTables = listDocTables(doc);
  for (const table of parsedTables) {
    const headerRow = table.rows[0];
    if (headerRow && headerRow.cellTexts.some((cellText) => cellText.trim().length === 0)) {
      issues.push({
        code: 'EMPTY_TABLE_HEADER',
        severity: 'warning',
        unitType: 'word',
        message: `Table "${table.tableId}" contains one or more empty header cells.`,
        location: { tableId: table.tableId },
      });
    }
  }

  return issues;
}

function collectElementFontSizes(el: IPdfPageElement): number[] {
  const sizes: number[] = [];
  const anyEl = el as unknown as Record<string, unknown>;
  const style = anyEl.style as { fontSize?: number } | undefined;
  if (typeof style?.fontSize === 'number') sizes.push(style.fontSize);

  if (el.type === 'text') {
    const textEl = el as IPdfTextElement;
    for (const span of textEl.richSpans ?? []) {
      if (typeof span.fontSize === 'number') sizes.push(span.fontSize);
    }
  }
  if (el.type === 'table') {
    const tableEl = el as IPdfTableElement;
    if (typeof tableEl.headerStyle?.fontSize === 'number') {
      sizes.push(tableEl.headerStyle.fontSize);
    }
    if (typeof tableEl.bodyStyle?.fontSize === 'number') {
      sizes.push(tableEl.bodyStyle.fontSize);
    }
  }
  return sizes;
}

function isBoxOverlapCandidate(el: IPdfPageElement): boolean {
  return el.type === 'text' || el.type === 'table' || el.type === 'list';
}

const PDF_PLACEHOLDER_REGEX = /(?:\{\{[^{}]+\}\}|\$\{[^{}]+\}|#\{[^{}]+\})/g;

/**
 * Computes the axis-aligned bounding box (AABB) of a PDF element rotated clockwise
 * by `transform.angle` degrees around its geometric center `(left + width / 2, top + height / 2)`.
 */
export function computeRotatedElementAABB(transform: IPdfElementTransform): IPdfElementAABB {
  const { left, top, width, height } = transform;
  const rawAngle = transform.angle ?? 0;
  const normalizedAngle = ((rawAngle % 360) + 360) % 360;
  if (normalizedAngle < 1e-6 || Math.abs(normalizedAngle - 360) < 1e-6) {
    return {
      left,
      top,
      right: left + width,
      bottom: top + height,
      width,
      height,
    };
  }

  const rad = (normalizedAngle * Math.PI) / 180;
  const absCos = Math.abs(Math.cos(rad));
  const absSin = Math.abs(Math.sin(rad));
  const aabbWidth = width * absCos + height * absSin;
  const aabbHeight = width * absSin + height * absCos;
  const cx = left + width / 2;
  const cy = top + height / 2;
  const minX = Math.round((cx - aabbWidth / 2) * 1000) / 1000;
  const minY = Math.round((cy - aabbHeight / 2) * 1000) / 1000;
  const maxX = Math.round((cx + aabbWidth / 2) * 1000) / 1000;
  const maxY = Math.round((cy + aabbHeight / 2) * 1000) / 1000;

  return {
    left: minX,
    top: minY,
    right: maxX,
    bottom: maxY,
    width: Math.round(aabbWidth * 1000) / 1000,
    height: Math.round(aabbHeight * 1000) / 1000,
  };
}

function collectPdfElementStrings(el: IPdfPageElement): string[] {
  const texts: string[] = [];
  if (el.type === 'text') {
    const tEl = el as IPdfTextElement;
    if (tEl.content) texts.push(tEl.content);
    for (const sp of tEl.richSpans ?? []) {
      if (sp.text) texts.push(sp.text);
    }
  } else if (el.type === 'qrcode' || el.type === 'barcode') {
    if (el.content) texts.push(el.content);
  } else if (el.type === 'stamp') {
    if (el.primaryText) texts.push(el.primaryText);
    if (el.secondaryText) texts.push(el.secondaryText);
  } else if (el.type === 'checkbox') {
    if (el.label) texts.push(el.label);
  } else if (el.type === 'list') {
    for (const item of el.items ?? []) {
      if (item) texts.push(item);
    }
  } else if (el.type === 'table') {
    const tbl = el as IPdfTableElement;
    for (const col of tbl.columns ?? []) {
      if (col.header) texts.push(col.header);
    }
    for (const row of tbl.rows ?? []) {
      for (const cell of row ?? []) {
        if (cell) texts.push(cell);
      }
    }
  }
  return texts;
}

function isPdfRequiredElementEmpty(el: IPdfPageElement): boolean {
  if (!el.required) return false;
  switch (el.type) {
    case 'text': {
      const tEl = el as IPdfTextElement;
      const mainText = (tEl.content ?? '').trim();
      const spanText = (tEl.richSpans ?? [])
        .map((s) => s.text)
        .join('')
        .trim();
      return mainText.length === 0 && spanText.length === 0;
    }
    case 'checkbox':
      return !el.checked;
    case 'circleMark':
      return !el.checked && el.content !== 'true';
    case 'radioGroup':
    case 'select':
    case 'dateTime':
      return (el.value ?? '').trim().length === 0;
    case 'signature':
      return !el.signatureDataUri && !(el.signerName ?? '').trim();
    default: {
      const anyEl = el as unknown as Record<string, unknown>;
      if ('value' in anyEl) {
        return String(anyEl.value ?? '').trim().length === 0;
      }
      if ('content' in anyEl) {
        return String(anyEl.content ?? '').trim().length === 0;
      }
      return false;
    }
  }
}

const PDF_INTERACTIVE_FORM_ELEMENT_TYPES = new Set<string>([
  'text',
  'checkbox',
  'circleMark',
  'radioGroup',
  'select',
  'dateTime',
  'signature',
]);

function expandUpcESixToUpcA11(sixDigits: string, nsDigit = '0'): string {
  const [d1, d2, d3, d4, d5, d6] = sixDigits;
  if (d6 === '0' || d6 === '1' || d6 === '2') {
    return `${nsDigit}${d1}${d2}${d6}0000${d3}${d4}${d5}`;
  }
  if (d6 === '3') {
    return `${nsDigit}${d1}${d2}${d3}00000${d4}${d5}`;
  }
  if (d6 === '4') {
    return `${nsDigit}${d1}${d2}${d3}${d4}00000${d5}`;
  }
  return `${nsDigit}${d1}${d2}${d3}${d4}${d5}0000${d6}`;
}

function validateStrictBarcodePayload(
  rawFormat: string | undefined,
  rawContent: string | undefined
): string | null {
  const formatKey = (rawFormat ?? 'CODE128').trim().toLowerCase().replace(/[\s_-]+/g, '');
  const payload = (rawContent ?? '').trim();

  // Skip pure dynamic template placeholders (handled by UNEXPANDED_PLACEHOLDER)
  if (/^(?:\{\{[^{}]+\}\}|\$\{[^{}]+\}|#\{[^{}]+\})$/.test(payload)) {
    return null;
  }

  if (formatKey === 'ean13') {
    if (!/^\d{12,13}$/.test(payload)) {
      return 'EAN13 requires 12 or 13 numeric digits';
    }
    if (payload.length === 13) {
      const expected = computeGs1Mod10CheckDigit(payload.slice(0, 12));
      if (Number(payload[12]) !== expected) {
        return `EAN13 check digit mismatch (expected ${expected}, got ${payload[12]})`;
      }
    }
    return null;
  }

  if (formatKey === 'ean8') {
    if (!/^\d{7,8}$/.test(payload)) {
      return 'EAN8 requires 7 or 8 numeric digits';
    }
    if (payload.length === 8) {
      const expected = computeGs1Mod10CheckDigit(payload.slice(0, 7));
      if (Number(payload[7]) !== expected) {
        return `EAN8 check digit mismatch (expected ${expected}, got ${payload[7]})`;
      }
    }
    return null;
  }

  if (formatKey === 'upc' || formatKey === 'upca') {
    if (!/^\d{11,12}$/.test(payload)) {
      return 'UPC-A requires 11 or 12 numeric digits';
    }
    if (payload.length === 12) {
      const expected = computeGs1Mod10CheckDigit(payload.slice(0, 11));
      if (Number(payload[11]) !== expected) {
        return `UPC-A check digit mismatch (expected ${expected}, got ${payload[11]})`;
      }
    }
    return null;
  }

  if (formatKey === 'upce') {
    if (!/^\d{6,8}$/.test(payload)) {
      return 'UPC-E requires 6, 7, or 8 numeric digits';
    }
    if (payload.length >= 7 && payload[0] !== '0' && payload[0] !== '1') {
      return 'UPC-E number system digit must be 0 or 1';
    }
    if (payload.length === 8) {
      const upcA11 = expandUpcESixToUpcA11(payload.slice(1, 7), payload[0]);
      const expected = computeGs1Mod10CheckDigit(upcA11);
      if (Number(payload[7]) !== expected) {
        return `UPC-E check digit mismatch (expected ${expected}, got ${payload[7]})`;
      }
    }
    return null;
  }

  if (formatKey === 'itf14') {
    if (!/^\d{13,14}$/.test(payload)) {
      return 'ITF-14 requires 13 or 14 numeric digits';
    }
    if (payload.length === 14) {
      const expected = computeGs1Mod10CheckDigit(payload.slice(0, 13));
      if (Number(payload[13]) !== expected) {
        return `ITF-14 check digit mismatch (expected ${expected}, got ${payload[13]})`;
      }
    }
    return null;
  }

  if (formatKey === 'nw7' || formatKey === 'codabar') {
    if (!payload || !/^(?:[ABCDTN*E][0-9\-$:/.+]+[ABCDTN*E]|[0-9\-$:/.+]+)$/i.test(payload)) {
      return 'NW-7/Codabar requires digits or [-$:/.+] optionally framed by A-D/T/N/*/E start/stop symbols';
    }
    return null;
  }

  return null;
}

function inspectPdfHealth(pdf: Partial<IPdfUnitData>): IVisualHealthIssue[] {
  const issues: IVisualHealthIssue[] = [];
  const defaultPageSize = pdf?.document?.pageSize ?? { width: 595.28, height: 841.89 };
  const elementsByPage = pdf?.editState?.elementsByPage ?? {};
  const pageIds = Array.from(
    new Set([...(pdf?.document?.pageOrder ?? []), ...Object.keys(elementsByPage)])
  );
  const seenFormFieldsByKey = new Map<string, { el: IPdfPageElement; pageId: string }>();
  const emittedIncompatiblePairs = new Set<string>();

  for (const pageId of pageIds) {
    const pageSize = pdf?.document?.pages?.[pageId]?.pageSize ?? defaultPageSize;
    const pageEls = Object.values(elementsByPage[pageId] ?? {}).filter((el) => el && !el.hidden);

    for (const el of pageEls) {
      const aabb = computeRotatedElementAABB(el.transform);

      // 1. Rotation-aware out-of-page-bounds check
      if (
        aabb.left < -0.01 ||
        aabb.top < -0.01 ||
        aabb.right > pageSize.width + 0.01 ||
        aabb.bottom > pageSize.height + 0.01
      ) {
        issues.push({
          code: 'OUT_OF_PAGE_BOUNDS',
          severity: 'error',
          unitType: 'pdf',
          message: `Element "${el.id}" AABB (${aabb.left}, ${aabb.top}, ${aabb.width}x${aabb.height}) exceeds page "${pageId}" bounds (${pageSize.width}x${pageSize.height}).`,
          location: { pageId, elementId: el.id },
        });
      }

      // 2. Unreadable tiny font size (< 6pt)
      const fontSizes = collectElementFontSizes(el);
      const tinySize = fontSizes.find((sz) => sz > 0 && sz < 6);
      if (tinySize !== undefined) {
        issues.push({
          code: 'TINY_FONT_SIZE',
          severity: 'warning',
          unitType: 'pdf',
          message: `Element "${el.id}" on page "${pageId}" uses unreadable font size ${tinySize}pt (< 6pt).`,
          location: { pageId, elementId: el.id },
        });
      }

      // 3. Required field emptiness check (`required: true`)
      if (isPdfRequiredElementEmpty(el)) {
        const label = el.fieldKey || el.formFieldName || el.name || el.id;
        issues.push({
          code: 'EMPTY_REQUIRED_FIELD',
          severity: 'error',
          unitType: 'pdf',
          message: `Required PDF field "${label}" (${el.id}) on page "${pageId}" has empty content.`,
          location: { pageId, elementId: el.id },
        });
      }

      // 4. Unexpanded placeholder check (`{{...}}` / `${...}` / `#{...}`)
      const elementStrings = collectPdfElementStrings(el);
      const foundPlaceholders = new Set<string>();
      for (const str of elementStrings) {
        const matches = str.match(PDF_PLACEHOLDER_REGEX);
        if (matches) {
          for (const m of matches) foundPlaceholders.add(m);
        }
      }
      if (foundPlaceholders.size > 0) {
        issues.push({
          code: 'UNEXPANDED_PLACEHOLDER',
          severity: 'warning',
          unitType: 'pdf',
          message: `Unexpanded placeholder ${Array.from(foundPlaceholders).join(', ')} in PDF element "${el.id}" on page "${pageId}".`,
          location: { pageId, elementId: el.id },
        });
      }

      // 5. Text clipping overflow check (wrapped height > transform.height when overflow !== 'expand' && overflow !== 'shrink')
      if (el.type === 'text') {
        const textEl = el as IPdfTextElement;
        const overflowMode = textEl.overflow;
        if (
          overflowMode !== 'expand' &&
          overflowMode !== 'shrink' &&
          textEl.autoFitFontSize !== true
        ) {
          const fullText =
            textEl.richSpans && textEl.richSpans.length > 0
              ? textEl.richSpans.map((s) => s.text).join('')
              : (textEl.content ?? '');
          if (fullText.trim().length > 0) {
            const fontSizePt = textEl.style?.fontSize ?? 12;
            const lineHeightRatio = textEl.style?.lineHeight ?? 1.35;
            const lineHeightPt = fontSizePt * lineHeightRatio;
            const padPt = textEl.style?.padding ?? 0;
            const bold = textEl.style?.fontWeight === 'bold';
            const colCount = Math.min(3, Math.max(1, Math.floor(textEl.columns ?? 1)));
            const gapPt = Math.max(0, textEl.columnGapPt ?? 12);
            const innerW = Math.max(8, textEl.transform.width - (textEl.style?.padding ?? 4) * 2);
            const colW = Math.max(8, (innerW - (colCount - 1) * gapPt) / colCount);
            const wrapped = wrapPdfTextLines(fullText, colW, fontSizePt, bold);
            const linesPerCol = Math.max(1, Math.ceil(wrapped.length / colCount));
            const neededHeightPt =
              (linesPerCol - 1) * lineHeightPt + fontSizePt + padPt * 2;

            if (neededHeightPt > textEl.transform.height + 0.5) {
              issues.push({
                code: 'TEXT_CLIPPING_OVERFLOW',
                severity: 'warning',
                unitType: 'pdf',
                message: `Wrapped text height (${Math.round(neededHeightPt * 10) / 10}pt across ${linesPerCol} lines) exceeds box height (${textEl.transform.height}pt) on element "${textEl.id}" with overflow="${overflowMode ?? 'clip'}".`,
                location: { pageId, elementId: textEl.id },
              });
            }
          }
        }
      }

      // 6. PDF Table blank header check (`showHead !== false` and any column header label is blank)
      if (el.type === 'table') {
        const tableEl = el as IPdfTableElement & { showHead?: boolean };
        const metaShowHead = (tableEl.metadata as Record<string, unknown> | undefined)?.showHead;
        const showHeadEnabled = tableEl.showHead !== false && metaShowHead !== false;
        if (showHeadEnabled) {
          const cols = tableEl.columns ?? [];
          const hasBlankHeader =
            cols.length > 0 && cols.some((col) => String(col?.header ?? '').trim().length === 0);
          if (hasBlankHeader) {
            issues.push({
              code: 'EMPTY_TABLE_HEADER',
              severity: 'warning',
              unitType: 'pdf',
              message: `Table "${tableEl.id}" on page "${pageId}" contains one or more blank header column labels while showHead is enabled.`,
              location: { pageId, elementId: tableEl.id, tableId: tableEl.id },
            });
          }
        }
      }

      // 7. Strict numeric/charset barcode symbology payload check
      if (el.type === 'barcode') {
        const barcodeEl = el as IPdfBarcodeElement;
        const barcodeError = validateStrictBarcodePayload(
          barcodeEl.barcodeFormat,
          barcodeEl.content
        );
        if (barcodeError) {
          issues.push({
            code: 'INVALID_BARCODE_PAYLOAD',
            severity: 'error',
            unitType: 'pdf',
            message: `Invalid barcode payload "${barcodeEl.content ?? ''}" for symbology "${barcodeEl.barcodeFormat ?? 'CODE128'}" on element "${barcodeEl.id}": ${barcodeError}.`,
            location: { pageId, elementId: barcodeEl.id },
          });
        }
      }

      // 8. Duplicate form field key with incompatible interactive element types (e.g. TEXT vs CHECKBOX)
      if (PDF_INTERACTIVE_FORM_ELEMENT_TYPES.has(el.type)) {
        const formKeys = Array.from(
          new Set(
            [el.fieldKey?.trim(), el.formFieldName?.trim()].filter(
              (k): k is string => Boolean(k && k.length > 0)
            )
          )
        );
        for (const key of formKeys) {
          const prev = seenFormFieldsByKey.get(key);
          if (!prev) {
            seenFormFieldsByKey.set(key, { el, pageId });
          } else if (prev.el.id !== el.id && prev.el.type !== el.type) {
            const pairSig = `${key}:${prev.el.id}:${el.id}`;
            if (!emittedIncompatiblePairs.has(pairSig)) {
              emittedIncompatiblePairs.add(pairSig);
              issues.push({
                code: 'DUPLICATE_FORM_FIELD_KEY',
                severity: 'error',
                unitType: 'pdf',
                message: `Interactive form field key "${key}" is shared by incompatible element types "${prev.el.type}" ("${prev.el.id}") and "${el.type}" ("${el.id}").`,
                location: {
                  pageId,
                  elementId: el.id,
                  otherElementId: prev.el.id,
                  fieldKey: key,
                },
              });
            }
          }
        }
      }
    }

    // 9. Rotation-aware unintentional overlapping text/table/list boxes
    const boxCandidates = pageEls.filter(isBoxOverlapCandidate);
    for (let i = 0; i < boxCandidates.length; i++) {
      const a = boxCandidates[i];
      const boxA = computeRotatedElementAABB(a.transform);
      for (let j = i + 1; j < boxCandidates.length; j++) {
        const b = boxCandidates[j];
        const boxB = computeRotatedElementAABB(b.transform);
        const overlapX = Math.min(boxA.right, boxB.right) - Math.max(boxA.left, boxB.left);
        const overlapY = Math.min(boxA.bottom, boxB.bottom) - Math.max(boxA.top, boxB.top);

        if (overlapX > 0.5 && overlapY > 0.5) {
          issues.push({
            code: 'OVERLAPPING_ELEMENTS',
            severity: 'warning',
            unitType: 'pdf',
            message: `Elements "${a.id}" (${a.type}) and "${b.id}" (${b.type}) overlap on page "${pageId}" by ${Math.round(overlapX * 10) / 10}x${Math.round(overlapY * 10) / 10}pt.`,
            location: { pageId, elementId: a.id, otherElementId: b.id },
          });
        }
      }
    }
  }

  return issues;
}

function inspectBasesHealth(base: Partial<IBaseUnitData>): IVisualHealthIssue[] {
  const issues: IVisualHealthIssue[] = [];
  const tables = base?.tables ?? {};
  const fullBase = base as IBaseUnitData;

  for (const [tKey, table] of Object.entries(tables)) {
    if (!table) continue;
    const tableId = table.id ?? tKey;
    const fields = table.fields ?? {};
    const fieldIds = table.fieldOrder?.length ? table.fieldOrder : Object.keys(fields);

    // 1. Audit relational & formula field configurations
    for (const fid of fieldIds) {
      const field = fields[fid];
      if (!field) continue;

      if (field.type === 'link') {
        const linkedTableId = field.config?.linkedTableId;
        if (!linkedTableId || !tables[linkedTableId]) {
          issues.push({
            code: 'BROKEN_RELATIONAL_REF',
            severity: 'error',
            unitType: 'bases',
            message: `Link field "${field.name}" (${field.id}) in table "${table.name}" references missing target table "${linkedTableId ?? ''}".`,
            location: { tableId, fieldKey: field.id },
          });
        } else if (
          field.config?.symmetricFieldId &&
          !tables[linkedTableId]?.fields?.[field.config.symmetricFieldId]
        ) {
          issues.push({
            code: 'BROKEN_RELATIONAL_REF',
            severity: 'error',
            unitType: 'bases',
            message: `Link field "${field.name}" (${field.id}) references missing symmetric field "${field.config.symmetricFieldId}" in table "${linkedTableId}".`,
            location: { tableId, fieldKey: field.id },
          });
        }
      } else if (field.type === 'lookup' || field.type === 'rollup' || field.type === 'count') {
        const linkFieldId = field.config?.linkFieldId;
        const linkField = linkFieldId ? fields[linkFieldId] : undefined;
        if (!linkField || linkField.type !== 'link') {
          issues.push({
            code: 'BROKEN_RELATIONAL_REF',
            severity: 'error',
            unitType: 'bases',
            message: `${field.type} field "${field.name}" (${field.id}) in table "${table.name}" references invalid or missing link field "${linkFieldId ?? ''}".`,
            location: { tableId, fieldKey: field.id },
          });
        } else if (field.type !== 'count') {
          const targetTable = linkField.config?.linkedTableId
            ? tables[linkField.config.linkedTableId]
            : undefined;
          const lookupFieldId = field.config?.lookupFieldId;
          if (!targetTable || !lookupFieldId || !targetTable.fields?.[lookupFieldId]) {
            issues.push({
              code: 'BROKEN_RELATIONAL_REF',
              severity: 'error',
              unitType: 'bases',
              message: `${field.type} field "${field.name}" (${field.id}) in table "${table.name}" references missing target lookup field "${lookupFieldId ?? ''}".`,
              location: { tableId, fieldKey: field.id },
            });
          }
        }
      } else if (field.type === 'formula') {
        const expr = (field.config?.formula ?? '').trim();
        if (!expr) {
          issues.push({
            code: 'FORMULA_ERROR',
            severity: 'error',
            unitType: 'bases',
            message: `Formula field "${field.name}" (${field.id}) in table "${table.name}" has an empty formula expression.`,
            location: { tableId, fieldKey: field.id },
          });
        } else {
          // Check if `{FieldName}` references unknown fields in this table
          for (const m of expr.matchAll(/\{([^{}]+)\}/g)) {
            const refName = m[1].trim();
            const found =
              fields[refName] ?? Object.values(fields).find((f) => f?.name === refName);
            if (!found) {
              issues.push({
                code: 'FORMULA_ERROR',
                severity: 'error',
                unitType: 'bases',
                message: `Formula field "${field.name}" (${field.id}) references unknown field "{${refName}}" in table "${table.name}".`,
                location: { tableId, fieldKey: field.id },
              });
            }
          }
        }
      }
    }

    // 2. Audit records: required fields, evaluated formula errors, unexpanded placeholders
    const recordIds = table.recordOrder?.length
      ? table.recordOrder
      : Object.keys(table.records ?? {});

    for (const rid of recordIds) {
      const rec = table.records?.[rid];
      if (!rec) continue;

      for (const fid of fieldIds) {
        const field = fields[fid];
        if (!field) continue;

        if (field.required && !isComputedBaseField(field.type)) {
          const rawVal = rec.cells?.[fid];
          const empty = field.type === 'checkbox' ? !rawVal : isCellValueEmpty(rawVal);
          if (empty) {
            issues.push({
              code: 'EMPTY_REQUIRED_FIELD',
              severity: 'error',
              unitType: 'bases',
              message: `Required field "${field.name}" (${field.id}) is empty in record "${rid}" of table "${table.name}".`,
              location: { tableId, fieldKey: field.id, recordId: rid },
            });
          }
        }

        if (field.type === 'formula' && (field.config?.formula ?? '').trim()) {
          const val = resolveBaseCellValue(fullBase, tableId, rec, field);
          const disp = formatBaseCellValue(fullBase, tableId, field, val);
          const upper = String(val ?? disp ?? '').trim().toUpperCase();
          if (
            upper.startsWith('#ERR') ||
            EXCEL_FORMULA_ERRORS.some((err) => upper === err || upper.includes(err))
          ) {
            issues.push({
              code: 'FORMULA_ERROR',
              severity: 'error',
              unitType: 'bases',
              message: `Formula error "${val ?? disp}" in "${field.name}" on record "${rid}" of table "${table.name}".`,
              location: { tableId, fieldKey: field.id, recordId: rid },
            });
          }
        }

        const rawCell = rec.cells?.[fid];
        if (typeof rawCell === 'string') {
          const matches = rawCell.match(PDF_PLACEHOLDER_REGEX);
          if (matches && matches.length > 0) {
            issues.push({
              code: 'UNEXPANDED_PLACEHOLDER',
              severity: 'warning',
              unitType: 'bases',
              message: `Unexpanded placeholder ${Array.from(new Set(matches)).join(', ')} in "${field.name}" on record "${rid}".`,
              location: { tableId, fieldKey: field.id, recordId: rid },
            });
          }
        }
      }
    }
  }

  return issues;
}

function collectSlideElementStrings(el: ISlideElement): string[] {
  const out: string[] = [];
  if (el.type === 'text') {
    if (el.text) out.push(el.text);
    for (const p of el.paragraphs ?? []) {
      for (const r of p.runs ?? []) {
        if (r.text) out.push(r.text);
      }
    }
  } else if (el.type === 'shape') {
    if (el.text) out.push(el.text);
  } else if (el.type === 'connector') {
    if (el.label) out.push(el.label);
  } else if (el.type === 'chart') {
    if (el.title) out.push(el.title);
  } else if (el.type === 'table') {
    for (const row of el.cells ?? []) {
      for (const cell of row ?? []) {
        if (cell?.text) out.push(cell.text);
      }
    }
  } else if (el.type === 'smartArt') {
    if (el.title) out.push(el.title);
    const walk = (items: ISlideSmartArtItem[]) => {
      for (const item of items) {
        if (item.title) out.push(item.title);
        if (item.subtitle) out.push(item.subtitle);
        if (item.children?.length) walk(item.children);
      }
    };
    walk(el.items ?? []);
  }
  return out;
}

function inspectSlidesHealth(deck: Partial<ISlideUnitData>): IVisualHealthIssue[] {
  const issues: IVisualHealthIssue[] = [];
  const slideSize = deck?.slideSize ?? { preset: '16:9', widthPt: 960, heightPt: 540 };
  const slides = deck?.slides ?? {};
  const slideIds = deck?.slideOrder?.length ? deck.slideOrder : Object.keys(slides);

  for (const slideId of slideIds) {
    const slide = slides[slideId];
    if (!slide || slide.hidden) continue;

    const elIds = slide.elementOrder?.length
      ? slide.elementOrder
      : Object.keys(slide.elements ?? {});
    const visibleEls: ISlideElement[] = [];

    for (const eid of elIds) {
      const el = slide.elements?.[eid];
      if (!el || el.hidden) continue;
      visibleEls.push(el);

      // 1. Rotation-aware out-of-slide-bounds check
      const aabb = computeRotatedElementAABB({
        left: el.x,
        top: el.y,
        width: el.width,
        height: el.height,
        angle: el.rotation ?? 0,
      });
      if (
        aabb.left < -0.5 ||
        aabb.top < -0.5 ||
        aabb.right > slideSize.widthPt + 0.5 ||
        aabb.bottom > slideSize.heightPt + 0.5
      ) {
        issues.push({
          code: 'OUT_OF_PAGE_BOUNDS',
          severity: 'error',
          unitType: 'slides',
          message: `Slide element "${el.id}" AABB (${aabb.left}, ${aabb.top}, ${aabb.width}x${aabb.height}) exceeds slide "${slideId}" bounds (${slideSize.widthPt}x${slideSize.heightPt}).`,
          location: { pageId: slideId, slideId, elementId: el.id },
        });
      }

      // 2. Broken internal slide action jump target
      if (el.action?.type === 'slide') {
        const targetId = el.action.targetSlideId;
        if (!targetId || !slides[targetId]) {
          issues.push({
            code: 'BROKEN_RELATIONAL_REF',
            severity: 'error',
            unitType: 'slides',
            message: `Slide element "${el.id}" on slide "${slideId}" has an internal jump action to non-existent slide "${targetId ?? ''}".`,
            location: { pageId: slideId, slideId, elementId: el.id },
          });
        }
      }

      // 3. Unreadable tiny font size (< 8pt on presentation slides)
      const fontSizes: number[] = [];
      if (el.type === 'text') {
        const tEl = el as ISlideTextElement;
        if (typeof tEl.fontSize === 'number') fontSizes.push(tEl.fontSize);
        for (const p of tEl.paragraphs ?? []) {
          for (const r of p.runs ?? []) {
            if (typeof r.fontSize === 'number') fontSizes.push(r.fontSize);
          }
        }
      } else if (el.type === 'shape' && typeof el.fontSize === 'number') {
        fontSizes.push(el.fontSize);
      } else if (el.type === 'table') {
        for (const row of (el as ISlideTableElement).cells ?? []) {
          for (const cell of row ?? []) {
            if (typeof cell?.fontSize === 'number') fontSizes.push(cell.fontSize);
          }
        }
      }
      const tiny = fontSizes.find((sz) => sz > 0 && sz < 8);
      if (tiny !== undefined) {
        issues.push({
          code: 'TINY_FONT_SIZE',
          severity: 'warning',
          unitType: 'slides',
          message: `Slide element "${el.id}" on slide "${slideId}" uses tiny font size ${tiny}pt (< 8pt).`,
          location: { pageId: slideId, slideId, elementId: el.id },
        });
      }

      // 4. Unexpanded dataset placeholders (`${...}` / `#{...}` / `{{...}}`)
      const foundTokens = new Set<string>();
      for (const s of collectSlideElementStrings(el)) {
        for (const tok of s.match(PDF_PLACEHOLDER_REGEX) ?? []) {
          foundTokens.add(tok);
        }
      }
      if (foundTokens.size > 0) {
        issues.push({
          code: 'UNEXPANDED_PLACEHOLDER',
          severity: 'warning',
          unitType: 'slides',
          message: `Unexpanded placeholder ${Array.from(foundTokens).join(', ')} in element "${el.id}" on slide "${slideId}".`,
          location: { pageId: slideId, slideId, elementId: el.id },
        });
      }

      // 5. Empty slide table header cells
      if (el.type === 'table') {
        const tbl = el as ISlideTableElement;
        if (tbl.headerRow !== false && tbl.cells?.[0]?.length) {
          const hasEmptyHeader = tbl.cells[0].some(
            (c) => !c.mergedInto && String(c.text ?? '').trim().length === 0
          );
          if (hasEmptyHeader) {
            issues.push({
              code: 'EMPTY_TABLE_HEADER',
              severity: 'warning',
              unitType: 'slides',
              message: `Table "${tbl.id}" on slide "${slideId}" has one or more blank header cells.`,
              location: { pageId: slideId, slideId, elementId: tbl.id, tableId: tbl.id },
            });
          }
        }
      }
    }

    // 6. Overlapping text / table boxes on the same slide
    const overlapCandidates = visibleEls.filter(
      (el) => el.type === 'text' || el.type === 'table'
    );
    for (let i = 0; i < overlapCandidates.length; i++) {
      const a = overlapCandidates[i];
      const boxA = computeRotatedElementAABB({
        left: a.x,
        top: a.y,
        width: a.width,
        height: a.height,
        angle: a.rotation ?? 0,
      });
      for (let j = i + 1; j < overlapCandidates.length; j++) {
        const b = overlapCandidates[j];
        const boxB = computeRotatedElementAABB({
          left: b.x,
          top: b.y,
          width: b.width,
          height: b.height,
          angle: b.rotation ?? 0,
        });
        const overlapX = Math.min(boxA.right, boxB.right) - Math.max(boxA.left, boxB.left);
        const overlapY = Math.min(boxA.bottom, boxB.bottom) - Math.max(boxA.top, boxB.top);
        if (overlapX > 1 && overlapY > 1) {
          issues.push({
            code: 'OVERLAPPING_ELEMENTS',
            severity: 'warning',
            unitType: 'slides',
            message: `Slide elements "${a.id}" (${a.type}) and "${b.id}" (${b.type}) overlap on slide "${slideId}" by ${Math.round(overlapX * 10) / 10}x${Math.round(overlapY * 10) / 10}pt.`,
            location: { pageId: slideId, slideId, elementId: a.id, otherElementId: b.id },
          });
        }
      }
    }
  }

  return issues;
}

function inspectBoardsHealth(board: Partial<IBoardUnitData>): IVisualHealthIssue[] {
  const issues: IVisualHealthIssue[] = [];
  const elements = board?.elements ?? {};
  const elementIds = board?.elementOrder?.length ? board.elementOrder : Object.keys(elements);
  const visibleMindmaps: IBoardMindmapElement[] = [];

  for (const eid of elementIds) {
    const el = elements[eid] as IBoardElement | undefined;
    if (!el || el.hidden) continue;

    // 1. Dangling connector endpoint references
    if (el.type === 'connector') {
      const conn = el as IBoardConnectorElement;
      const fromId = conn.from?.elementId;
      if (fromId && (!elements[fromId] || elements[fromId].hidden)) {
        issues.push({
          code: 'DANGLING_CONNECTOR_REF',
          severity: 'error',
          unitType: 'boards',
          message: `Connector "${conn.id}" has dangling source elementId "${fromId}".`,
          location: { elementId: conn.id, otherElementId: fromId },
        });
      }
      const toId = conn.to?.elementId;
      if (toId && (!elements[toId] || elements[toId].hidden)) {
        issues.push({
          code: 'DANGLING_CONNECTOR_REF',
          severity: 'error',
          unitType: 'boards',
          message: `Connector "${conn.id}" has dangling target elementId "${toId}".`,
          location: { elementId: conn.id, otherElementId: toId },
        });
      }
    }

    // 2. Broken mindmap parent reference or cycle
    if (el.type === 'mindmap') {
      const mm = el as IBoardMindmapElement;
      if (mm.parentId) {
        const parentEl = elements[mm.parentId];
        if (!parentEl || parentEl.type !== 'mindmap' || mm.parentId === mm.id) {
          issues.push({
            code: 'BROKEN_RELATIONAL_REF',
            severity: 'error',
            unitType: 'boards',
            message: `Mindmap node "${mm.id}" ("${mm.text}") has invalid or missing parentId "${mm.parentId}".`,
            location: { elementId: mm.id, otherElementId: mm.parentId },
          });
        }
      }
      if (!isMindmapNodeCollapsedHidden(mm, elements)) {
        visibleMindmaps.push(mm);
      }
    }

    // 3. Unexpanded placeholders & tiny font sizes on board text-bearing elements
    const anyEl = el as unknown as Record<string, unknown>;
    const textVal = typeof anyEl.text === 'string' ? anyEl.text : typeof anyEl.title === 'string' ? anyEl.title : '';
    if (textVal) {
      const tokens = textVal.match(PDF_PLACEHOLDER_REGEX);
      if (tokens && tokens.length > 0) {
        issues.push({
          code: 'UNEXPANDED_PLACEHOLDER',
          severity: 'warning',
          unitType: 'boards',
          message: `Unexpanded placeholder ${Array.from(new Set(tokens)).join(', ')} in board element "${el.id}".`,
          location: { elementId: el.id },
        });
      }
    }
    if (typeof anyEl.fontSize === 'number' && anyEl.fontSize > 0 && anyEl.fontSize < 6) {
      issues.push({
        code: 'TINY_FONT_SIZE',
        severity: 'warning',
        unitType: 'boards',
        message: `Board element "${el.id}" uses unreadable font size ${anyEl.fontSize}px (< 6px).`,
        location: { elementId: el.id },
      });
    }
  }

  // 4. Overlapping visible mindmap nodes (needs auto-layout)
  for (let i = 0; i < visibleMindmaps.length; i++) {
    const a = visibleMindmaps[i];
    for (let j = i + 1; j < visibleMindmaps.length; j++) {
      const b = visibleMindmaps[j];
      const overlapX = Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x);
      const overlapY = Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y);
      if (overlapX > 2 && overlapY > 2) {
        issues.push({
          code: 'OVERLAPPING_ELEMENTS',
          severity: 'warning',
          unitType: 'boards',
          message: `Mindmap nodes "${a.id}" and "${b.id}" overlap by ${Math.round(overlapX)}x${Math.round(overlapY)}px.`,
          location: { elementId: a.id, otherElementId: b.id },
        });
      }
    }
  }

  return issues;
}

/**
 * Inspects visual layout, relational integrity, and formula health across all 6 suite engines
 * (`excel`, `word`, `pdf`, `bases`, `slides`, and `boards`).
 */
export function inspectUnitVisualHealth(
  unitType: DesignerType,
  snapshot: unknown
): IVisualHealthReport {
  let issues: IVisualHealthIssue[] = [];
  if (unitType === 'excel') {
    issues = inspectExcelHealth((snapshot ?? {}) as Partial<IWorkbookData>);
  } else if (unitType === 'word') {
    issues = inspectWordHealth((snapshot ?? {}) as Partial<IDocumentData>);
  } else if (unitType === 'pdf') {
    issues = inspectPdfHealth((snapshot ?? {}) as Partial<IPdfUnitData>);
  } else if (unitType === 'bases') {
    issues = inspectBasesHealth((snapshot ?? {}) as Partial<IBaseUnitData>);
  } else if (unitType === 'slides') {
    issues = inspectSlidesHealth((snapshot ?? {}) as Partial<ISlideUnitData>);
  } else if (unitType === 'boards') {
    issues = inspectBoardsHealth((snapshot ?? {}) as Partial<IBoardUnitData>);
  } else {
    throw new Error(`Unsupported unitType for inspectUnitVisualHealth: ${String(unitType)}`);
  }

  let errorCount = 0;
  let warningCount = 0;
  for (const issue of issues) {
    if (issue.severity === 'error') errorCount++;
    else warningCount++;
  }

  return {
    unitType,
    healthy: issues.length === 0,
    errorCount,
    warningCount,
    issues,
  };
}

export * from './unit-screenshot-and-lint';

