import type {
  ICellData,
  IDocumentData,
  IRange,
  IStyleData,
  IWorkbookData,
  IWorksheetData,
  Nullable,
} from '@univerjs/core';
import { listDocSdtControls, listDocTables } from '@yudao/univer-docs';
import {
  type IPdfElementTransform,
  type IPdfPageElement,
  type IPdfTableElement,
  type IPdfTextElement,
  type IPdfUnitData,
  wrapPdfTextLines,
} from '@yudao/univer-pdfs';
import { cellCoordsToA1, extractCellPlaceholders } from '@yudao/univer-sheets';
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
  | 'OUT_OF_PAGE_BOUNDS'
  | 'OVERLAPPING_ELEMENTS'
  | 'TINY_FONT_SIZE';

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
  elementId?: string;
  otherElementId?: string;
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

function inspectPdfHealth(pdf: Partial<IPdfUnitData>): IVisualHealthIssue[] {
  const issues: IVisualHealthIssue[] = [];
  const defaultPageSize = pdf?.document?.pageSize ?? { width: 595.28, height: 841.89 };
  const elementsByPage = pdf?.editState?.elementsByPage ?? {};
  const pageIds = Array.from(
    new Set([...(pdf?.document?.pageOrder ?? []), ...Object.keys(elementsByPage)])
  );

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
    }

    // 6. Rotation-aware unintentional overlapping text/table/list boxes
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

/**
 * Inspects visual layout and formula health across `excel`, `word`, and `pdf` unit snapshots.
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
