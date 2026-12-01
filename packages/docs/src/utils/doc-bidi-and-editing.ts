import {
  createIdentifier,
  DashStyleType,
  DataStreamTreeTokenType,
  Disposable,
  generateRandomId,
  ICommandService,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type ITableCellBorder,
  type ITextRun,
  NumberUnitType,
  Tools,
} from '@univerjs/core';
import type {
  DocTableAutoFitMode,
  DocTableBorderPreset,
  DocTextDirection,
  IDocActionMacroStep,
  IDocCleanUpFormattingOptions,
  IDocCleanUpFormattingResult,
  IDocCopyPastePolicy,
  IDocRecordedActionMacro,
  IDocSignatureStroke,
  IDocTableCellProperties,
  IDocTrackRevision,
  IDocVisualComparisonOptions,
  IDocVisualComparisonResult,
} from '../types/doc-sdt';
import { encodeUtf8Base64DataUri } from './doc-medical-and-blocks';
import {
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';

// ============================================================================
// 1. Bidirectional (Bidi / RTL) Paragraph & Table Direction
// ============================================================================

const RTL_SCRIPT_CHAR_RE = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/;

export function detectAutoTextDirection(text: string): 'ltr' | 'rtl' {
  return RTL_SCRIPT_CHAR_RE.test(text) ? 'rtl' : 'ltr';
}

export function setDocTextDirectionInSnapshot(
  sourceSnapshot: IDocumentData,
  direction: DocTextDirection,
  options?: {
    paragraphIds?: string[];
    startOffset?: number;
    endOffset?: number;
    tableIndex?: number;
    tableId?: string;
  }
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body) return nextSnapshot;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const paraDirs = { ...(meta.paragraphDirections ?? {}) };
  const tableDirs = { ...(meta.tableDirections ?? {}) };

  // Table-scoped direction if `tableIndex` or `tableId` is provided
  if (options?.tableIndex !== undefined || options?.tableId) {
    const tblRef = options.tableId
      ? (body.tables ?? []).find((t) => t.tableId === options.tableId)
      : body.tables?.[options.tableIndex ?? 0];
    if (tblRef) {
      tableDirs[tblRef.tableId] = direction;
      const tblDef = nextSnapshot.tableSource?.[tblRef.tableId] as Record<string, any> | undefined;
      if (tblDef) {
        tblDef.yudaoTextDirection = direction;
      }
      // Also apply direction to cell paragraphs inside this table
      if (body.paragraphs) {
        body.paragraphs = body.paragraphs.map((p) => {
          if (p.startIndex < tblRef.startIndex || p.startIndex >= tblRef.endIndex) return p;
          const pId = p.paragraphId || `p_${generateRandomId(6)}`;
          paraDirs[pId] = direction;
          const effRtl =
            direction === 'rtl' ||
            (direction === 'auto' &&
              detectAutoTextDirection(
                body.dataStream.slice(Math.max(0, p.startIndex - 32), p.startIndex)
              ) === 'rtl');
          return {
            ...p,
            paragraphId: pId,
            paragraphStyle: {
              ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
              textDirection: effRtl ? 2 : 1,
              yudaoTextDirection: direction,
              ...(effRtl && !(p.paragraphStyle as any)?.horizontalAlign
                ? { horizontalAlign: 3 }
                : {}),
            } as any,
          };
        });
      }
    }
    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...meta,
      paragraphDirections: paraDirs,
      tableDirections: tableDirs,
    });
    return nextSnapshot;
  }

  // Paragraph-scoped (or whole-document when no filter is specified)
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const hasRangeFilter =
    typeof options?.startOffset === 'number' || typeof options?.endOffset === 'number';
  const effStart = options?.startOffset ?? 0;
  const effEnd = options?.endOffset ?? effStart;
  const idSet = options?.paragraphIds?.length ? new Set(options.paragraphIds) : null;

  for (let i = 0; i < sortedParas.length; i++) {
    const p = sortedParas[i];
    const pStart = i === 0 ? 0 : sortedParas[i - 1].startIndex + 1;
    const pEnd = p.startIndex;

    if (idSet && (!p.paragraphId || !idSet.has(p.paragraphId))) continue;
    if (hasRangeFilter) {
      const overlaps =
        effStart === effEnd
          ? effStart >= pStart && effStart <= pEnd
          : pEnd >= effStart && pStart <= effEnd;
      if (!overlaps) continue;
    }

    const pId = p.paragraphId || `p_${generateRandomId(6)}`;
    p.paragraphId = pId;
    paraDirs[pId] = direction;

    const paraText = body.dataStream.slice(pStart, pEnd);
    const effRtl =
      direction === 'rtl' ||
      (direction === 'auto' && detectAutoTextDirection(paraText) === 'rtl');
    const prevAlign = (p.paragraphStyle as any)?.horizontalAlign;
    p.paragraphStyle = {
      ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
      textDirection: effRtl ? 2 : 1,
      yudaoTextDirection: direction,
      ...(effRtl
        ? prevAlign !== 2
          ? { horizontalAlign: 3 }
          : {}
        : prevAlign === 3
          ? { horizontalAlign: 1 }
          : {}),
    } as any;
  }

  body.paragraphs = sortedParas;
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    paragraphDirections: paraDirs,
    ...(Object.keys(tableDirs).length > 0 ? { tableDirections: tableDirs } : {}),
  });
  return nextSnapshot;
}

export function getDocParagraphDirection(
  snapshot: Partial<IDocumentData> | null | undefined,
  paragraphOrId: IParagraph | string | undefined,
  paraPlainText?: string
): 'ltr' | 'rtl' {
  if (!paragraphOrId) return 'ltr';
  const paragraph =
    typeof paragraphOrId === 'string'
      ? snapshot?.body?.paragraphs?.find((p) => p.paragraphId === paragraphOrId)
      : paragraphOrId;
  const pId = typeof paragraphOrId === 'string' ? paragraphOrId : paragraph?.paragraphId;
  const ps = (paragraph?.paragraphStyle ?? {}) as Record<string, unknown>;
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const rawDir =
    (ps.yudaoTextDirection as DocTextDirection | undefined) ??
    (pId ? meta.paragraphDirections?.[pId] : undefined) ??
    (ps.textDirection === 2 ? 'rtl' : undefined);
  if (rawDir === 'rtl') return 'rtl';
  if (rawDir === 'auto') {
    let textToCheck = paraPlainText ?? '';
    if (!textToCheck && paragraph && snapshot?.body?.dataStream) {
      const sorted = [...(snapshot.body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
      const idx = sorted.findIndex((p) => p.startIndex === paragraph.startIndex);
      const pStart = idx > 0 ? sorted[idx - 1].startIndex + 1 : 0;
      textToCheck = snapshot.body.dataStream.slice(pStart, paragraph.startIndex);
    }
    return detectAutoTextDirection(textToCheck);
  }
  return 'ltr';
}

export function getDocTableDirection(
  snapshot: Partial<IDocumentData> | null | undefined,
  tableId: string
): 'ltr' | 'rtl' {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const tblDef = snapshot?.tableSource?.[tableId] as Record<string, unknown> | undefined;
  const raw =
    meta.tableDirections?.[tableId] ??
    (tblDef?.yudaoTextDirection as DocTextDirection | undefined);
  return raw === 'rtl' ? 'rtl' : 'ltr';
}

// ============================================================================
// 2. Copy / Paste Governance Policy (`IDocCopyPastePolicy`)
// ============================================================================

export function setDocCopyPastePolicyInSnapshot(
  sourceSnapshot: IDocumentData,
  policy: Partial<IDocCopyPastePolicy>
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    copyPastePolicy: {
      ...(meta.copyPastePolicy ?? {}),
      ...policy,
    },
  });
  return nextSnapshot;
}

export function getDocCopyPastePolicyFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocCopyPastePolicy {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return { ...(meta.copyPastePolicy ?? {}) };
}

export function applyCopyPolicyToSelectedText(
  selectedText: string,
  policy: IDocCopyPastePolicy | undefined
): { allowed: boolean; text: string } {
  if (policy?.copyDisabled) {
    return { allowed: false, text: '' };
  }
  if (policy?.copyCopyrightSuffix && selectedText.trim()) {
    return {
      allowed: true,
      text: `${selectedText}${policy.copyCopyrightSuffix}`,
    };
  }
  return { allowed: true, text: selectedText };
}

// ============================================================================
// 3. Table Border Presets, Cell Slash / Properties & AutoFit
// ============================================================================

function makeBorderEdge(rgb: string, widthPt: number, dash = false): ITableCellBorder & Record<string, unknown> {
  return {
    color: { rgb },
    width: { v: widthPt, u: NumberUnitType.POINT },
    ...(dash ? { dashStyle: DashStyleType.DASH } : {}),
  };
}

function makeEmptyBorderEdge(): ITableCellBorder & Record<string, unknown> {
  return {
    color: { rgb: '#FFFFFF' },
    width: { v: 0, u: NumberUnitType.POINT },
    none: true,
  };
}

export function setDocTableBorderPresetInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndexOrId: number | string,
  preset: DocTableBorderPreset,
  color = '#CBD5E1',
  widthPt = 1
): IDocumentData | null {
  const body = sourceSnapshot.body;
  if (!body?.tables?.length) return null;
  const tblRef =
    typeof tableIndexOrId === 'string'
      ? body.tables.find((t) => t.tableId === tableIndexOrId)
      : body.tables[tableIndexOrId];
  if (!tblRef) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const tblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  if (tblDef?.tableRows?.length) {
    const rowCount = tblDef.tableRows.length;
    const solid = makeBorderEdge(color, widthPt, preset === 'dash');
    const empty = makeEmptyBorderEdge();

    tblDef.tableRows.forEach((row, rIdx) => {
      const colCount = row.tableCells.length;
      row.tableCells.forEach((cell, cIdx) => {
        const isTop = rIdx === 0;
        const isBottom = rIdx === rowCount - 1;
        const isLeft = cIdx === 0;
        const isRight = cIdx === colCount - 1;

        if (preset === 'empty') {
          cell.borderTop = Tools.deepClone(empty);
          cell.borderBottom = Tools.deepClone(empty);
          cell.borderLeft = Tools.deepClone(empty);
          cell.borderRight = Tools.deepClone(empty);
        } else if (preset === 'external') {
          cell.borderTop = Tools.deepClone(isTop ? solid : empty);
          cell.borderBottom = Tools.deepClone(isBottom ? solid : empty);
          cell.borderLeft = Tools.deepClone(isLeft ? solid : empty);
          cell.borderRight = Tools.deepClone(isRight ? solid : empty);
        } else if (preset === 'internal') {
          cell.borderTop = Tools.deepClone(!isTop ? solid : empty);
          cell.borderBottom = Tools.deepClone(!isBottom ? solid : empty);
          cell.borderLeft = Tools.deepClone(!isLeft ? solid : empty);
          cell.borderRight = Tools.deepClone(!isRight ? solid : empty);
        } else {
          // `'all'` or `'dash'`
          cell.borderTop = Tools.deepClone(solid);
          cell.borderBottom = Tools.deepClone(solid);
          cell.borderLeft = Tools.deepClone(solid);
          cell.borderRight = Tools.deepClone(solid);
        }
      });
    });
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    tableBorderPresets: {
      ...(meta.tableBorderPresets ?? {}),
      [tblRef.tableId]: preset,
    },
  });
  return nextSnapshot;
}

export function setDocTableCellPropertiesInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndexOrId: number | string,
  rowIndex: number,
  colIndex: number,
  props: IDocTableCellProperties
): IDocumentData | null {
  const body = sourceSnapshot.body;
  if (!body?.tables?.length) return null;
  const tblRef =
    typeof tableIndexOrId === 'string'
      ? body.tables.find((t) => t.tableId === tableIndexOrId)
      : body.tables[tableIndexOrId];
  if (!tblRef) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const tblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  const cellDef = tblDef?.tableRows?.[rowIndex]?.tableCells?.[colIndex];
  if (cellDef) {
    if (props.backgroundColor) {
      cellDef.backgroundColor = { rgb: props.backgroundColor };
    }
    if (props.verticalAlign) {
      (cellDef as Record<string, unknown>).vertAlign = props.verticalAlign;
    }
    (cellDef as Record<string, unknown>).yudaoCellProps = {
      ...(((cellDef as Record<string, unknown>).yudaoCellProps as Record<string, unknown>) ?? {}),
      ...props,
    };
  }

  const key = `${tblRef.tableId}:${rowIndex}:${colIndex}`;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    tableCellProperties: {
      ...(meta.tableCellProperties ?? {}),
      [key]: {
        ...(meta.tableCellProperties?.[key] ?? {}),
        ...props,
      },
    },
  });
  return nextSnapshot;
}

export function getDocTableCellProperties(
  snapshot: Partial<IDocumentData> | null | undefined,
  tableId: string,
  rowIndex: number,
  colIndex: number
): IDocTableCellProperties | undefined {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const key = `${tableId}:${rowIndex}:${colIndex}`;
  const fromMeta = meta.tableCellProperties?.[key];
  const cellDef = snapshot?.tableSource?.[tableId]?.tableRows?.[rowIndex]?.tableCells?.[colIndex] as
    | Record<string, unknown>
    | undefined;
  const fromCell = cellDef?.yudaoCellProps as IDocTableCellProperties | undefined;
  if (!fromMeta && !fromCell) return undefined;
  return {
    ...(fromCell ?? {}),
    ...(fromMeta ?? {}),
  };
}

export function isOffsetInLockedTableCell(
  snapshot: Partial<IDocumentData> | null | undefined,
  offset: number
): boolean {
  const body = snapshot?.body;
  if (!body?.tables?.length) return false;
  for (const tbl of body.tables) {
    if (offset < tbl.startIndex || offset >= tbl.endIndex) continue;
    const rows = parseTableRowsInStream(body.dataStream, tbl.startIndex, tbl.endIndex);
    for (const r of rows) {
      for (let cIdx = 0; cIdx < r.cells.length; cIdx++) {
        const cell = r.cells[cIdx];
        if (offset >= cell.cellStart && offset <= cell.cellEndInclusive) {
          const props = getDocTableCellProperties(snapshot, tbl.tableId, r.rowIndex, cIdx);
          if (props?.locked) return true;
        }
      }
    }
  }
  return false;
}

export function autoFitDocTableInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndexOrId: number | string,
  mode: DocTableAutoFitMode = 'window'
): IDocumentData | null {
  const body = sourceSnapshot.body;
  if (!body?.tables?.length) return null;
  const tblRef =
    typeof tableIndexOrId === 'string'
      ? body.tables.find((t) => t.tableId === tableIndexOrId)
      : body.tables[tableIndexOrId];
  if (!tblRef) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const tblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  if (!tblDef) return null;

  const pageW = nextSnapshot.documentStyle?.pageSize?.width ?? 595.28;
  const marL = nextSnapshot.documentStyle?.marginLeft ?? 64;
  const marR = nextSnapshot.documentStyle?.marginRight ?? 64;
  const availWidthPt = Math.max(180, Math.round((pageW - marL - marR) * 100) / 100);

  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  const colCount = Math.max(
    1,
    tblDef.tableColumns?.length || 0,
    ...parsedRows.map((r) => r.cells.length)
  );

  let nextWidths: number[];
  if (mode === 'window') {
    const each = Math.round((availWidthPt / colCount) * 100) / 100;
    nextWidths = Array.from({ length: colCount }, () => each);
  } else {
    // `'content'`: measure max visual content width per column across all rows
    const rawColMax = new Array<number>(colCount).fill(36);
    for (const r of parsedRows) {
      r.cells.forEach((cell, cIdx) => {
        if (cIdx >= colCount) return;
        const lines = cell.rawText.split('\r');
        for (const ln of lines) {
          let w = 18; // cell horizontal padding
          for (const ch of ln.replace(/[\u0000-\u001F]/g, '')) {
            w += ch.charCodeAt(0) > 255 ? 11 : 6.2;
          }
          if (w > rawColMax[cIdx]) rawColMax[cIdx] = w;
        }
      });
    }
    const totalRaw = rawColMax.reduce((a, b) => a + b, 0);
    if (totalRaw > availWidthPt) {
      const scale = availWidthPt / totalRaw;
      nextWidths = rawColMax.map((w) => Math.max(30, Math.round(w * scale * 100) / 100));
    } else {
      nextWidths = rawColMax.map((w) => Math.round(w * 100) / 100);
    }
  }

  tblDef.tableColumns = nextWidths.map((w) => ({
    size: { width: { v: w, u: NumberUnitType.POINT }, type: 0 as any },
  }));
  tblDef.size = {
    width: {
      v: Math.round(nextWidths.reduce((a, b) => a + b, 0) * 100) / 100,
      u: NumberUnitType.POINT,
    },
    type: 0 as any,
  };
  return nextSnapshot;
}

// ============================================================================
// 4. Signature Pad Stroke-by-Stroke Undo & Bounding-Box Auto-Crop
// ============================================================================

export function computeSignatureBoundingBox(
  strokes: IDocSignatureStroke[],
  padding = 8
): { minX: number; minY: number; maxX: number; maxY: number; width: number; height: number } | null {
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  let hasPoint = false;

  for (const stroke of strokes) {
    const halfW = (stroke.lineWidth || 2) / 2;
    for (const pt of stroke.points) {
      hasPoint = true;
      if (pt.x - halfW < minX) minX = pt.x - halfW;
      if (pt.y - halfW < minY) minY = pt.y - halfW;
      if (pt.x + halfW > maxX) maxX = pt.x + halfW;
      if (pt.y + halfW > maxY) maxY = pt.y + halfW;
    }
  }

  if (!hasPoint) return null;
  const x0 = Math.max(0, Math.floor(minX - padding));
  const y0 = Math.max(0, Math.floor(minY - padding));
  const x1 = Math.ceil(maxX + padding);
  const y1 = Math.ceil(maxY + padding);
  return {
    minX: x0,
    minY: y0,
    maxX: x1,
    maxY: y1,
    width: Math.max(16, x1 - x0),
    height: Math.max(16, y1 - y0),
  };
}

export function renderSignatureStrokesToSvgDataUri(
  strokes: IDocSignatureStroke[],
  autoCrop = true,
  canvasWidth = 320,
  canvasHeight = 140
): { dataUri: string; width: number; height: number } | null {
  if (!strokes.length) return null;
  const bbox = autoCrop ? computeSignatureBoundingBox(strokes, 8) : null;
  if (autoCrop && !bbox) return null;

  const ox = bbox ? bbox.minX : 0;
  const oy = bbox ? bbox.minY : 0;
  const w = bbox ? bbox.width : canvasWidth;
  const h = bbox ? bbox.height : canvasHeight;

  const paths = strokes
    .filter((s) => s.points.length > 0)
    .map((s) => {
      const col = s.color || '#1B1C1F';
      const lw = s.lineWidth || 2.2;
      if (s.points.length === 1) {
        const p = s.points[0];
        return `<circle cx="${(p.x - ox).toFixed(1)}" cy="${(p.y - oy).toFixed(1)}" r="${(lw / 2).toFixed(1)}" fill="${col}"/>`;
      }
      const d = s.points
        .map((p, idx) => `${idx === 0 ? 'M' : 'L'}${(p.x - ox).toFixed(1)},${(p.y - oy).toFixed(1)}`)
        .join(' ');
      return `<path d="${d}" fill="none" stroke="${col}" stroke-width="${lw}" stroke-linecap="round" stroke-linejoin="round"/>`;
    })
    .join('');

  if (!paths) return null;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">${paths}</svg>`;
  return {
    dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
    width: w,
    height: h,
  };
}

export function autoCropCanvasToPngDataUrl(
  canvas: HTMLCanvasElement,
  strokes?: IDocSignatureStroke[],
  padding = 8
): string {
  if (strokes && strokes.length > 0) {
    const bbox = computeSignatureBoundingBox(strokes, padding);
    if (bbox && typeof document !== 'undefined') {
      const off = document.createElement('canvas');
      off.width = bbox.width;
      off.height = bbox.height;
      const ctx = off.getContext('2d');
      if (ctx) {
        ctx.drawImage(
          canvas,
          bbox.minX,
          bbox.minY,
          bbox.width,
          bbox.height,
          0,
          0,
          bbox.width,
          bbox.height
        );
        return off.toDataURL('image/png');
      }
    }
  }
  return canvas.toDataURL('image/png');
}

// ============================================================================
// 5. One-Click Document Formatting Cleanup (`wordTool` / `CleanUpDocFormattingCommand`)
// ============================================================================

const CJK_CHAR_CLASS = '[\\u4E00-\\u9FFF\\u3400-\\u4DBF]';
const PUNCT_RULES: Array<[RegExp, string]> = [
  [new RegExp(`(${CJK_CHAR_CLASS}),`, 'g'), '$1，'],
  [new RegExp(`,(${CJK_CHAR_CLASS})`, 'g'), '，$1'],
  [new RegExp(`(${CJK_CHAR_CLASS})\\.(?!\\d)`, 'g'), '$1。'],
  [new RegExp(`(${CJK_CHAR_CLASS})\\?`, 'g'), '$1？'],
  [new RegExp(`(${CJK_CHAR_CLASS})!`, 'g'), '$1！'],
  [new RegExp(`(${CJK_CHAR_CLASS}):`, 'g'), '$1：'],
  [new RegExp(`(${CJK_CHAR_CLASS});`, 'g'), '$1；'],
  [new RegExp(`\\((${CJK_CHAR_CLASS})`, 'g'), '（$1'],
  [new RegExp(`(${CJK_CHAR_CLASS})\\)`, 'g'), '$1）'],
];

export function cleanUpDocFormattingInSnapshot(
  sourceSnapshot: IDocumentData,
  options?: IDocCleanUpFormattingOptions
): { snapshot: IDocumentData; result: IDocCleanUpFormattingResult } {
  const removeBlank = options?.removeConsecutiveBlankParagraphs ?? true;
  const trimLeading = options?.trimLeadingWhitespace ?? true;
  const indentTwoChars = options?.firstLineIndentTwoChars ?? false;
  const normPunct = options?.normalizePunctuation ?? false;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const result: IDocCleanUpFormattingResult = {
    removedBlankParagraphs: 0,
    trimmedParagraphs: 0,
    indentedParagraphs: 0,
    normalizedPunctuationCount: 0,
  };
  if (!nextSnapshot.body?.dataStream) {
    return { snapshot: nextSnapshot, result };
  }

  let body: IDocumentBody = nextSnapshot.body;

  // Pass 1: Remove blank top-level paragraphs (keeping at least 1 paragraph in document)
  if (removeBlank && body.paragraphs && body.paragraphs.length > 1) {
    const sorted = [...body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
    const tables = body.tables ?? [];
    const blocks = body.customBlocks ?? [];
    const toRemoveIndices: number[] = [];

    for (let i = 0; i < sorted.length; i++) {
      const p = sorted[i];
      const pStart = i === 0 ? 0 : sorted[i - 1].startIndex + 1;
      const pEnd = p.startIndex;
      const inTable = tables.some((t) => pStart >= t.startIndex && pEnd < t.endIndex);
      if (inTable) continue;
      const hasBlock = blocks.some((b) => b.startIndex >= pStart && b.startIndex <= pEnd);
      if (hasBlock) continue;
      const ps = (p.paragraphStyle ?? {}) as Record<string, unknown>;
      if (ps.yudaoDividerStyle || ps.yudaoStyledSeparator || ps.yudaoSectionBreakType) continue;
      const slice = body.dataStream.slice(pStart, pEnd);
      if (slice.includes(DataStreamTreeTokenType.PAGE_BREAK)) continue;
      if (slice.replace(/[ \t\u3000\u00A0]/g, '').length === 0) {
        toRemoveIndices.push(i);
      }
    }

    // Never delete ALL top-level paragraphs; keep at least one if every paragraph was blank
    const topLevelCount = sorted.filter((p, idx) => {
      const pStart = idx === 0 ? 0 : sorted[idx - 1].startIndex + 1;
      return !tables.some((t) => pStart >= t.startIndex && p.startIndex < t.endIndex);
    }).length;
    if (toRemoveIndices.length >= topLevelCount && toRemoveIndices.length > 0) {
      toRemoveIndices.pop();
    }

    // Delete from bottom to top so earlier indices remain valid
    for (let k = toRemoveIndices.length - 1; k >= 0; k--) {
      const idx = toRemoveIndices[k];
      const liveSorted = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
      const p = liveSorted[idx];
      if (!p) continue;
      const pStart = idx === 0 ? 0 : liveSorted[idx - 1].startIndex + 1;
      const pEndInclusive = p.startIndex; // includes the `\r`!
      // Remove paragraph entry first, then splice `[pStart, pEndInclusive]`
      const removedParaStart = p.startIndex;
      const preFiltered = Tools.deepClone(body);
      preFiltered.paragraphs = (preFiltered.paragraphs ?? []).filter(
        (cand) => cand.startIndex !== removedParaStart
      );
      body = spliceDocumentBodySpan(preFiltered, pStart, pEndInclusive, '');
      result.removedBlankParagraphs++;
    }
  }

  // Pass 2: Trim leading whitespace on top-level paragraphs (from bottom to top)
  if (trimLeading && body.paragraphs?.length) {
    const sorted = [...body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
    const tables = body.tables ?? [];
    for (let i = sorted.length - 1; i >= 0; i--) {
      const p = sorted[i];
      const pStart = i === 0 ? 0 : sorted[i - 1].startIndex + 1;
      const pEnd = p.startIndex;
      if (tables.some((t) => pStart >= t.startIndex && pEnd < t.endIndex)) continue;
      const slice = body.dataStream.slice(pStart, pEnd);
      const wsMatch = slice.match(/^[ \t\u3000\u00A0]+/);
      if (wsMatch && wsMatch[0].length > 0) {
        body = spliceDocumentBodySpan(body, pStart, pStart + wsMatch[0].length - 1, '');
        result.trimmedParagraphs++;
      }
    }
  }

  // Pass 3: Normalize CJK-adjacent ASCII punctuation (`1:1` codepoint length so indices don't even shift!)
  if (normPunct && body.dataStream) {
    let stream = body.dataStream;
    for (const [re, rep] of PUNCT_RULES) {
      stream = stream.replace(re, (m, g1) => {
        result.normalizedPunctuationCount++;
        return rep.replace('$1', g1);
      });
    }
    body.dataStream = stream;
  }

  // Pass 4: Apply 2em (`22pt`) first-line indent on non-heading body paragraphs
  if (indentTwoChars && body.paragraphs?.length) {
    const sorted = [...body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
    const tables = body.tables ?? [];
    body.paragraphs = sorted.map((p, idx) => {
      const pStart = idx === 0 ? 0 : sorted[idx - 1].startIndex + 1;
      if (tables.some((t) => pStart >= t.startIndex && p.startIndex < t.endIndex)) return p;
      const ps = (p.paragraphStyle ?? {}) as Record<string, any>;
      if (ps.namedStyleType >= 1 && ps.namedStyleType <= 6) return p;
      if (p.bullet?.listId) return p;
      const text = body.dataStream.slice(pStart, p.startIndex).trim();
      if (!text) return p;
      result.indentedParagraphs++;
      return {
        ...p,
        paragraphStyle: {
          ...ps,
          indentFirstLine: { v: 22 },
        } as any,
      };
    });
  }

  nextSnapshot.body = body;
  return { snapshot: nextSnapshot, result };
}

// ============================================================================
// 6. Command-Level Action Macro Service (`DocActionMacroService`)
// ============================================================================

export interface IDocActionMacroService {
  isRecording(): boolean;
  startRecording(name?: string): void;
  stopRecording(name?: string): IDocRecordedActionMacro;
  recordStep(commandId: string, params?: Record<string, unknown>): void;
  getMacros(): IDocRecordedActionMacro[];
  deleteMacro(macroIdOrName: string): boolean;
  playMacro(macroIdOrName: string): Promise<number>;
  exportMacros(): string;
  importMacros(jsonOrList: string | IDocRecordedActionMacro[]): number;
}

export const IDocActionMacroService = createIdentifier<IDocActionMacroService>(
  'yudao.docs.action-macro.service'
);

const IGNORED_MACRO_COMMAND_PREFIXES = [
  'doc.operation.',
  'yudao.docs.macro.',
  'univer.command.undo',
  'univer.command.redo',
];

export class DocActionMacroService extends Disposable implements IDocActionMacroService {
  private _recording = false;
  private _replaying = false;
  private _activeName = '';
  private _activeSteps: IDocActionMacroStep[] = [];
  private _macros: IDocRecordedActionMacro[] = [];

  constructor(@ICommandService private readonly _commandService: ICommandService) {
    super();
    this.disposeWithMe(
      this._commandService.onCommandExecuted((info) => {
        if (!this._recording || this._replaying) return;
        if (!info.id || IGNORED_MACRO_COMMAND_PREFIXES.some((pfx) => info.id.startsWith(pfx))) {
          return;
        }
        this._activeSteps.push({
          commandId: info.id,
          ...(info.params !== undefined
            ? { params: Tools.deepClone(info.params as Record<string, unknown>) }
            : {}),
          timestamp: Date.now(),
        });
      })
    );
  }

  isRecording(): boolean {
    return this._recording;
  }

  startRecording(name?: string): void {
    this._recording = true;
    this._activeName = name?.trim() || `动作宏_${this._macros.length + 1}`;
    this._activeSteps = [];
  }

  recordStep(commandId: string, params?: Record<string, unknown>): void {
    if (!this._recording) return;
    this._activeSteps.push({
      commandId,
      ...(params ? { params: Tools.deepClone(params) } : {}),
      timestamp: Date.now(),
    });
  }

  stopRecording(name?: string): IDocRecordedActionMacro {
    this._recording = false;
    const finalName = name?.trim() || this._activeName || `动作宏_${this._macros.length + 1}`;
    const entry: IDocRecordedActionMacro = {
      id: `macro_${generateRandomId(6)}`,
      name: finalName,
      createdAt: new Date().toISOString(),
      steps: [...this._activeSteps],
    };
    this._activeSteps = [];
    const existingIdx = this._macros.findIndex((m) => m.name === finalName);
    if (existingIdx >= 0) {
      this._macros[existingIdx] = entry;
    } else {
      this._macros.push(entry);
    }
    return Tools.deepClone(entry);
  }

  getMacros(): IDocRecordedActionMacro[] {
    return Tools.deepClone(this._macros);
  }

  deleteMacro(macroIdOrName: string): boolean {
    const before = this._macros.length;
    this._macros = this._macros.filter(
      (m) => m.id !== macroIdOrName && m.name !== macroIdOrName
    );
    return this._macros.length < before;
  }

  async playMacro(macroIdOrName: string): Promise<number> {
    const target = this._macros.find(
      (m) => m.id === macroIdOrName || m.name === macroIdOrName
    );
    if (!target) return 0;
    this._replaying = true;
    let executed = 0;
    try {
      for (const step of target.steps) {
        await this._commandService.executeCommand(step.commandId, step.params);
        executed++;
      }
    } finally {
      this._replaying = false;
    }
    return executed;
  }

  exportMacros(): string {
    return JSON.stringify(this._macros, null, 2);
  }

  importMacros(jsonOrList: string | IDocRecordedActionMacro[]): number {
    let parsed: IDocRecordedActionMacro[] = [];
    if (typeof jsonOrList === 'string') {
      try {
        const raw = JSON.parse(jsonOrList);
        if (Array.isArray(raw)) parsed = raw;
      } catch {
        return 0;
      }
    } else if (Array.isArray(jsonOrList)) {
      parsed = jsonOrList;
    }

    let imported = 0;
    for (const item of parsed) {
      if (!item || typeof item.name !== 'string' || !Array.isArray(item.steps)) continue;
      const clean: IDocRecordedActionMacro = {
        id: item.id || `macro_${generateRandomId(6)}`,
        name: item.name,
        createdAt: item.createdAt || new Date().toISOString(),
        steps: Tools.deepClone(item.steps),
      };
      const existingIdx = this._macros.findIndex(
        (m) => m.id === clean.id || m.name === clean.name
      );
      if (existingIdx >= 0) {
        this._macros[existingIdx] = clean;
      } else {
        this._macros.push(clean);
      }
      imported++;
    }
    return imported;
  }
}

// ============================================================================
// 7. Visual Document Diff Comparison (`buildVisualComparisonSnapshot`)
// ============================================================================

function tokenizeForDiff(text: string): string[] {
  const out: string[] = [];
  const re = /\r|[A-Za-z0-9_]+|\s+|[\u4E00-\u9FFF]|./g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    out.push(m[0]);
  }
  return out;
}

function extractComparableParagraphStream(snapshot: Partial<IDocumentData>): string {
  const raw = snapshot?.body?.dataStream ?? '';
  return raw
    .replace(/\r\n$/, '')
    .replace(/\n$/, '')
    .replace(/\r$/, '')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
}

/**
 * Merges `baseSnapshot` and `revisedSnapshot` into a single red/blue `IDocTrackRevision` visual comparison document:
 * - Deleted tokens from `baseSnapshot` are highlighted in red strikethrough (`#DC2626` / `#FEE2E2`, `type: 'delete'`)
 * - Inserted tokens from `revisedSnapshot` are highlighted in blue underline (`#2C53F1` / `#F3F5FF`, `type: 'insert'`)
 */
export function buildVisualComparisonSnapshot(
  baseSnapshot: IDocumentData,
  revisedSnapshot: IDocumentData,
  options?: IDocVisualComparisonOptions
): IDocVisualComparisonResult {
  const baseAuthor = options?.baseAuthor || '原稿';
  const revisedAuthor = options?.revisedAuthor || '修订稿';
  const createdAt = options?.createdAt || new Date().toISOString();

  const aTokens = tokenizeForDiff(extractComparableParagraphStream(baseSnapshot));
  const bTokens = tokenizeForDiff(extractComparableParagraphStream(revisedSnapshot));

  // Compute LCS table over token arrays (with prefix/suffix fast-path)
  let pfx = 0;
  while (pfx < aTokens.length && pfx < bTokens.length && aTokens[pfx] === bTokens[pfx]) {
    pfx++;
  }
  let sfx = 0;
  while (
    sfx < aTokens.length - pfx &&
    sfx < bTokens.length - pfx &&
    aTokens[aTokens.length - 1 - sfx] === bTokens[bTokens.length - 1 - sfx]
  ) {
    sfx++;
  }

  const midA = aTokens.slice(pfx, aTokens.length - sfx);
  const midB = bTokens.slice(pfx, bTokens.length - sfx);

  type DiffOp = { op: 'equal' | 'delete' | 'insert'; text: string };
  const rawOps: DiffOp[] = [];

  for (let i = 0; i < pfx; i++) rawOps.push({ op: 'equal', text: aTokens[i] });

  if (midA.length === 0 && midB.length > 0) {
    for (const t of midB) rawOps.push({ op: 'insert', text: t });
  } else if (midB.length === 0 && midA.length > 0) {
    for (const t of midA) rawOps.push({ op: 'delete', text: t });
  } else if (midA.length * midB.length <= 4_000_000) {
    const n = midA.length;
    const m = midB.length;
    const dp = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        if (midA[i] === midB[j]) {
          dp[i][j] = dp[i + 1][j + 1] + 1;
        } else {
          dp[i][j] = dp[i + 1][j] >= dp[i][j + 1] ? dp[i + 1][j] : dp[i][j + 1];
        }
      }
    }
    let i = 0;
    let j = 0;
    while (i < n && j < m) {
      if (midA[i] === midB[j]) {
        rawOps.push({ op: 'equal', text: midA[i] });
        i++;
        j++;
      } else if (dp[i + 1][j] >= dp[i][j + 1]) {
        rawOps.push({ op: 'delete', text: midA[i] });
        i++;
      } else {
        rawOps.push({ op: 'insert', text: midB[j] });
        j++;
      }
    }
    while (i < n) rawOps.push({ op: 'delete', text: midA[i++] });
    while (j < m) rawOps.push({ op: 'insert', text: midB[j++] });
  } else {
    rawOps.push({ op: 'delete', text: midA.join('') });
    rawOps.push({ op: 'insert', text: midB.join('') });
  }

  for (let i = aTokens.length - sfx; i < aTokens.length; i++) {
    rawOps.push({ op: 'equal', text: aTokens[i] });
  }

  // Coalesce adjacent ops of the same kind (never coalescing across `\r` paragraph breaks so revisions stay clean!)
  const mergedOps: DiffOp[] = [];
  for (const item of rawOps) {
    if (item.text === '\r') {
      mergedOps.push({ op: 'equal', text: '\r' });
      continue;
    }
    const prev = mergedOps[mergedOps.length - 1];
    if (prev && prev.op === item.op && prev.text !== '\r') {
      prev.text += item.text;
    } else {
      mergedOps.push({ ...item });
    }
  }

  let dataStream = '';
  const paragraphs: IParagraph[] = [];
  const textRuns: ITextRun[] = [];
  const revisions: IDocTrackRevision[] = [];
  let insertCount = 0;
  let deleteCount = 0;

  for (const seg of mergedOps) {
    if (seg.text === '\r') {
      const pIdx = dataStream.length;
      dataStream += DataStreamTreeTokenType.PARAGRAPH;
      paragraphs.push({
        startIndex: pIdx,
        paragraphId: `p_diff_${generateRandomId(5)}`,
      });
      continue;
    }
    if (!seg.text) continue;

    const st = dataStream.length;
    dataStream += seg.text;
    const ed = dataStream.length;

    if (seg.op === 'delete') {
      deleteCount++;
      textRuns.push({
        st,
        ed,
        ts: {
          cl: { rgb: '#DC2626' },
          st: { s: 1 },
          bg: { rgb: '#FEE2E2' },
        },
      });
      revisions.push({
        id: `rev_del_${generateRandomId(6)}`,
        type: 'delete',
        author: baseAuthor,
        createdAt,
        startIndex: st,
        endIndex: ed,
        text: seg.text,
        status: 'pending',
      });
    } else if (seg.op === 'insert') {
      insertCount++;
      textRuns.push({
        st,
        ed,
        ts: {
          cl: { rgb: '#2C53F1' },
          ul: { s: 1 },
          bg: { rgb: '#F3F5FF' },
        },
      });
      revisions.push({
        id: `rev_ins_${generateRandomId(6)}`,
        type: 'insert',
        author: revisedAuthor,
        createdAt,
        startIndex: st,
        endIndex: ed,
        text: seg.text,
        status: 'pending',
      });
    } else {
      textRuns.push({
        st,
        ed,
        ts: { cl: { rgb: '#1B1C1F' } },
      });
    }
  }

  const finalParaIdx = dataStream.length;
  dataStream += DataStreamTreeTokenType.PARAGRAPH;
  paragraphs.push({
    startIndex: finalParaIdx,
    paragraphId: `p_diff_${generateRandomId(5)}`,
  });
  const secIdx = dataStream.length;
  dataStream += DataStreamTreeTokenType.SECTION_BREAK;

  const outSnapshot: IDocumentData = {
    id: `doc_diff_${generateRandomId(6)}`,
    title: `${revisedSnapshot.title || baseSnapshot.title || '文档'} (比对结果)`,
    body: {
      dataStream,
      paragraphs,
      sectionBreaks: [{ startIndex: secIdx, sectionId: `s_diff_${generateRandomId(5)}` }],
      textRuns,
      customRanges: [],
    },
    documentStyle: Tools.deepClone(
      revisedSnapshot.documentStyle ??
        baseSnapshot.documentStyle ?? {
          pageSize: { width: 595.28, height: 841.89 },
          marginTop: 56,
          marginBottom: 56,
          marginLeft: 64,
          marginRight: 64,
        }
    ),
  };

  const baseMeta = readDocTemplateMetadataFromSnapshot(revisedSnapshot);
  writeDocTemplateMetadataToSnapshot(outSnapshot, {
    ...baseMeta,
    trackChangesEnabled: true,
    trackAuthor: revisedAuthor,
    revisions,
  });

  return {
    snapshot: outSnapshot,
    revisions,
    insertCount,
    deleteCount,
  };
}
