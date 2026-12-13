import { type IPdfTableElement, type IPdfUnitData, PdfElementType } from '../types/pdf-data';
import { formatPdfDateTimeValue } from '../utils/pdf-schema-enhancements';
import { resolveTemplateString } from './pdf-exporter';

export interface ITrueTypeFontInspection {
  sfntVersion: number;
  tables: string[];
  numGlyphs: number;
  unitsPerEm: number;
  ascent: number;
  descent: number;
  lineGap: number;
  indexToLocFormat: 0 | 1;
  bbox: [number, number, number, number];
  mappedCodePointCount: number;
}

export interface ISubsetFontResult {
  subsetBytes: Uint8Array;
  originalByteLength: number;
  subsetByteLength: number;
  glyphCount: number;
  codePointToGid: Record<number, number>;
  gidAdvanceWidths: number[];
  unitsPerEm: number;
  ascent: number;
  descent: number;
  bbox: [number, number, number, number];
}

interface ISfntTableRecord {
  tag: string;
  checkSum: number;
  offset: number;
  length: number;
}

interface IParsedTrueTypeFont {
  inspection: ITrueTypeFontInspection;
  tableSlices: Map<string, Uint8Array>;
  cmapMap: Map<number, number>;
  advanceWidths: Uint16Array;
  leftSideBearings: Int16Array;
  locaOffsets: Uint32Array;
  glyfTable: Uint8Array;
}

const COMPOSITE_ARG_1_AND_2_ARE_WORDS = 0x0001;
const COMPOSITE_WE_HAVE_A_SCALE = 0x0008;
const COMPOSITE_MORE_COMPONENTS = 0x0020;
const COMPOSITE_WE_HAVE_AN_X_AND_Y_SCALE = 0x0040;
const COMPOSITE_WE_HAVE_A_TWO_BY_TWO = 0x0080;

function getByPathLocal(data: Record<string, unknown> | undefined, path?: string): unknown {
  if (!data || !path) return undefined;
  if (path in data) return data[path];
  let cur: any = data;
  for (const part of path.split('.')) {
    if (cur == null || typeof cur !== 'object') return undefined;
    cur = cur[part];
  }
  return cur;
}

function addCodePointsOfString(target: Set<number>, text?: string): void {
  if (!text) return;
  for (const ch of text) {
    const cp = ch.codePointAt(0);
    if (cp !== undefined && cp >= 0x20) {
      target.add(cp);
    }
  }
}

/**
 * Scans an `IPdfUnitData` snapshot (plus optional dynamic runtime data) and returns
 * sorted unique Unicode code points used across text boxes, lists, table headers/cells,
 * form controls, stamps, barcodes, and watermarks.
 */
export function collectUsedCodePointsFromPdfUnit(
  unitData: IPdfUnitData,
  data?: Record<string, unknown>
): number[] {
  const effectiveData = data ?? unitData.metadata?.sampleData;
  const codePoints = new Set<number>();

  // Always retain space (0x20) and question mark (0x3F) for safe layout spacing & fallback
  codePoints.add(0x20);
  codePoints.add(0x3f);

  if (unitData.metadata?.watermarkText) {
    addCodePointsOfString(codePoints, String(unitData.metadata.watermarkText));
  }

  if (unitData.metadata?.batesConfig?.enabled) {
    addCodePointsOfString(codePoints, '0123456789');
    addCodePointsOfString(codePoints, unitData.metadata.batesConfig.prefix);
    addCodePointsOfString(codePoints, unitData.metadata.batesConfig.suffix);
  }

  const totalPages = unitData.document.pageOrder.length;
  const startPageOffset = Math.max(1, Number(unitData.metadata?.startPageNumber ?? 1) || 1);

  unitData.document.pageOrder.forEach((pageId, pIdx) => {
    const pageCtx = { pageNumber: startPageOffset + pIdx, totalPages: startPageOffset + totalPages - 1 };
    const map = unitData.editState.elementsByPage[pageId] ?? {};
    const order = unitData.editState.elementOrderByPage[pageId] ?? Object.keys(map);

    for (const id of order) {
      const el = map[id];
      if (!el || el.hidden) continue;

      if (el.type === PdfElementType.TEXT) {
        const resolved = resolveTemplateString(
          el.content,
          el.fieldKey || el.bindingField,
          effectiveData,
          pageCtx
        );
        addCodePointsOfString(codePoints, resolved);
        if (el.richSpans?.length) {
          for (const span of el.richSpans) {
            addCodePointsOfString(codePoints, resolveTemplateString(span.text, undefined, effectiveData, pageCtx));
          }
        }
      } else if (el.type === PdfElementType.LIST) {
        addCodePointsOfString(
          codePoints,
          '\u2022\u25E6\u25AA\u25C6\u2013\u25B8\u2713[]()ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz1234567890.\u2611 '
        );
        for (const item of el.items) {
          addCodePointsOfString(codePoints, resolveTemplateString(item, undefined, effectiveData, pageCtx));
        }
      } else if (el.type === PdfElementType.STAMP) {
        addCodePointsOfString(codePoints, el.primaryText);
        addCodePointsOfString(codePoints, el.secondaryText);
        addCodePointsOfString(codePoints, '★ ');
      } else if (el.type === PdfElementType.TABLE) {
        addCodePointsOfString(codePoints, '0123456789.,-%¥$: ');
        if (el.showPageSubtotal) {
          addCodePointsOfString(codePoints, el.pageSubtotalLabel || '本页小计');
        }
        if (el.showGrandTotal) {
          addCodePointsOfString(codePoints, el.grandTotalLabel || '总计');
        }
        for (const col of el.columns) {
          addCodePointsOfString(codePoints, col.header);
          if (col.currencySymbol) addCodePointsOfString(codePoints, col.currencySymbol);
        }
        for (const row of el.rows ?? []) {
          for (const cell of row) {
            addCodePointsOfString(codePoints, cell);
          }
        }
        if (effectiveData && el.bindingField) {
          const bound = getByPathLocal(effectiveData, el.bindingField);
          if (Array.isArray(bound)) {
            for (const rowObj of bound) {
              if (Array.isArray(rowObj)) {
                rowObj.forEach((v) => addCodePointsOfString(codePoints, String(v ?? '')));
              } else if (rowObj && typeof rowObj === 'object') {
                el.columns.forEach((col) =>
                  addCodePointsOfString(codePoints, String((rowObj as any)[col.field] ?? ''))
                );
              }
            }
          }
        }
      } else if (el.type === PdfElementType.CHECKBOX) {
        addCodePointsOfString(codePoints, `[X] [ ] ${el.label || ''}`);
      } else if (el.type === PdfElementType.RADIO_GROUP) {
        addCodePointsOfString(codePoints, '(*) ( ) ');
        el.options.forEach((opt) => addCodePointsOfString(codePoints, opt));
        addCodePointsOfString(codePoints, el.value);
      } else if (el.type === PdfElementType.SELECT) {
        el.options.forEach((opt) => addCodePointsOfString(codePoints, opt));
        addCodePointsOfString(codePoints, el.value);
        addCodePointsOfString(codePoints, el.placeholder);
      } else if (el.type === PdfElementType.DATE_TIME) {
        const key = el.formFieldName || el.fieldKey || el.bindingField;
        const bound = key ? getByPathLocal(effectiveData, key) : undefined;
        const rawVal = bound !== undefined && bound !== null ? String(bound) : (el.value ?? '');
        addCodePointsOfString(codePoints, formatPdfDateTimeValue(rawVal, el.format, el.dateKind, el.locale));
        addCodePointsOfString(codePoints, el.format);
      } else if (el.type === PdfElementType.BARCODE) {
        addCodePointsOfString(
          codePoints,
          resolveTemplateString(el.content, el.bindingField, effectiveData, pageCtx)
        );
      } else if (el.type === PdfElementType.REDACTION) {
        addCodePointsOfString(codePoints, el.overlayLabel);
      } else if (el.type === PdfElementType.ANNOTATION) {
        addCodePointsOfString(codePoints, el.author);
        addCodePointsOfString(codePoints, el.comment);
      }
    }
  });

  return Array.from(codePoints).sort((a, b) => a - b);
}

export interface IPdfMissingGlyphItem {
  pageId?: string;
  elementId: string;
  chars: string[];
  codePoints: string[];
}

/**
 * Inspects resolved visible text across all pages & elements of `unitData` against a parsed TrueType
 * font's Unicode `cmap` (or `subset.codePointToGid`), returning per-element missing glyph diagnostics.
 */
export function collectMissingGlyphsFromPdfUnit(
  unitData: IPdfUnitData,
  hasGlyph: (codePoint: number) => boolean,
  data?: Record<string, unknown>,
  formatTableCell?: (rawValue: unknown, col: IPdfTableElement['columns'][number]) => string
): IPdfMissingGlyphItem[] {
  const effectiveData = data ?? unitData.metadata?.sampleData;
  const results: IPdfMissingGlyphItem[] = [];

  const checkStrings = (pageId: string | undefined, elementId: string, strings: Array<string | undefined>) => {
    const missingSet = new Set<number>();
    for (const s of strings) {
      if (!s) continue;
      for (const ch of s) {
        const cp = ch.codePointAt(0);
        if (cp === undefined || cp < 0x20 || cp === 0x7f) continue;
        if (!hasGlyph(cp)) {
          missingSet.add(cp);
        }
      }
    }
    if (missingSet.size > 0) {
      const sorted = Array.from(missingSet).sort((a, b) => a - b);
      results.push({
        ...(pageId ? { pageId } : {}),
        elementId,
        chars: sorted.map((cp) => String.fromCodePoint(cp)),
        codePoints: sorted.map((cp) => `U+${cp.toString(16).toUpperCase().padStart(4, '0')}`),
      });
    }
  };

  if (unitData.metadata?.watermarkText && unitData.metadata?.watermarkConfig?.enabled !== false) {
    checkStrings(undefined, '__watermark__', [String(unitData.metadata.watermarkText)]);
  }

  const totalPages = unitData.document.pageOrder.length;
  const startPageOffset = Math.max(1, Number(unitData.metadata?.startPageNumber ?? 1) || 1);

  unitData.document.pageOrder.forEach((pageId, pIdx) => {
    const pageCtx = { pageNumber: startPageOffset + pIdx, totalPages: startPageOffset + totalPages - 1 };
    const map = unitData.editState.elementsByPage[pageId] ?? {};
    const order = unitData.editState.elementOrderByPage[pageId] ?? Object.keys(map);

    for (const id of order) {
      const el = map[id];
      if (!el || el.hidden) continue;

      if (el.type === PdfElementType.TEXT) {
        const texts = [
          resolveTemplateString(el.content, el.fieldKey || el.bindingField, effectiveData, pageCtx),
        ];
        if (el.richSpans?.length) {
          for (const span of el.richSpans) {
            texts.push(resolveTemplateString(span.text, undefined, effectiveData, pageCtx));
          }
        }
        checkStrings(pageId, id, texts);
      } else if (el.type === PdfElementType.LIST) {
        checkStrings(
          pageId,
          id,
          el.items.map((item) => resolveTemplateString(item, undefined, effectiveData, pageCtx))
        );
      } else if (el.type === PdfElementType.STAMP) {
        checkStrings(pageId, id, [el.primaryText, el.secondaryText]);
      } else if (el.type === PdfElementType.TABLE) {
        const texts: Array<string | undefined> = [];
        if (el.showHead !== false) {
          for (const col of el.columns) {
            texts.push(col.header);
          }
        }
        if (el.showPageSubtotal) texts.push(el.pageSubtotalLabel || '本页小计');
        if (el.showGrandTotal) texts.push(el.grandTotalLabel || '总计');

        const rawRows: unknown[][] = [];
        if (effectiveData && el.bindingField) {
          const bound = getByPathLocal(effectiveData, el.bindingField);
          if (Array.isArray(bound)) {
            for (const rowObj of bound) {
              if (Array.isArray(rowObj)) {
                rawRows.push(rowObj);
              } else if (rowObj && typeof rowObj === 'object') {
                rawRows.push(el.columns.map((col) => (rowObj as any)[col.field]));
              }
            }
          }
        }
        const effectiveRows = rawRows.length > 0 ? rawRows : (el.rows ?? []);
        for (const row of effectiveRows) {
          el.columns.forEach((col, cIdx) => {
            const rawVal = row[cIdx];
            texts.push(formatTableCell ? formatTableCell(rawVal, col) : String(rawVal ?? ''));
          });
        }
        checkStrings(pageId, id, texts);
      } else if (el.type === PdfElementType.CHECKBOX) {
        checkStrings(pageId, id, [el.label]);
      } else if (el.type === PdfElementType.RADIO_GROUP) {
        checkStrings(pageId, id, [...el.options, el.value]);
      } else if (el.type === PdfElementType.SELECT) {
        checkStrings(pageId, id, [...el.options, el.value, el.placeholder]);
      } else if (el.type === PdfElementType.DATE_TIME) {
        const key = el.formFieldName || el.fieldKey || el.bindingField;
        const bound = key ? getByPathLocal(effectiveData, key) : undefined;
        const rawVal = bound !== undefined && bound !== null ? String(bound) : (el.value ?? '');
        checkStrings(pageId, id, [formatPdfDateTimeValue(rawVal, el.format, el.dateKind, el.locale)]);
      } else if (el.type === PdfElementType.REDACTION) {
        checkStrings(pageId, id, [el.overlayLabel]);
      } else if (el.type === PdfElementType.ANNOTATION) {
        checkStrings(pageId, id, [el.author, el.comment]);
      }
    }
  });

  return results;
}

function readTag(bytes: Uint8Array, offset: number): string {
  return String.fromCharCode(
    bytes[offset],
    bytes[offset + 1],
    bytes[offset + 2],
    bytes[offset + 3]
  );
}

function writeTag(bytes: Uint8Array, offset: number, tag: string): void {
  for (let i = 0; i < 4; i++) {
    bytes[offset + i] = i < tag.length ? tag.charCodeAt(i) & 0xff : 0x20;
  }
}

function computeSfntChecksum(bytes: Uint8Array): number {
  let sum = 0;
  const len = bytes.byteLength;
  const view = new DataView(bytes.buffer, bytes.byteOffset, len);
  const fullWords = len & ~3;
  for (let i = 0; i < fullWords; i += 4) {
    sum = (sum + view.getUint32(i, false)) >>> 0;
  }
  if (len > fullWords) {
    let tail = 0;
    for (let i = 0; i < 4; i++) {
      tail = (tail << 8) | (fullWords + i < len ? bytes[fullWords + i] : 0);
    }
    sum = (sum + (tail >>> 0)) >>> 0;
  }
  return sum >>> 0;
}

function parseCmapTable(cmapSlice: Uint8Array): Map<number, number> {
  const map = new Map<number, number>();
  if (cmapSlice.byteLength < 4) return map;
  const view = new DataView(cmapSlice.buffer, cmapSlice.byteOffset, cmapSlice.byteLength);
  const numSubtables = view.getUint16(2, false);

  const format12Offsets: number[] = [];
  const format4Offsets: number[] = [];

  for (let i = 0; i < numSubtables; i++) {
    const recOffset = 4 + i * 8;
    if (recOffset + 8 > cmapSlice.byteLength) break;
    const subOffset = view.getUint32(recOffset + 4, false);
    if (subOffset + 4 > cmapSlice.byteLength) continue;
    const fmt = view.getUint16(subOffset, false);
    if (fmt === 12) format12Offsets.push(subOffset);
    else if (fmt === 4) format4Offsets.push(subOffset);
  }

  // Parse Format 4 (BMP Unicode)
  for (const subOffset of format4Offsets) {
    if (subOffset + 14 > cmapSlice.byteLength) continue;
    const segCountX2 = view.getUint16(subOffset + 6, false);
    const segCount = segCountX2 >> 1;
    const endCodeBase = subOffset + 14;
    const startCodeBase = endCodeBase + segCountX2 + 2;
    const idDeltaBase = startCodeBase + segCountX2;
    const idRangeOffsetBase = idDeltaBase + segCountX2;
    if (idRangeOffsetBase + segCountX2 > cmapSlice.byteLength) continue;

    for (let s = 0; s < segCount; s++) {
      const endCode = view.getUint16(endCodeBase + s * 2, false);
      const startCode = view.getUint16(startCodeBase + s * 2, false);
      const idDelta = view.getInt16(idDeltaBase + s * 2, false);
      const idRangeOffset = view.getUint16(idRangeOffsetBase + s * 2, false);
      if (startCode === 0xffff && endCode === 0xffff) continue;

      for (let cp = startCode; cp <= endCode; cp++) {
        let gid = 0;
        if (idRangeOffset === 0) {
          gid = (cp + idDelta) & 0xffff;
        } else {
          const glyphIndexOffset = idRangeOffsetBase + s * 2 + idRangeOffset + (cp - startCode) * 2;
          if (glyphIndexOffset + 2 <= cmapSlice.byteLength) {
            const rawGid = view.getUint16(glyphIndexOffset, false);
            if (rawGid !== 0) {
              gid = (rawGid + idDelta) & 0xffff;
            }
          }
        }
        if (gid > 0 && !map.has(cp)) {
          map.set(cp, gid);
        }
      }
    }
  }

  // Parse Format 12 (Full UCS-4 Unicode; overrides/extends Format 4)
  for (const subOffset of format12Offsets) {
    if (subOffset + 16 > cmapSlice.byteLength) continue;
    const nGroups = view.getUint32(subOffset + 12, false);
    for (let g = 0; g < nGroups; g++) {
      const grpOffset = subOffset + 16 + g * 12;
      if (grpOffset + 12 > cmapSlice.byteLength) break;
      const startCharCode = view.getUint32(grpOffset, false);
      const endCharCode = view.getUint32(grpOffset + 4, false);
      const startGlyphId = view.getUint32(grpOffset + 8, false);
      // Guard against corrupted gigantic ranges
      if (endCharCode < startCharCode || endCharCode - startCharCode > 0x20000) continue;
      for (let cp = startCharCode; cp <= endCharCode; cp++) {
        const gid = startGlyphId + (cp - startCharCode);
        if (gid > 0) {
          map.set(cp, gid);
        }
      }
    }
  }

  return map;
}

function parseTrueTypeInternal(ttfBytes: Uint8Array): IParsedTrueTypeFont {
  if (ttfBytes.byteLength < 12) {
    throw new Error('[UniverPdfs] Invalid TrueType font: buffer shorter than 12-byte sfnt header.');
  }
  const view = new DataView(ttfBytes.buffer, ttfBytes.byteOffset, ttfBytes.byteLength);
  const sfntVersion = view.getUint32(0, false);
  if (sfntVersion !== 0x00010000 && sfntVersion !== 0x74727565) {
    throw new Error(
      `[UniverPdfs] Unsupported sfnt version 0x${sfntVersion.toString(16)} (expected TrueType 0x00010000).`
    );
  }

  const numTables = view.getUint16(4, false);
  const records: ISfntTableRecord[] = [];
  const tableSlices = new Map<string, Uint8Array>();

  for (let i = 0; i < numTables; i++) {
    const pos = 12 + i * 16;
    if (pos + 16 > ttfBytes.byteLength) break;
    const tag = readTag(ttfBytes, pos);
    const checkSum = view.getUint32(pos + 4, false);
    const offset = view.getUint32(pos + 8, false);
    const length = view.getUint32(pos + 12, false);
    if (offset + length <= ttfBytes.byteLength) {
      records.push({ tag, checkSum, offset, length });
      tableSlices.set(tag, ttfBytes.subarray(offset, offset + length));
    }
  }

  const requiredTags = ['head', 'hhea', 'maxp', 'cmap', 'hmtx', 'loca', 'glyf'];
  for (const req of requiredTags) {
    if (!tableSlices.has(req)) {
      throw new Error(`[UniverPdfs] Invalid TrueType font: missing required '${req}' table.`);
    }
  }

  const head = tableSlices.get('head')!;
  if (head.byteLength < 54) {
    throw new Error('[UniverPdfs] Invalid TrueType font: truncated head table.');
  }
  const headView = new DataView(head.buffer, head.byteOffset, head.byteLength);
  const unitsPerEm = headView.getUint16(18, false) || 1000;
  const xMin = headView.getInt16(36, false);
  const yMin = headView.getInt16(38, false);
  const xMax = headView.getInt16(40, false);
  const yMax = headView.getInt16(42, false);
  const indexToLocFormat = (headView.getInt16(50, false) === 1 ? 1 : 0) as 0 | 1;

  const maxp = tableSlices.get('maxp')!;
  if (maxp.byteLength < 6) {
    throw new Error('[UniverPdfs] Invalid TrueType font: truncated maxp table.');
  }
  const maxpView = new DataView(maxp.buffer, maxp.byteOffset, maxp.byteLength);
  const numGlyphs = maxpView.getUint16(4, false);
  if (numGlyphs <= 0) {
    throw new Error('[UniverPdfs] Invalid TrueType font: numGlyphs is 0.');
  }

  const hhea = tableSlices.get('hhea')!;
  if (hhea.byteLength < 36) {
    throw new Error('[UniverPdfs] Invalid TrueType font: truncated hhea table.');
  }
  const hheaView = new DataView(hhea.buffer, hhea.byteOffset, hhea.byteLength);
  const ascent = hheaView.getInt16(4, false);
  const descent = hheaView.getInt16(6, false);
  const lineGap = hheaView.getInt16(8, false);
  const numberOfHMetrics = Math.max(1, hheaView.getUint16(34, false));

  const hmtx = tableSlices.get('hmtx')!;
  const hmtxView = new DataView(hmtx.buffer, hmtx.byteOffset, hmtx.byteLength);
  const advanceWidths = new Uint16Array(numGlyphs);
  const leftSideBearings = new Int16Array(numGlyphs);
  let lastAdv = unitsPerEm;

  for (let g = 0; g < numGlyphs; g++) {
    if (g < numberOfHMetrics) {
      const off = g * 4;
      if (off + 4 <= hmtx.byteLength) {
        lastAdv = hmtxView.getUint16(off, false);
        leftSideBearings[g] = hmtxView.getInt16(off + 2, false);
      }
      advanceWidths[g] = lastAdv;
    } else {
      advanceWidths[g] = lastAdv;
      const lsbOff = numberOfHMetrics * 4 + (g - numberOfHMetrics) * 2;
      if (lsbOff + 2 <= hmtx.byteLength) {
        leftSideBearings[g] = hmtxView.getInt16(lsbOff, false);
      }
    }
  }

  const loca = tableSlices.get('loca')!;
  const locaView = new DataView(loca.buffer, loca.byteOffset, loca.byteLength);
  const locaOffsets = new Uint32Array(numGlyphs + 1);
  const glyfTable = tableSlices.get('glyf')!;

  for (let g = 0; g <= numGlyphs; g++) {
    if (indexToLocFormat === 0) {
      const off = g * 2;
      locaOffsets[g] = off + 2 <= loca.byteLength ? locaView.getUint16(off, false) * 2 : glyfTable.byteLength;
    } else {
      const off = g * 4;
      locaOffsets[g] = off + 4 <= loca.byteLength ? locaView.getUint32(off, false) : glyfTable.byteLength;
    }
  }

  const cmapMap = parseCmapTable(tableSlices.get('cmap')!);
  if (cmapMap.size === 0) {
    throw new Error('[UniverPdfs] Invalid TrueType font: empty or unreadable cmap table.');
  }

  return {
    inspection: {
      sfntVersion,
      tables: records.map((r) => r.tag),
      numGlyphs,
      unitsPerEm,
      ascent,
      descent,
      lineGap,
      indexToLocFormat,
      bbox: [xMin, yMin, xMax, yMax],
      mappedCodePointCount: cmapMap.size,
    },
    tableSlices,
    cmapMap,
    advanceWidths,
    leftSideBearings,
    locaOffsets,
    glyfTable,
  };
}

/**
 * Inspects a TrueType (`sfnt`) font binary and returns structural metrics and glyph counts.
 */
export function inspectTrueTypeFont(ttfBytes: Uint8Array): ITrueTypeFontInspection {
  return parseTrueTypeInternal(ttfBytes).inspection;
}

/**
 * Returns the set of Unicode code points mapped to non-zero glyph IDs in a TrueType (`sfnt`) font's `cmap` table.
 */
export function getTrueTypeMappedCodePoints(ttfBytes: Uint8Array): Set<number> {
  return new Set(parseTrueTypeInternal(ttfBytes).cmapMap.keys());
}

function getCompositeComponentGids(glyphSlice: Uint8Array): number[] {
  if (glyphSlice.byteLength < 10) return [];
  const view = new DataView(glyphSlice.buffer, glyphSlice.byteOffset, glyphSlice.byteLength);
  const numberOfContours = view.getInt16(0, false);
  if (numberOfContours >= 0) return [];

  const deps: number[] = [];
  let pos = 10;
  while (pos + 4 <= glyphSlice.byteLength) {
    const flags = view.getUint16(pos, false);
    const componentGid = view.getUint16(pos + 2, false);
    deps.push(componentGid);
    pos += 4;

    if (flags & COMPOSITE_ARG_1_AND_2_ARE_WORDS) pos += 4;
    else pos += 2;

    if (flags & COMPOSITE_WE_HAVE_A_SCALE) pos += 2;
    else if (flags & COMPOSITE_WE_HAVE_AN_X_AND_Y_SCALE) pos += 4;
    else if (flags & COMPOSITE_WE_HAVE_A_TWO_BY_TWO) pos += 8;

    if ((flags & COMPOSITE_MORE_COMPONENTS) === 0) break;
  }
  return deps;
}

function remapCompositeGlyphBytes(glyphSlice: Uint8Array, oldToNewGid: Map<number, number>): Uint8Array {
  const cloned = glyphSlice.slice();
  if (cloned.byteLength < 10) return cloned;
  const view = new DataView(cloned.buffer, cloned.byteOffset, cloned.byteLength);
  if (view.getInt16(0, false) >= 0) return cloned;

  let pos = 10;
  while (pos + 4 <= cloned.byteLength) {
    const flags = view.getUint16(pos, false);
    const oldCompGid = view.getUint16(pos + 2, false);
    const newCompGid = oldToNewGid.get(oldCompGid) ?? 0;
    view.setUint16(pos + 2, newCompGid, false);
    pos += 4;

    if (flags & COMPOSITE_ARG_1_AND_2_ARE_WORDS) pos += 4;
    else pos += 2;

    if (flags & COMPOSITE_WE_HAVE_A_SCALE) pos += 2;
    else if (flags & COMPOSITE_WE_HAVE_AN_X_AND_Y_SCALE) pos += 4;
    else if (flags & COMPOSITE_WE_HAVE_A_TWO_BY_TWO) pos += 8;

    if ((flags & COMPOSITE_MORE_COMPONENTS) === 0) break;
  }
  return cloned;
}

function buildCompactCmapTable(pairs: Array<{ cp: number; gid: number }>): Uint8Array {
  const sorted = [...pairs].sort((a, b) => a.cp - b.cp);

  // 1. Build Format 4 subtable for BMP codePoints (<= 0xFFFF)
  const bmpPairs = sorted.filter((p) => p.cp >= 0 && p.cp <= 0xffff && p.cp !== 0xffff);
  interface IFmt4Seg {
    start: number;
    end: number;
    delta: number;
  }
  const segs: IFmt4Seg[] = [];
  for (const p of bmpPairs) {
    const delta = (p.gid - p.cp) & 0xffff;
    const prev = segs[segs.length - 1];
    if (prev && prev.end + 1 === p.cp && prev.delta === delta) {
      prev.end = p.cp;
    } else {
      segs.push({ start: p.cp, end: p.cp, delta });
    }
  }
  // Mandatory sentinel segment 0xFFFF..0xFFFF
  segs.push({ start: 0xffff, end: 0xffff, delta: 1 });

  const segCount = segs.length;
  const segCountX2 = segCount * 2;
  let highestPow2 = 1;
  let entrySelector = 0;
  while (highestPow2 * 2 <= segCount) {
    highestPow2 *= 2;
    entrySelector++;
  }
  const searchRange = highestPow2 * 2;
  const rangeShift = segCountX2 - searchRange;

  const fmt4Len = 16 + segCount * 8;
  const fmt4 = new Uint8Array(fmt4Len);
  const f4v = new DataView(fmt4.buffer);
  f4v.setUint16(0, 4, false); // format
  f4v.setUint16(2, fmt4Len, false); // length
  f4v.setUint16(4, 0, false); // language
  f4v.setUint16(6, segCountX2, false);
  f4v.setUint16(8, searchRange, false);
  f4v.setUint16(10, entrySelector, false);
  f4v.setUint16(12, rangeShift, false);

  const endCodeOff = 14;
  const startCodeOff = endCodeOff + segCountX2 + 2; // +2 for reservedPad
  const idDeltaOff = startCodeOff + segCountX2;
  const idRangeOff = idDeltaOff + segCountX2;

  for (let i = 0; i < segCount; i++) {
    f4v.setUint16(endCodeOff + i * 2, segs[i].end, false);
    f4v.setUint16(startCodeOff + i * 2, segs[i].start, false);
    f4v.setUint16(idDeltaOff + i * 2, segs[i].delta, false);
    f4v.setUint16(idRangeOff + i * 2, 0, false);
  }

  // 2. Build Format 12 subtable for full UCS-4 Unicode (BMP + Astral planes)
  interface IFmt12Group {
    startChar: number;
    endChar: number;
    startGid: number;
  }
  const groups: IFmt12Group[] = [];
  for (const p of sorted) {
    const prev = groups[groups.length - 1];
    if (prev && prev.endChar + 1 === p.cp && prev.startGid + (p.cp - prev.startChar) === p.gid) {
      prev.endChar = p.cp;
    } else {
      groups.push({ startChar: p.cp, endChar: p.cp, startGid: p.gid });
    }
  }
  const fmt12Len = 16 + groups.length * 12;
  const fmt12 = new Uint8Array(fmt12Len);
  const f12v = new DataView(fmt12.buffer);
  f12v.setUint16(0, 12, false); // format 12
  f12v.setUint16(2, 0, false); // reserved
  f12v.setUint32(4, fmt12Len, false);
  f12v.setUint32(8, 0, false); // language
  f12v.setUint32(12, groups.length, false);
  for (let i = 0; i < groups.length; i++) {
    const off = 16 + i * 12;
    f12v.setUint32(off, groups[i].startChar, false);
    f12v.setUint32(off + 4, groups[i].endChar, false);
    f12v.setUint32(off + 8, groups[i].startGid, false);
  }

  // cmap header: 3 encoding records -> (0,3)->fmt4, (3,1)->fmt4, (3,10)->fmt12
  const headerLen = 4 + 3 * 8;
  const fmt4Offset = headerLen;
  const fmt12Offset = headerLen + fmt4Len;
  const totalLen = fmt12Offset + fmt12Len;
  const out = new Uint8Array(totalLen);
  const outView = new DataView(out.buffer);
  outView.setUint16(0, 0, false); // version
  outView.setUint16(2, 3, false); // numTables

  // Record 0: Unicode 2.0 BMP (0, 3)
  outView.setUint16(4, 0, false);
  outView.setUint16(6, 3, false);
  outView.setUint32(8, fmt4Offset, false);

  // Record 1: Windows Unicode BMP (3, 1)
  outView.setUint16(12, 3, false);
  outView.setUint16(14, 1, false);
  outView.setUint32(16, fmt4Offset, false);

  // Record 2: Windows Unicode Full UCS-4 (3, 10)
  outView.setUint16(20, 3, false);
  outView.setUint16(22, 10, false);
  outView.setUint32(24, fmt12Offset, false);

  out.set(fmt4, fmt4Offset);
  out.set(fmt12, fmt12Offset);
  return out;
}

function buildCompactPostTable(): Uint8Array {
  // Format 3.0 post table (32 bytes, zero glyph name strings -> eliminates 300KB+ glyph name tables)
  const post = new Uint8Array(32);
  const view = new DataView(post.buffer);
  view.setUint32(0, 0x00030000, false); // Version 3.0
  view.setInt32(4, 0, false); // italicAngle
  view.setInt16(8, -100, false); // underlinePosition
  view.setInt16(10, 50, false); // underlineThickness
  view.setUint32(12, 0, false); // isFixedPitch
  return post;
}

function buildMinimalNameTable(familyName = 'UniverSubsetTTF'): Uint8Array {
  const asciiBytes = new TextEncoder().encode(familyName);
  const utf16Bytes = new Uint8Array(familyName.length * 2);
  for (let i = 0; i < familyName.length; i++) {
    const code = familyName.charCodeAt(i);
    utf16Bytes[i * 2] = (code >> 8) & 0xff;
    utf16Bytes[i * 2 + 1] = code & 0xff;
  }

  // Name IDs: 1 (Family), 2 (Subfamily 'Regular'), 4 (Full), 6 (PostScript)
  const nameIds = [1, 2, 4, 6];
  const recordsCount = nameIds.length * 2; // Platform 1 (Mac) + Platform 3 (Windows)
  const storageOffset = 6 + recordsCount * 12;
  const totalLen = storageOffset + asciiBytes.length + utf16Bytes.length;
  const buf = new Uint8Array(totalLen);
  const view = new DataView(buf.buffer);
  view.setUint16(0, 0, false); // format
  view.setUint16(2, recordsCount, false);
  view.setUint16(4, storageOffset, false);

  let recIdx = 0;
  for (const nameId of nameIds) {
    const off = 6 + recIdx * 12;
    view.setUint16(off, 1, false); // Macintosh
    view.setUint16(off + 2, 0, false);
    view.setUint16(off + 4, 0, false);
    view.setUint16(off + 6, nameId, false);
    view.setUint16(off + 8, asciiBytes.length, false);
    view.setUint16(off + 10, 0, false);
    recIdx++;
  }
  for (const nameId of nameIds) {
    const off = 6 + recIdx * 12;
    view.setUint16(off, 3, false); // Windows
    view.setUint16(off + 2, 1, false); // Unicode BMP
    view.setUint16(off + 4, 0x0409, false); // en-US
    view.setUint16(off + 6, nameId, false);
    view.setUint16(off + 8, utf16Bytes.length, false);
    view.setUint16(off + 10, asciiBytes.length, false);
    recIdx++;
  }

  buf.set(asciiBytes, storageOffset);
  buf.set(utf16Bytes, storageOffset + asciiBytes.length);
  return buf;
}

function buildMinimalOs2Table(ascent: number, descent: number): Uint8Array {
  const os2 = new Uint8Array(78);
  const view = new DataView(os2.buffer);
  view.setUint16(0, 1, false); // version 1
  view.setInt16(2, 600, false); // xAvgCharWidth
  view.setUint16(4, 400, false); // usWeightClass (Regular)
  view.setUint16(6, 5, false); // usWidthClass (Medium)
  view.setUint16(62, 0x0040, false); // fsSelection (REGULAR)
  view.setUint16(64, 0x0020, false); // usFirstCharIndex
  view.setUint16(66, 0x9fff, false); // usLastCharIndex
  view.setInt16(68, ascent, false); // sTypoAscender
  view.setInt16(70, descent, false); // sTypoDescender
  view.setInt16(72, 0, false); // sTypoLineGap
  view.setUint16(74, Math.max(0, ascent), false); // usWinAscent
  view.setUint16(76, Math.max(0, -descent), false); // usWinDescent
  return os2;
}

function assembleSfntBinary(tables: Record<string, Uint8Array>): Uint8Array {
  const sortedTags = Object.keys(tables).sort();
  const numTables = sortedTags.length;

  let highestPow2 = 1;
  let entrySelector = 0;
  while (highestPow2 * 2 <= numTables) {
    highestPow2 *= 2;
    entrySelector++;
  }
  const searchRange = highestPow2 * 16;
  const rangeShift = numTables * 16 - searchRange;

  const dirLength = 12 + numTables * 16;
  let totalLength = dirLength;
  for (const tag of sortedTags) {
    totalLength += (tables[tag].byteLength + 3) & ~3;
  }

  const out = new Uint8Array(totalLength);
  const view = new DataView(out.buffer);
  view.setUint32(0, 0x00010000, false); // TrueType sfnt version
  view.setUint16(4, numTables, false);
  view.setUint16(6, searchRange, false);
  view.setUint16(8, entrySelector, false);
  view.setUint16(10, rangeShift, false);

  let cursor = dirLength;
  let headOffsetInFile = -1;

  sortedTags.forEach((tag, idx) => {
    const slice = tables[tag];
    if (tag === 'head' && slice.byteLength >= 12) {
      // Zero checkSumAdjustment before computing checksum
      const copy = slice.slice();
      new DataView(copy.buffer).setUint32(8, 0, false);
      tables[tag] = copy;
      headOffsetInFile = cursor;
    }
    const finalSlice = tables[tag];
    const checkSum = computeSfntChecksum(finalSlice);
    const recOff = 12 + idx * 16;
    writeTag(out, recOff, tag);
    view.setUint32(recOff + 4, checkSum, false);
    view.setUint32(recOff + 8, cursor, false);
    view.setUint32(recOff + 12, finalSlice.byteLength, false);

    out.set(finalSlice, cursor);
    cursor += (finalSlice.byteLength + 3) & ~3;
  });

  if (headOffsetInFile >= 0) {
    const fullCheckSum = computeSfntChecksum(out);
    const adjustment = (0xb1b0afba - fullCheckSum) >>> 0;
    view.setUint32(headOffsetInFile + 8, adjustment, false);
  }

  return out;
}

/**
 * Pure-TS TrueType (`TTF`) Font Subsetter:
 * Extracts `.notdef` (GID 0), all requested Unicode `codePoints`, and recursive composite glyph
 * dependencies (`numberOfContours < 0`), rebuilding compact `glyf`, `loca`, `hmtx`, `hhea`,
 * `maxp`, `head`, `cmap`, `post`, `name`, and `OS/2` tables into a valid subset TTF `Uint8Array`.
 */
export function subsetTrueTypeFont(ttfBytes: Uint8Array, codePoints: number[]): ISubsetFontResult {
  const parsed = parseTrueTypeInternal(ttfBytes);
  const { inspection, tableSlices, cmapMap, advanceWidths, leftSideBearings, locaOffsets, glyfTable } = parsed;

  const oldToNewGid = new Map<number, number>();
  const newToOldGid: number[] = [];

  const enqueueOldGid = (oldGid: number): number => {
    const clamped = oldGid >= 0 && oldGid < inspection.numGlyphs ? oldGid : 0;
    const existing = oldToNewGid.get(clamped);
    if (existing !== undefined) return existing;

    const assigned = newToOldGid.length;
    oldToNewGid.set(clamped, assigned);
    newToOldGid.push(clamped);

    // Resolve composite glyph component dependencies recursively
    const gStart = locaOffsets[clamped];
    const gEnd = locaOffsets[clamped + 1];
    if (gEnd > gStart && gEnd <= glyfTable.byteLength) {
      const slice = glyfTable.subarray(gStart, gEnd);
      const compDeps = getCompositeComponentGids(slice);
      for (const depOldGid of compDeps) {
        enqueueOldGid(depOldGid);
      }
    }
    return assigned;
  };

  // GID 0 (.notdef) MUST always be at subset GID 0
  enqueueOldGid(0);

  const uniqueCps = Array.from(new Set(codePoints.filter((cp) => Number.isInteger(cp) && cp > 0))).sort(
    (a, b) => a - b
  );
  const codePointToGid: Record<number, number> = {};
  const cmapPairs: Array<{ cp: number; gid: number }> = [];

  for (const cp of uniqueCps) {
    const oldGid = cmapMap.get(cp);
    if (oldGid !== undefined && oldGid > 0 && oldGid < inspection.numGlyphs) {
      const newGid = enqueueOldGid(oldGid);
      codePointToGid[cp] = newGid;
      cmapPairs.push({ cp, gid: newGid });
    }
  }

  const subsetGlyphCount = newToOldGid.length;
  const remappedGlyphChunks: Uint8Array[] = [];
  let totalGlyfBytes = 0;

  for (let newGid = 0; newGid < subsetGlyphCount; newGid++) {
    const oldGid = newToOldGid[newGid];
    const gStart = locaOffsets[oldGid];
    const gEnd = locaOffsets[oldGid + 1];
    if (gEnd > gStart && gEnd <= glyfTable.byteLength) {
      const rawSlice = glyfTable.subarray(gStart, gEnd);
      const remapped = remapCompositeGlyphBytes(rawSlice, oldToNewGid);
      // Pad each glyph to 2-byte alignment so short `loca` (offset / 2) is lossless
      const paddedLen = (remapped.byteLength + 1) & ~1;
      if (paddedLen !== remapped.byteLength) {
        const padded = new Uint8Array(paddedLen);
        padded.set(remapped);
        remappedGlyphChunks.push(padded);
      } else {
        remappedGlyphChunks.push(remapped);
      }
      totalGlyfBytes += paddedLen;
    } else {
      remappedGlyphChunks.push(new Uint8Array(0));
    }
  }

  const subsetIndexToLocFormat: 0 | 1 = totalGlyfBytes <= 0x1fffe ? 0 : 1;
  const newGlyf = new Uint8Array(Math.max(4, totalGlyfBytes));
  const newLoca = new Uint8Array(
    subsetIndexToLocFormat === 0 ? (subsetGlyphCount + 1) * 2 : (subsetIndexToLocFormat ? (subsetGlyphCount + 1) * 4 : 0)
  );
  const locaView = new DataView(newLoca.buffer);

  let glyfCursor = 0;
  for (let g = 0; g < subsetGlyphCount; g++) {
    if (subsetIndexToLocFormat === 0) {
      locaView.setUint16(g * 2, glyfCursor >>> 1, false);
    } else {
      locaView.setUint32(g * 4, glyfCursor, false);
    }
    const chunk = remappedGlyphChunks[g];
    if (chunk.byteLength > 0) {
      newGlyf.set(chunk, glyfCursor);
      glyfCursor += chunk.byteLength;
    }
  }
  if (subsetIndexToLocFormat === 0) {
    locaView.setUint16(subsetGlyphCount * 2, glyfCursor >>> 1, false);
  } else {
    locaView.setUint32(subsetGlyphCount * 4, glyfCursor, false);
  }

  // Rebuild hmtx & gidAdvanceWidths
  const newHmtx = new Uint8Array(subsetGlyphCount * 4);
  const hmtxView = new DataView(newHmtx.buffer);
  const gidAdvanceWidths: number[] = new Array(subsetGlyphCount);
  for (let g = 0; g < subsetGlyphCount; g++) {
    const oldGid = newToOldGid[g];
    const adv = advanceWidths[oldGid] ?? inspection.unitsPerEm;
    const lsb = leftSideBearings[oldGid] ?? 0;
    gidAdvanceWidths[g] = adv;
    hmtxView.setUint16(g * 4, adv, false);
    hmtxView.setInt16(g * 4 + 2, lsb, false);
  }

  // Rebuild head
  const newHead = tableSlices.get('head')!.slice();
  const newHeadView = new DataView(newHead.buffer);
  newHeadView.setUint32(8, 0, false); // checkSumAdjustment
  newHeadView.setInt16(50, subsetIndexToLocFormat, false);

  // Rebuild hhea
  const newHhea = tableSlices.get('hhea')!.slice();
  new DataView(newHhea.buffer).setUint16(34, subsetGlyphCount, false);

  // Rebuild maxp
  const newMaxp = tableSlices.get('maxp')!.slice();
  new DataView(newMaxp.buffer).setUint16(4, subsetGlyphCount, false);

  // Rebuild OS/2, cmap, name, post
  const origOs2 = tableSlices.get('OS/2');
  const newOs2 = origOs2 ? origOs2.slice() : buildMinimalOs2Table(inspection.ascent, inspection.descent);
  const newCmap = buildCompactCmapTable(cmapPairs);
  const newName = buildMinimalNameTable('UniverSubsetTTF');
  const newPost = buildCompactPostTable();

  const subsetBytes = assembleSfntBinary({
    'OS/2': newOs2,
    cmap: newCmap,
    glyf: newGlyf,
    head: newHead,
    hhea: newHhea,
    hmtx: newHmtx,
    loca: newLoca,
    maxp: newMaxp,
    name: newName,
    post: newPost,
  });

  return {
    subsetBytes,
    originalByteLength: ttfBytes.byteLength,
    subsetByteLength: subsetBytes.byteLength,
    glyphCount: subsetGlyphCount,
    codePointToGid,
    gidAdvanceWidths,
    unitsPerEm: inspection.unitsPerEm,
    ascent: inspection.ascent,
    descent: inspection.descent,
    bbox: inspection.bbox,
  };
}

function buildSimpleRectGlyph(xMin: number, yMin: number, xMax: number, yMax: number): Uint8Array {
  // Valid 1-contour 4-point TrueType simple glyph outline (clockwise rectangle)
  // Header (10B) + endPtsOfContours (2B: [3]) + instructionLength (2B: 0)
  // + flags (4B: ON_CURVE=0x01) + xCoords (4 * int16 = 8B) + yCoords (4 * int16 = 8B) = 34 bytes
  const buf = new Uint8Array(34);
  const view = new DataView(buf.buffer);
  view.setInt16(0, 1, false); // numberOfContours = 1
  view.setInt16(2, xMin, false);
  view.setInt16(4, yMin, false);
  view.setInt16(6, xMax, false);
  view.setInt16(8, yMax, false);
  view.setUint16(10, 3, false); // endPtsOfContours[0] = 3 (4 points)
  view.setUint16(12, 0, false); // instructionLength = 0

  // 4 flags: ON_CURVE_POINT (0x01) with 16-bit delta coordinates
  buf[14] = 0x01;
  buf[15] = 0x01;
  buf[16] = 0x01;
  buf[17] = 0x01;

  // Relative X deltas: p0=xMin, p1=0, p2=(xMax-xMin), p3=0
  view.setInt16(18, xMin, false);
  view.setInt16(20, 0, false);
  view.setInt16(22, xMax - xMin, false);
  view.setInt16(24, 0, false);

  // Relative Y deltas: p0=yMin, p1=(yMax-yMin), p2=0, p3=-(yMax-yMin)
  view.setInt16(26, yMin, false);
  view.setInt16(28, yMax - yMin, false);
  view.setInt16(30, 0, false);
  view.setInt16(32, -(yMax - yMin), false);

  return buf;
}

function buildCompositeTestGlyph(compGidA: number, compGidB: number): Uint8Array {
  // Valid composite glyph (`numberOfContours = -1`) referencing two component glyphs
  const buf = new Uint8Array(26);
  const view = new DataView(buf.buffer);
  view.setInt16(0, -1, false); // composite!
  view.setInt16(2, 40, false);
  view.setInt16(4, 0, false);
  view.setInt16(6, 920, false);
  view.setInt16(8, 780, false);

  // Component 1: MORE_COMPONENTS | ARG_1_AND_2_ARE_WORDS | ARGS_ARE_XY_VALUES (0x0023)
  view.setUint16(10, COMPOSITE_MORE_COMPONENTS | COMPOSITE_ARG_1_AND_2_ARE_WORDS | 0x0002, false);
  view.setUint16(12, compGidA, false);
  view.setInt16(14, 0, false);
  view.setInt16(16, 0, false);

  // Component 2: ARG_1_AND_2_ARE_WORDS | ARGS_ARE_XY_VALUES (0x0003)
  view.setUint16(18, COMPOSITE_ARG_1_AND_2_ARE_WORDS | 0x0002, false);
  view.setUint16(20, compGidB, false);
  view.setInt16(22, 120, false);
  view.setInt16(24, 80, false);

  return buf;
}

const DEFAULT_FIXTURE_CJK_TEXT =
  '顺丰电子面单三联采购出库套打模板含追溯码明细表与签收红章芋道企业级报表订单编号客户名称收货地址商品规格数量单价金额合计已核验保价运输次日达陆运专票普票上海浦东张江高科技园区北京深圳杭州中文矢量可检索字体子集化测试一二三四五六七八九十百千万零元角分年月日时分秒页共第内部资料复印无效财务专用章仓库签章项目摘要审批人日期说明状态通过待审比例增长率完成度月度季度年度工业传感器模块控制器精密组件华东华南华北经营简报核心正常行出裁切外溢邻格张工据态入跨表头斑马纹连续性证序左对齐顶部底右缩小字自适应多段混排长文本示例全角标点备注生僻图标缺诊断差错交付固高将在严绝向下方元素位边之居垂直率当紧凑动至低保留收编备品套首侵入仅末尾现重叠栏准版地定容倍后短西框超的界最整列式宽值币包装显窄默认照开启流转异未光栅兼×¥￥，、。：；！？（）【】《》％—–·“”‘’｜★';

/**
 * Deterministically builds a valid, self-contained TrueType (`sfnt` `0x00010000`) font fixture
 * containing `.notdef`, printable ASCII (`0x20..0x7E`), CJK ideographs (200+ glyphs by default),
 * and a composite glyph (`U+2605` `'★'`) for clean-room unit testing without external binary files.
 */
export function buildMinimalTestTrueTypeFont(extraCodePoints?: number[]): Uint8Array {
  const cpSet = new Set<number>();
  for (let ascii = 0x20; ascii <= 0x7e; ascii++) {
    cpSet.add(ascii);
  }
  for (const ch of DEFAULT_FIXTURE_CJK_TEXT) {
    const cp = ch.codePointAt(0);
    if (cp) cpSet.add(cp);
  }
  // Add an extra range of CJK Unified Ideographs (U+4E00..U+4EFF, 256 glyphs) so full font > 18KB
  for (let cp = 0x4e00; cp <= 0x4eff; cp++) {
    cpSet.add(cp);
  }
  for (const cp of extraCodePoints ?? []) {
    if (cp > 0) cpSet.add(cp);
  }
  cpSet.add(0x2605); // '★' composite glyph

  const sortedCps = Array.from(cpSet).sort((a, b) => a - b);
  const glyphSlices: Uint8Array[] = [];
  const advances: number[] = [];
  const cmapPairs: Array<{ cp: number; gid: number }> = [];

  // GID 0: .notdef
  glyphSlices.push(buildSimpleRectGlyph(50, 0, 450, 750));
  advances.push(500);

  for (const cp of sortedCps) {
    const gid = glyphSlices.length;
    cmapPairs.push({ cp, gid });
    if (cp === 0x20) {
      glyphSlices.push(new Uint8Array(0)); // Space has empty outline
      advances.push(300);
    } else if (cp === 0x2605 && glyphSlices.length >= 3) {
      glyphSlices.push(buildCompositeTestGlyph(1, 2));
      advances.push(1000);
    } else if (cp < 128) {
      glyphSlices.push(buildSimpleRectGlyph(40, 0, 520, 720));
      advances.push(580);
    } else {
      const inset = 40 + (cp % 7) * 10;
      glyphSlices.push(buildSimpleRectGlyph(inset, -60, 960 - inset, 820));
      advances.push(1000);
    }
  }

  const numGlyphs = glyphSlices.length;
  const totalGlyfLen = glyphSlices.reduce((sum, g) => sum + ((g.byteLength + 1) & ~1), 0);
  const glyf = new Uint8Array(Math.max(4, totalGlyfLen));
  const loca = new Uint8Array((numGlyphs + 1) * 4);
  const locaView = new DataView(loca.buffer);

  let cursor = 0;
  for (let g = 0; g < numGlyphs; g++) {
    locaView.setUint32(g * 4, cursor, false);
    glyf.set(glyphSlices[g], cursor);
    cursor += (glyphSlices[g].byteLength + 1) & ~1;
  }
  locaView.setUint32(numGlyphs * 4, cursor, false);

  const head = new Uint8Array(54);
  const headView = new DataView(head.buffer);
  headView.setUint32(0, 0x00010000, false); // version 1.0
  headView.setUint32(4, 0x00010000, false); // fontRevision
  headView.setUint32(12, 0x5f0f3cf5, false); // magicNumber
  headView.setUint16(16, 0x000b, false); // flags
  headView.setUint16(18, 1000, false); // unitsPerEm = 1000
  headView.setInt16(36, 0, false); // xMin
  headView.setInt16(38, -140, false); // yMin
  headView.setInt16(40, 1000, false); // xMax
  headView.setInt16(42, 860, false); // yMax
  headView.setInt16(50, 1, false); // indexToLocFormat = 1 (long)

  const hhea = new Uint8Array(36);
  const hheaView = new DataView(hhea.buffer);
  hheaView.setUint32(0, 0x00010000, false);
  hheaView.setInt16(4, 860, false); // ascent
  hheaView.setInt16(6, -140, false); // descent
  hheaView.setInt16(8, 0, false); // lineGap
  hheaView.setUint16(10, 1000, false); // advanceWidthMax
  hheaView.setUint16(34, numGlyphs, false); // numberOfHMetrics

  const maxp = new Uint8Array(32);
  const maxpView = new DataView(maxp.buffer);
  maxpView.setUint32(0, 0x00010000, false);
  maxpView.setUint16(4, numGlyphs, false);
  maxpView.setUint16(6, 8, false); // maxPoints
  maxpView.setUint16(8, 2, false); // maxContours
  maxpView.setUint16(10, 16, false); // maxCompositePoints
  maxpView.setUint16(12, 4, false); // maxCompositeContours
  maxpView.setUint16(30, 2, false); // maxComponentDepth

  const hmtx = new Uint8Array(numGlyphs * 4);
  const hmtxView = new DataView(hmtx.buffer);
  for (let g = 0; g < numGlyphs; g++) {
    hmtxView.setUint16(g * 4, advances[g], false);
    hmtxView.setInt16(g * 4 + 2, 40, false);
  }

  return assembleSfntBinary({
    'OS/2': buildMinimalOs2Table(860, -140),
    cmap: buildCompactCmapTable(cmapPairs),
    glyf,
    head,
    hhea,
    hmtx,
    loca,
    maxp,
    name: buildMinimalNameTable('UniverTestSansCJK'),
    post: buildCompactPostTable(),
  });
}
