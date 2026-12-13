import {
  AlignTypeH,
  AlignTypeV,
  BooleanNumber,
  CustomRangeType,
  DashStyleType,
  DataStreamTreeTokenType,
  DocStyleType,
  generateRandomId,
  GridType,
  type IDocStyle,
  type IDocStyles,
  type IDocumentBody,
  type IDocumentData,
  type IDocumentNote,
  type IParagraphStyle,
  type ITable,
  type ITableBorderDefaults,
  type ITableCell,
  type ITableCellBorder,
  type ITableRow,
  type ITextStyle,
  NumberUnitType,
  ObjectRelativeFromH,
  ObjectRelativeFromV,
  PositionedObjectLayoutType,
  SpacingRule,
  TableLayoutType,
  TableRowHeightRule,
  TableSizeType,
  TextDecoration,
  Tools,
  VerticalAlignmentType,
  WrapTextType,
} from '@univerjs/core';
import type {
  CitationStyle,
  DocCalloutPreset,
  DocEmbeddedChartType,
  DocImageWrapType,
  DocListGlyphType,
  DocNoteNumberFormat,
  DocNoteRestartRule,
  DocPageOrientation,
  DocSectionBreakKind,
  DocSeparatorDashStyle,
  DocTableBorderPreset,
  DocTableCellSlashType,
  DocTabStopAlignment,
  DocTabStopLeader,
  DocTextDirection,
  IDocAreaRegion,
  IDocAuthorityCitation,
  IDocBookmark,
  IDocCalloutBlock,
  IDocCaptionEntry,
  IDocCellBorderEdgeSpec,
  IDocCitationSource,
  IDocCommentReply,
  IDocCommentThread,
  IDocCornerBadge,
  IDocCrossReference,
  IDocEmbedBlock,
  IDocEmbeddedChart,
  IDocImageTransformSpec,
  IDocImportWarning,
  IDocIndexEntry,
  IDocInlineFormula,
  IDocLabelBadge,
  IDocLineNumberingConfig,
  IDocMiniSheet,
  IDocNoteSettings,
  IDocPageBorderAndGutterConfig,
  IDocPageBorderConfig,
  IDocParagraphBorderShadingSpec,
  IDocParagraphPaginationSpec,
  IDocPrintConfig,
  IDocQuoteBlock,
  IDocSmartArtSpec,
  IDocStyledSeparatorEntry,
  IDocTableBorderSide,
  IDocTableCellBorders,
  IDocTableCellProperties,
  IDocTableOfAuthoritiesBlockConfig,
  IDocTableRowLoopConfig,
  IDocTabStop,
  IDocTermIndexBlock,
  IDocTitleProperties,
  IDocTrackRevision,
} from '../types/doc-sdt';
import { renderDocChartToSvgDataUri, UNIVER_DOC_CHART_PALETTE } from '../utils/doc-charts-and-shapes';
import {
  evaluateDocMiniSheet,
  insertDocMiniSheetInSnapshot,
  listDocMiniSheets,
} from '../utils/doc-pro-enhancements';
import {
  computeAuthorInitials,
  listDocCommentsFromSnapshot,
  sanitizeDocHyperlinkUrl,
} from '../utils/doc-round3-enhancements';
import { inflateRawSync } from './doc-legacy-compat';
import {
  getDocParagraphDirection,
  getDocTableCellProperties,
  getDocTableDirection,
} from '../utils/doc-bidi-and-editing';
import {
  getDocListsFromSnapshot,
  getDocNoteSettingsFromSnapshot,
  listDocNotesFromSnapshot,
  renumberDocNotesInPlace,
  resolveListIdGlyphType,
} from '../utils/doc-notes-and-lists';
import {
  getDocAreasFromSnapshot,
  getDocLabelBadgesFromSnapshot,
  getDocMainBadgeFromSnapshot,
} from '../utils/doc-areas-and-badges';
import {
  getDocEmbedBlocksFromSnapshot,
  getStyledSeparatorsFromSnapshot,
  renderStyledSeparatorSvg,
  sanitizeDocEmbedUrl,
} from '../utils/doc-cascade-and-particles';
import {
  getColumnGroupConfigFromSnapshot,
  getDocLineNumberingFromSnapshot,
  getDocPageBorderAndGutterFromSnapshot,
  parseParagraphBorderLine,
} from '../utils/doc-layout-and-typography';
import {
  attachSmartArtMetaRangeOnBody,
  buildTaFieldInstrText,
  buildToaFieldInstrText,
  findMergedMasterInTableRows,
  listDocAuthorityCitations,
  listDocCaptions,
  listDocCitations,
  listDocCrossRefs,
  listDocFields,
  listLiveSmartArts,
  normalizeDocCaptionCategory,
  parseFieldInstrString,
  parseTaFieldInstrText,
  parseToaFieldInstrText,
  renderSmartArtToSvgDataUri,
} from '../utils/doc-smartart-and-fields';
import {
  buildStructuredDocData,
  DOC_TRACK_DELETE_STYLE,
  DOC_TRACK_INSERT_STYLE,
  type DocBuilderBlockInput,
  evaluateDocTableFormulas,
  evaluateDocTableFormulasInPlace,
  extractDocFieldInstruction,
  fillDatasetIntoDocSnapshot,
  flattenCascaderLeafItems,
  type IDocBuilderCellMarginPt,
  type IDocBuilderParagraphInput,
  type IDocBuilderTableCellInput,
  type IDocBuilderTableInput,
  listDocSdtControls,
  normalizeDocDrawingsAndPluginResource,
  parseSdtRangeToResolved,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  resolvePathValue,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
import {
  listDocIndexEntries,
  parseXeFieldInstrText,
} from '../utils/doc-live-formula-and-index';
import {
  attachDrawingMetaRangeOnBody,
  listDocBookmarks,
  listDocCallouts,
  listDocInlineFormulas,
  listDocQuotes,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
  resolveTableHeaderRowCount,
} from '../utils/doc-v204-enhancements';
import {
  decryptDocxBytes,
  DocxImportError,
  type DocxImportErrorCode,
  encryptDocxBytes,
  type IDocxEncryptionOptions,
  isEncryptedDocxBytes,
} from './docx-encryption';

export {
  decryptDocxBytes,
  DocxImportError,
  type DocxImportErrorCode,
  encryptDocxBytes,
  type IDocxEncryptionOptions,
  isEncryptedDocxBytes,
};

export interface IDocxExportOptions {
  signatureImageDataUrl?: string;
  watermarkLayer?: 'behind' | 'front';
  watermarkText?: string;
  imageWatermarkDataUrl?: string;
  password?: string;
  encryptionOptions?: IDocxEncryptionOptions;
  data?: Record<string, unknown>;
}

export interface IDocxParseOptions {
  title?: string;
  password?: string;
}

export interface IDocxImportReport {
  documentData: IDocumentData;
  warnings: IDocImportWarning[];
}

export interface IDocxExportCapabilitiesReport {
  tableCount: number;
  imageCount: number;
  headerCount: number;
  footerCount: number;
  sdtCount: number;
  pageBreakCount: number;
  notesCount: number;
  snapshotByteSize: number;
  warnings: string[];
}

export function inspectDocxExportCapabilities(snapshot: Partial<IDocumentData> | null | undefined): IDocxExportCapabilitiesReport {
  const body = snapshot?.body;
  const stream = body?.dataStream ?? '';
  const tableCount = body?.tables?.length ?? 0;
  const imageCount = Object.keys(snapshot?.drawings ?? {}).length;
  const headerCount = Object.keys(snapshot?.headers ?? {}).length;
  const footerCount = Object.keys(snapshot?.footers ?? {}).length;
  const sdtCount = (body?.customRanges ?? []).filter((r) => r.rangeType === CustomRangeType.SDT).length;
  let pageBreakCount = 0;
  for (let i = 0; i < stream.length; i++) {
    if (stream[i] === DataStreamTreeTokenType.PAGE_BREAK) pageBreakCount++;
  }
  const notesCount = Object.keys(snapshot?.notes ?? {}).length;
  let snapshotByteSize = 0;
  try {
    snapshotByteSize = new TextEncoder().encode(JSON.stringify(snapshot ?? {})).byteLength;
  } catch {
    snapshotByteSize = 0;
  }
  const warnings: string[] = [];
  return {
    tableCount,
    imageCount,
    headerCount,
    footerCount,
    sdtCount,
    pageBreakCount,
    notesCount,
    snapshotByteSize,
    warnings,
  };
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function unescapeXml(str: string): string {
  return str
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

const CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

interface IZipEntryInput {
  name: string;
  content: string | Uint8Array;
}

const DEFLATE_LEN_BASE = [
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131,
  163, 195, 227, 258,
];
const DEFLATE_LEN_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];
const DEFLATE_DIST_BASE = [
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049,
  3073, 4097, 6145, 8193, 12289, 16385, 24577,
];
const DEFLATE_DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
];

/**
 * Pure-TS synchronous RFC 1951 raw DEFLATE compressor (Fixed Huffman + 32 KB LZ77 hash chain).
 * Works identically in browser and Node without external dependencies.
 */
function deflateRawSyncPure(src: Uint8Array): Uint8Array {
  const out: number[] = [];
  let bitBuf = 0;
  let bitCount = 0;

  const writeBitsLsb = (val: number, n: number) => {
    for (let i = 0; i < n; i++) {
      bitBuf |= ((val >>> i) & 1) << bitCount;
      bitCount++;
      if (bitCount === 8) {
        out.push(bitBuf);
        bitBuf = 0;
        bitCount = 0;
      }
    }
  };

  const writeCodeMsb = (code: number, n: number) => {
    for (let i = n - 1; i >= 0; i--) {
      bitBuf |= ((code >>> i) & 1) << bitCount;
      bitCount++;
      if (bitCount === 8) {
        out.push(bitBuf);
        bitBuf = 0;
        bitCount = 0;
      }
    }
  };

  const writeFixedSym = (sym: number) => {
    if (sym <= 143) {
      writeCodeMsb(0x30 + sym, 8);
    } else if (sym <= 255) {
      writeCodeMsb(0x190 + (sym - 144), 9);
    } else if (sym <= 279) {
      writeCodeMsb(sym - 256, 7);
    } else {
      writeCodeMsb(0xc0 + (sym - 280), 8);
    }
  };

  const findLenCode = (len: number): number => {
    if (len === 258) return 28;
    let lo = 0;
    let hi = 27;
    while (lo < hi) {
      const mid = (lo + hi + 1) >>> 1;
      if (DEFLATE_LEN_BASE[mid] <= len) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  };

  const findDistCode = (dist: number): number => {
    let lo = 0;
    let hi = 29;
    while (lo < hi) {
      const mid = (lo + hi + 1) >>> 1;
      if (DEFLATE_DIST_BASE[mid] <= dist) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  };

  // Single final Fixed-Huffman block (`BFINAL = 1`, `BTYPE = 01`)
  writeBitsLsb(1, 1);
  writeBitsLsb(1, 2);

  const n = src.length;
  const HASH_BITS = 15;
  const HASH_MASK = (1 << HASH_BITS) - 1;
  const head = new Int32Array(1 << HASH_BITS);
  head.fill(-1);
  const prev = new Int32Array(Math.min(n, 32768) || 1);
  prev.fill(-1);

  const hash3 = (p: number) =>
    (((src[p] << 10) ^ (src[p + 1] << 5) ^ src[p + 2]) * 0x9e37) & HASH_MASK;

  let pos = 0;
  while (pos < n) {
    let bestLen = 0;
    let bestDist = 0;
    if (pos + 3 <= n) {
      const h = hash3(pos);
      let cand = head[h];
      head[h] = pos;
      prev[pos & 32767] = cand;
      const minPos = Math.max(0, pos - 32768);
      const maxMatch = Math.min(258, n - pos);
      let chain = 0;
      while (cand >= minPos && chain < 48) {
        chain++;
        if (src[cand + bestLen] === src[pos + bestLen] && src[cand] === src[pos]) {
          let mLen = 0;
          while (mLen < maxMatch && src[cand + mLen] === src[pos + mLen]) {
            mLen++;
          }
          if (mLen >= 3 && mLen > bestLen && (mLen >= 4 || pos - cand <= 4096)) {
            bestLen = mLen;
            bestDist = pos - cand;
            if (bestLen === maxMatch) break;
          }
        }
        const nextCand = prev[cand & 32767];
        if (nextCand >= cand) break;
        cand = nextCand;
      }
    }

    if (bestLen >= 3) {
      const lIdx = findLenCode(bestLen);
      writeFixedSym(257 + lIdx);
      const lExtra = DEFLATE_LEN_EXTRA[lIdx];
      if (lExtra > 0) {
        writeBitsLsb(bestLen - DEFLATE_LEN_BASE[lIdx], lExtra);
      }
      const dIdx = findDistCode(bestDist);
      writeCodeMsb(dIdx, 5);
      const dExtra = DEFLATE_DIST_EXTRA[dIdx];
      if (dExtra > 0) {
        writeBitsLsb(bestDist - DEFLATE_DIST_BASE[dIdx], dExtra);
      }
      for (let step = 1; step < bestLen; step++) {
        const adv = pos + step;
        if (adv + 3 <= n) {
          const hAdv = hash3(adv);
          prev[adv & 32767] = head[hAdv];
          head[hAdv] = adv;
        }
      }
      pos += bestLen;
    } else {
      writeFixedSym(src[pos]);
      pos++;
    }
  }

  writeFixedSym(256);
  if (bitCount > 0) {
    out.push(bitBuf);
  }
  return Uint8Array.from(out);
}

/**
 * Packs text and binary files into a standard DEFLATE-compressed ZIP container (`.docx`),
 * automatically falling back to STORE (`method = 0`) for already-compressed media or tiny entries.
 */
function packStoreZip(files: IZipEntryInput[]): Uint8Array {
  const encoder = new TextEncoder();
  const entries = files.map((f) => {
    const nameBytes = encoder.encode(f.name);
    const dataBytes = typeof f.content === 'string' ? encoder.encode(f.content) : f.content;
    const isPrecompressedMedia = /\.(?:png|jpe?g|gif|webp)$/i.test(f.name);
    let payloadBytes = dataBytes;
    let method = 0;
    if (!isPrecompressedMedia && dataBytes.length >= 64) {
      const deflated = deflateRawSyncPure(dataBytes);
      if (deflated.length < dataBytes.length) {
        payloadBytes = deflated;
        method = 8;
      }
    }
    return {
      nameBytes,
      dataBytes,
      payloadBytes,
      method,
      crc: crc32(dataBytes),
      offset: 0,
    };
  });

  let localTotal = 0;
  for (const e of entries) {
    e.offset = localTotal;
    localTotal += 30 + e.nameBytes.length + e.payloadBytes.length;
  }

  let centralTotal = 0;
  for (const e of entries) {
    centralTotal += 46 + e.nameBytes.length;
  }

  const totalSize = localTotal + centralTotal + 22;
  const out = new Uint8Array(totalSize);
  const view = new DataView(out.buffer);
  let pos = 0;

  for (const e of entries) {
    view.setUint32(pos, 0x04034b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 0x0800, true);
    view.setUint16(pos + 8, e.method, true);
    view.setUint16(pos + 10, 0, true);
    view.setUint16(pos + 12, 0x5821, true);
    view.setUint32(pos + 14, e.crc, true);
    view.setUint32(pos + 18, e.payloadBytes.length, true);
    view.setUint32(pos + 22, e.dataBytes.length, true);
    view.setUint16(pos + 26, e.nameBytes.length, true);
    view.setUint16(pos + 28, 0, true);
    pos += 30;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
    out.set(e.payloadBytes, pos);
    pos += e.payloadBytes.length;
  }

  const centralDirOffset = pos;
  for (const e of entries) {
    view.setUint32(pos, 0x02014b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 20, true);
    view.setUint16(pos + 8, 0x0800, true);
    view.setUint16(pos + 10, e.method, true);
    view.setUint16(pos + 12, 0, true);
    view.setUint16(pos + 14, 0x5821, true);
    view.setUint32(pos + 16, e.crc, true);
    view.setUint32(pos + 20, e.payloadBytes.length, true);
    view.setUint32(pos + 24, e.dataBytes.length, true);
    view.setUint16(pos + 28, e.nameBytes.length, true);
    view.setUint16(pos + 30, 0, true);
    view.setUint16(pos + 32, 0, true);
    view.setUint16(pos + 34, 0, true);
    view.setUint16(pos + 36, 0, true);
    view.setUint32(pos + 38, 0, true);
    view.setUint32(pos + 42, e.offset, true);
    pos += 46;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
  }

  view.setUint32(pos, 0x06054b50, true);
  view.setUint16(pos + 4, 0, true);
  view.setUint16(pos + 6, 0, true);
  view.setUint16(pos + 8, entries.length, true);
  view.setUint16(pos + 10, entries.length, true);
  view.setUint32(pos + 12, centralTotal, true);
  view.setUint32(pos + 16, centralDirOffset, true);
  view.setUint16(pos + 20, 0, true);

  return out;
}

function findStyleAtBody(body: IDocumentBody, offset: number): ITextStyle | undefined {
  for (const run of body.textRuns ?? []) {
    if (offset >= run.st && offset < run.ed) {
      return run.ts;
    }
  }
  return undefined;
}

function normalizeHex6(raw?: string | null | void): string | null {
  if (!raw) return null;
  const cleaned = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(cleaned)) return cleaned.toUpperCase();
  if (/^[0-9a-fA-F]{3}$/.test(cleaned)) {
    return cleaned
      .split('')
      .map((c) => c + c)
      .join('')
      .toUpperCase();
  }
  return null;
}

function resolveOoxmlUnderlineVal(ul?: ITextStyle['ul']): string {
  const customStyle = (ul as Record<string, unknown> | undefined)?.style;
  if (customStyle === 'double') return 'double';
  if (customStyle === 'dashed' || customStyle === 'dash') return 'dash';
  if (customStyle === 'dotted') return 'dotted';
  if (customStyle === 'wave' || customStyle === 'wavy') return 'wave';
  const t = ul?.t;
  if (t === TextDecoration.DOUBLE) return 'double';
  if (t === TextDecoration.DASH) return 'dash';
  if (t === TextDecoration.DOTTED) return 'dotted';
  if (t === TextDecoration.WAVE) return 'wave';
  return 'single';
}

export function resolveUnderlineCssStyle(ul?: ITextStyle['ul']): {
  style: 'solid' | 'double' | 'dashed' | 'dotted' | 'wavy';
  color?: string;
} {
  const ooxml = resolveOoxmlUnderlineVal(ul);
  const style =
    ooxml === 'double'
      ? 'double'
      : ooxml === 'dash'
        ? 'dashed'
        : ooxml === 'dotted'
          ? 'dotted'
          : ooxml === 'wave'
            ? 'wavy'
            : 'solid';
  const color = ul?.c !== 0 && ul?.cl?.rgb ? ul.cl.rgb : undefined;
  return { style, ...(color ? { color } : {}) };
}

function dxaToPt(dxa: number): number {
  return Math.round((dxa / 20) * 100) / 100;
}

function toPoints(nu?: { v: number; u?: NumberUnitType } | null): number {
  if (!nu || typeof nu.v !== 'number' || !Number.isFinite(nu.v)) return 0;
  return nu.v;
}

const OOXML_REL_H_TO_CODE: Record<string, ObjectRelativeFromH> = {
  page: ObjectRelativeFromH.PAGE,
  column: ObjectRelativeFromH.COLUMN,
  character: ObjectRelativeFromH.CHARACTER,
  margin: ObjectRelativeFromH.MARGIN,
  insideMargin: ObjectRelativeFromH.INSIDE_MARGIN,
  outsideMargin: ObjectRelativeFromH.OUTSIDE_MARGIN,
  leftMargin: ObjectRelativeFromH.LEFT_MARGIN,
  rightMargin: ObjectRelativeFromH.RIGHT_MARGIN,
};

const CODE_TO_OOXML_REL_H: Record<number, string> = {
  [ObjectRelativeFromH.PAGE]: 'page',
  [ObjectRelativeFromH.COLUMN]: 'column',
  [ObjectRelativeFromH.CHARACTER]: 'character',
  [ObjectRelativeFromH.MARGIN]: 'margin',
  [ObjectRelativeFromH.INSIDE_MARGIN]: 'insideMargin',
  [ObjectRelativeFromH.OUTSIDE_MARGIN]: 'outsideMargin',
  [ObjectRelativeFromH.LEFT_MARGIN]: 'leftMargin',
  [ObjectRelativeFromH.RIGHT_MARGIN]: 'rightMargin',
};

const OOXML_REL_V_TO_CODE: Record<string, ObjectRelativeFromV> = {
  page: ObjectRelativeFromV.PAGE,
  paragraph: ObjectRelativeFromV.PARAGRAPH,
  line: ObjectRelativeFromV.LINE,
  margin: ObjectRelativeFromV.MARGIN,
  topMargin: ObjectRelativeFromV.TOP_MARGIN,
  bottomMargin: ObjectRelativeFromV.BOTTOM_MARGIN,
  insideMargin: ObjectRelativeFromV.INSIDE_MARGIN,
  outsideMargin: ObjectRelativeFromV.OUTSIDE_MARGIN,
};

const CODE_TO_OOXML_REL_V: Record<number, string> = {
  [ObjectRelativeFromV.PAGE]: 'page',
  [ObjectRelativeFromV.PARAGRAPH]: 'paragraph',
  [ObjectRelativeFromV.LINE]: 'line',
  [ObjectRelativeFromV.MARGIN]: 'margin',
  [ObjectRelativeFromV.TOP_MARGIN]: 'topMargin',
  [ObjectRelativeFromV.BOTTOM_MARGIN]: 'bottomMargin',
  [ObjectRelativeFromV.INSIDE_MARGIN]: 'insideMargin',
  [ObjectRelativeFromV.OUTSIDE_MARGIN]: 'outsideMargin',
};

const OOXML_ALIGN_H_TO_CODE: Record<string, AlignTypeH> = {
  center: AlignTypeH.CENTER,
  inside: AlignTypeH.INSIDE,
  left: AlignTypeH.LEFT,
  outside: AlignTypeH.OUTSIDE,
  right: AlignTypeH.RIGHT,
};

const CODE_TO_OOXML_ALIGN_H: Record<number, string> = {
  [AlignTypeH.CENTER]: 'center',
  [AlignTypeH.INSIDE]: 'inside',
  [AlignTypeH.LEFT]: 'left',
  [AlignTypeH.OUTSIDE]: 'outside',
  [AlignTypeH.RIGHT]: 'right',
};

const OOXML_ALIGN_V_TO_CODE: Record<string, AlignTypeV> = {
  bottom: AlignTypeV.BOTTOM,
  center: AlignTypeV.CENTER,
  inside: AlignTypeV.INSIDE,
  outside: AlignTypeV.OUTSIDE,
  top: AlignTypeV.TOP,
};

const CODE_TO_OOXML_ALIGN_V: Record<number, string> = {
  [AlignTypeV.BOTTOM]: 'bottom',
  [AlignTypeV.CENTER]: 'center',
  [AlignTypeV.INSIDE]: 'inside',
  [AlignTypeV.OUTSIDE]: 'outside',
  [AlignTypeV.TOP]: 'top',
};

const OOXML_WRAP_TEXT_TO_CODE: Record<string, WrapTextType> = {
  bothSides: WrapTextType.BOTH_SIDES,
  left: WrapTextType.LEFT,
  right: WrapTextType.RIGHT,
  largest: WrapTextType.LARGEST,
};

const CODE_TO_OOXML_WRAP_TEXT: Record<number, 'bothSides' | 'left' | 'right' | 'largest'> = {
  [WrapTextType.BOTH_SIDES]: 'bothSides',
  [WrapTextType.LEFT]: 'left',
  [WrapTextType.RIGHT]: 'right',
  [WrapTextType.LARGEST]: 'largest',
};

function buildRunPrXml(ts?: ITextStyle): string {
  if (!ts) return '';
  const rPrParts: string[] = [];
  const rFonts = (ts as Record<string, any>).yudaoRFonts as
    | { ascii?: string; hAnsi?: string; eastAsia?: string; cs?: string; hint?: string }
    | undefined;
  const ea = ts.eastAsiaFontFamily || rFonts?.eastAsia;
  const latin = rFonts
    ? ts.ff && ts.ff !== rFonts.eastAsia
      ? ts.ff
      : rFonts.ascii || rFonts.hAnsi
    : ts.ff;
  const cs = rFonts?.cs || (!rFonts ? latin || ea : undefined);
  const hint = ts.fontHint || rFonts?.hint;
  if (latin || ea || cs || hint) {
    const fontAttrs: string[] = [];
    if (latin) {
      fontAttrs.push(`w:ascii="${escapeXml(latin)}"`);
      const hAnsi = rFonts?.hAnsi && (!ts.ff || ts.ff === rFonts.ascii) ? rFonts.hAnsi : latin;
      fontAttrs.push(`w:hAnsi="${escapeXml(hAnsi)}"`);
    } else if (rFonts?.hAnsi) {
      fontAttrs.push(`w:hAnsi="${escapeXml(rFonts.hAnsi)}"`);
    }
    const effEa = ea || (!rFonts ? latin : undefined);
    if (effEa) {
      fontAttrs.push(`w:eastAsia="${escapeXml(effEa)}"`);
    }
    if (cs) {
      fontAttrs.push(`w:cs="${escapeXml(cs)}"`);
    }
    if (hint) {
      fontAttrs.push(`w:hint="${escapeXml(hint)}"`);
    }
    if (fontAttrs.length > 0) {
      rPrParts.push(`<w:rFonts ${fontAttrs.join(' ')}/>`);
    }
  }
  if (ts.bl === 1) rPrParts.push('<w:b/>');
  if (ts.it === 1) rPrParts.push('<w:i/>');
  if (ts.ul?.s === 1) {
    const uVal = resolveOoxmlUnderlineVal(ts.ul);
    const uColHex = ts.ul.c !== 0 ? normalizeHex6(ts.ul.cl?.rgb) : null;
    rPrParts.push(`<w:u w:val="${uVal}"${uColHex ? ` w:color="${uColHex}"` : ''}/>`);
  }
  if (ts.st?.s === 1) rPrParts.push('<w:strike/>');
  if (ts.va === 3) rPrParts.push('<w:vertAlign w:val="superscript"/>');
  else if (ts.va === 2) rPrParts.push('<w:vertAlign w:val="subscript"/>');
  if (ts.fs) {
    const halfPts = Math.round(ts.fs * 2);
    rPrParts.push(`<w:sz w:val="${halfPts}"/><w:szCs w:val="${halfPts}"/>`);
  }
  const colorHex = normalizeHex6(ts.cl?.rgb);
  if (colorHex) {
    rPrParts.push(`<w:color w:val="${colorHex}"/>`);
  }
  const bgHex = normalizeHex6(ts.bg?.rgb);
  if (bgHex) {
    rPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bgHex}"/>`);
  }
  return rPrParts.length ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';
}

function buildRunXmlWithBreaks(
  rawSlice: string,
  ts: ITextStyle | undefined,
  drawingXmlByOffset?: Map<number, string>,
  sliceStartOffset = 0
): string {
  const out: string[] = [];
  const rPr = buildRunPrXml(ts);
  let buf = '';

  const flushText = () => {
    if (!buf) return;
    out.push(`<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(buf)}</w:t></w:r>`);
    buf = '';
  };

  for (let i = 0; i < rawSlice.length; i++) {
    const ch = rawSlice[i];
    const absPos = sliceStartOffset + i;
    if (ch === DataStreamTreeTokenType.PAGE_BREAK) {
      flushText();
      out.push('<w:r><w:br w:type="page"/></w:r>');
    } else if (ch === DataStreamTreeTokenType.TAB) {
      flushText();
      out.push(`<w:r>${rPr}<w:tab/></w:r>`);
    } else if (ch === DataStreamTreeTokenType.CUSTOM_BLOCK) {
      flushText();
      const drawingXml = drawingXmlByOffset?.get(absPos);
      if (drawingXml) {
        out.push(drawingXml);
      }
    } else if (ch >= ' ' || ch === '\u00A0') {
      buf += ch;
    }
  }
  flushText();
  return out.join('');
}

function toOoxmlCropPct1000(val?: number): number {
  if (!val || !Number.isFinite(val)) return 0;
  if (Math.abs(val) <= 1) {
    return Math.max(0, Math.min(95000, Math.round(val * 100000)));
  }
  return Math.max(0, Math.min(95000, Math.round(val * 1000)));
}

function buildInlineImageDrawingXml(
  relId: string,
  docPrId: number,
  widthPt: number,
  heightPt: number,
  blockId?: string,
  transform?: IDocImageTransformSpec,
  drawingObj?: Record<string, any>
): string {
  const cx = Math.max(91440, Math.round(widthPt * 12700));
  const cy = Math.max(91440, Math.round(heightPt * 12700));
  const picName = escapeXml(blockId || `Picture_${docPrId}`);

  const crop = transform?.crop;
  const srcRectXml =
    crop && (crop.left || crop.top || crop.right || crop.bottom)
      ? `<a:srcRect l="${toOoxmlCropPct1000(crop.left)}" t="${toOoxmlCropPct1000(crop.top)}" r="${toOoxmlCropPct1000(crop.right)}" b="${toOoxmlCropPct1000(crop.bottom)}"/>`
      : '';
  const effRotDeg =
    typeof transform?.rotationDeg === 'number'
      ? transform.rotationDeg
      : typeof drawingObj?.docTransform?.angle === 'number'
        ? drawingObj.docTransform.angle
        : 0;
  const rotAttr = effRotDeg !== 0 ? ` rot="${Math.round(effRotDeg * 60000)}"` : '';

  const graphicXml = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${picName}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${relId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>${srcRectXml}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm${rotAttr}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;

  let layoutCode =
    typeof drawingObj?.layoutType === 'number'
      ? drawingObj.layoutType
      : PositionedObjectLayoutType.INLINE;
  if (transform?.wrapType) {
    if (transform.wrapType === 'inline') layoutCode = PositionedObjectLayoutType.INLINE;
    else if (transform.wrapType === 'square') layoutCode = PositionedObjectLayoutType.WRAP_SQUARE;
    else if (transform.wrapType === 'tight') layoutCode = PositionedObjectLayoutType.WRAP_TIGHT;
    else if (transform.wrapType === 'through') layoutCode = PositionedObjectLayoutType.WRAP_THROUGH;
    else if (transform.wrapType === 'polygon') layoutCode = PositionedObjectLayoutType.WRAP_POLYGON;
    else if (transform.wrapType === 'topAndBottom') layoutCode = PositionedObjectLayoutType.WRAP_TOP_AND_BOTTOM;
    else layoutCode = PositionedObjectLayoutType.WRAP_NONE;
  }

  const isInline = layoutCode === PositionedObjectLayoutType.INLINE;
  const distTEmu = Math.max(0, Math.round((transform?.distT ?? drawingObj?.distT ?? 0) * 12700));
  const distBEmu = Math.max(0, Math.round((transform?.distB ?? drawingObj?.distB ?? 0) * 12700));
  const distLEmu = Math.max(
    0,
    Math.round((transform?.distL ?? drawingObj?.distL ?? (isInline ? 0 : 9)) * 12700)
  );
  const distREmu = Math.max(
    0,
    Math.round((transform?.distR ?? drawingObj?.distR ?? (isInline ? 0 : 9)) * 12700)
  );

  if (isInline) {
    return `<w:r><w:drawing><wp:inline distT="${distTEmu}" distB="${distBEmu}" distL="${distLEmu}" distR="${distREmu}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${docPrId}" name="${picName}"/>${graphicXml}</wp:inline></w:drawing></w:r>`;
  }

  const behindDoc =
    transform?.behindDoc !== undefined
      ? transform.behindDoc
        ? '1'
        : '0'
      : transform?.wrapType === 'behindText'
        ? '1'
        : transform?.wrapType === 'inFrontOfText'
          ? '0'
          : drawingObj?.behindDoc === BooleanNumber.TRUE
            ? '1'
            : '0';
  const resolvedWrapText =
    transform?.wrapText ||
    (typeof drawingObj?.wrapText === 'number'
      ? CODE_TO_OOXML_WRAP_TEXT[drawingObj.wrapText]
      : typeof drawingObj?.wrapText === 'string'
        ? drawingObj.wrapText
        : undefined) ||
    'bothSides';
  const wrapTextAttr = escapeXml(resolvedWrapText);

  let wrapNodeXml = '<wp:wrapNone/>';
  if (layoutCode === PositionedObjectLayoutType.WRAP_SQUARE) {
    wrapNodeXml = `<wp:wrapSquare wrapText="${wrapTextAttr}"/>`;
  } else if (layoutCode === PositionedObjectLayoutType.WRAP_TOP_AND_BOTTOM) {
    wrapNodeXml = '<wp:wrapTopAndBottom/>';
  } else if (layoutCode === PositionedObjectLayoutType.WRAP_THROUGH) {
    wrapNodeXml = `<wp:wrapThrough wrapText="${wrapTextAttr}"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapThrough>`;
  } else if (
    layoutCode === PositionedObjectLayoutType.WRAP_TIGHT ||
    layoutCode === PositionedObjectLayoutType.WRAP_POLYGON
  ) {
    wrapNodeXml = `<wp:wrapTight wrapText="${wrapTextAttr}"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>`;
  }

  const modelPosH = drawingObj?.docTransform?.positionH;
  const modelPosV = drawingObj?.docTransform?.positionV;
  const relH = escapeXml(
    transform?.relativeFromH ||
      (typeof modelPosH?.relativeFrom === 'number'
        ? CODE_TO_OOXML_REL_H[modelPosH.relativeFrom]
        : undefined) ||
      'column'
  );
  const relV = escapeXml(
    transform?.relativeFromV ||
      (typeof modelPosV?.relativeFrom === 'number'
        ? CODE_TO_OOXML_REL_V[modelPosV.relativeFrom]
        : undefined) ||
      'paragraph'
  );
  const alignH =
    transform?.alignH ||
    (typeof modelPosH?.align === 'number' ? CODE_TO_OOXML_ALIGN_H[modelPosH.align] : undefined);
  const alignV =
    transform?.alignV ||
    (typeof modelPosV?.align === 'number' ? CODE_TO_OOXML_ALIGN_V[modelPosV.align] : undefined);

  const posHInnerXml =
    alignH && transform?.posOffsetH === undefined && modelPosH?.posOffset === undefined
      ? `<wp:align>${escapeXml(alignH)}</wp:align>`
      : `<wp:posOffset>${Math.round((transform?.posOffsetH ?? modelPosH?.posOffset ?? 0) * 12700)}</wp:posOffset>`;
  const posVInnerXml =
    alignV && transform?.posOffsetV === undefined && modelPosV?.posOffset === undefined
      ? `<wp:align>${escapeXml(alignV)}</wp:align>`
      : `<wp:posOffset>${Math.round((transform?.posOffsetV ?? modelPosV?.posOffset ?? 0) * 12700)}</wp:posOffset>`;

  const relHeight =
    typeof drawingObj?.relativeHeight === 'number' ? drawingObj.relativeHeight : 251658240;
  const layoutInCell =
    drawingObj?.layoutInCell !== undefined ? (drawingObj.layoutInCell ? '1' : '0') : '1';
  const allowOverlap =
    drawingObj?.allowOverlap !== undefined ? (drawingObj.allowOverlap ? '1' : '0') : '1';

  return `<w:r><w:drawing><wp:anchor distT="${distTEmu}" distB="${distBEmu}" distL="${distLEmu}" distR="${distREmu}" simplePos="0" relativeHeight="${relHeight}" behindDoc="${behindDoc}" locked="0" layoutInCell="${layoutInCell}" allowOverlap="${allowOverlap}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${relH}">${posHInnerXml}</wp:positionH><wp:positionV relativeFrom="${relV}">${posVInnerXml}</wp:positionV><wp:extent cx="${cx}" cy="${cy}"/>${wrapNodeXml}<wp:docPr id="${docPrId}" name="${picName}"/>${graphicXml}</wp:anchor></w:drawing></w:r>`;
}

function decodeDataUriImage(dataUri: string): { bytes: Uint8Array; ext: string; mime: string } | null {
  const utf8SvgMatch = dataUri.match(/^data:(image\/svg\+xml)(?:;charset=utf-8|;utf8)?,([\s\S]+)$/i);
  if (utf8SvgMatch && !dataUri.slice(0, 48).toLowerCase().includes(';base64,')) {
    try {
      const decodedSvg = decodeURIComponent(utf8SvgMatch[2]);
      return {
        bytes: new TextEncoder().encode(decodedSvg),
        ext: 'svg',
        mime: 'image/svg+xml',
      };
    } catch {
      return null;
    }
  }
  const m = dataUri.match(/^data:(image\/([a-zA-Z0-9+.-]+));base64,([\s\S]+)$/);
  if (!m) return null;
  const mime = m[1].toLowerCase();
  let ext = m[2].toLowerCase();
  if (ext === 'jpeg') ext = 'jpg';
  if (ext.includes('svg')) {
    ext = 'svg';
  }
  try {
    const bin = atob(m[3].replace(/\s+/g, ''));
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) {
      bytes[i] = bin.charCodeAt(i);
    }
    return { bytes, ext, mime: ext === 'svg' ? 'image/svg+xml' : mime };
  } catch {
    return null;
  }
}

function uint8ToBase64(bytes: Uint8Array): string {
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

interface IStoryExportContext {
  drawingXmlByOffset?: Map<number, string>;
  storyTableSource?: Record<string, ITable>;
  pendingRevisions?: Array<IDocTrackRevision & { ooxmlId: number }>;
  fnOoxmlIdMap?: Map<string, number>;
  enOoxmlIdMap?: Map<string, number>;
  referencedNoteIds?: Set<string>;
  codeBlocks?: Array<{ startIndex: number; endIndex: number; language: string }>;
  bookmarks?: Array<IDocBookmark & { ooxmlId: number }>;
  emittedBmStarts?: Set<number>;
  emittedBmEnds?: Set<number>;
  comments?: Array<IDocCommentThread & { ooxmlId: number }>;
  emittedCommentStarts?: Set<number>;
  emittedCommentEnds?: Set<number>;
  allocateHyperlinkRel?: (url: string) => string;
  callouts?: IDocCalloutBlock[];
  quotes?: IDocQuoteBlock[];
  listNumIdMap?: Map<string, number>;
  excludeRangeIds?: Set<string>;
  miniSheetsByTableId?: Map<string, IDocMiniSheet>;
}

function serializeSpanToRunsAndSdtXml(
  body: IDocumentBody,
  spanStart: number,
  spanEndExclusive: number,
  exportCtx?: IStoryExportContext
): string {
  const drawingXmlByOffset = exportCtx?.drawingXmlByOffset;
  const stream = body.dataStream || '';
  const sdtRanges = (body.customRanges ?? []).filter(
    (r) => r.rangeType === CustomRangeType.SDT && r.startIndex >= spanStart && r.endIndex < spanEndExclusive
  );
  const hyperlinkRanges = (body.customRanges ?? []).filter(
    (r) =>
      r.rangeType === CustomRangeType.HYPERLINK &&
      r.startIndex >= spanStart &&
      r.endIndex < spanEndExclusive &&
      !exportCtx?.excludeRangeIds?.has(r.rangeId)
  );
  const docFieldRanges = (body.customRanges ?? []).filter(
    (r) =>
      ((r.properties as any)?.yudaoBlockKind === 'docField' ||
        typeof (r.properties as any)?.fieldInstr === 'string') &&
      (r.properties as any)?.yudaoBlockKind !== 'indexEntry' &&
      (r.properties as any)?.yudaoBlockKind !== 'termIndex' &&
      (r.properties as any)?.yudaoBlockKind !== 'taEntry' &&
      (r.properties as any)?.yudaoBlockKind !== 'tableOfAuthorities' &&
      (r.properties as any)?.fieldType !== 'TA' &&
      (r.properties as any)?.fieldType !== 'TOA' &&
      !/^TA\b/i.test(String((r.properties as any)?.fieldInstr ?? (r.properties as any)?.instruction ?? '').trim()) &&
      !/^TOA\b/i.test(String((r.properties as any)?.fieldInstr ?? (r.properties as any)?.instruction ?? '').trim()) &&
      r.startIndex >= spanStart &&
      r.endIndex < spanEndExclusive
  );
  const indexEntryRanges = (body.customRanges ?? []).filter(
    (r) =>
      (r.properties as any)?.yudaoBlockKind === 'indexEntry' &&
      r.startIndex >= spanStart &&
      r.endIndex < spanEndExclusive
  );
  const taEntryRanges = (body.customRanges ?? []).filter((r) => {
    const props = (r.properties ?? {}) as Record<string, any>;
    const instr = String(props.fieldInstr ?? props.instruction ?? props.field?.instrText ?? '').trim();
    return (
      (props.yudaoBlockKind === 'taEntry' || props.fieldType === 'TA' || /^TA\b/i.test(instr)) &&
      r.startIndex >= spanStart &&
      r.endIndex < spanEndExclusive
    );
  });
  const inlineFmlRangesInSpan = (body.customRanges ?? []).filter(
    (r) =>
      (r.properties as any)?.yudaoBlockKind === 'inlineFormula' &&
      r.startIndex >= spanStart &&
      r.endIndex < spanEndExclusive
  );
  const noteRanges = (body.customRanges ?? []).filter(
    (r) =>
      (r.rangeType === CustomRangeType.FOOTNOTE || r.rangeType === CustomRangeType.ENDNOTE) &&
      r.startIndex >= spanStart &&
      r.endIndex < spanEndExclusive
  );
  const pendingRevs = (exportCtx?.pendingRevisions ?? []).filter(
    (r) => r.endIndex > spanStart && r.startIndex < spanEndExclusive
  );
  const bookmarks = exportCtx?.bookmarks ?? [];
  const comments = exportCtx?.comments ?? [];

  const innerXml: string[] = [];
  let cursor = spanStart;

  const flushMarkersAt = (pos: number) => {
    for (const bm of bookmarks) {
      if (bm.startOffset === pos && !exportCtx?.emittedBmStarts?.has(bm.ooxmlId)) {
        exportCtx?.emittedBmStarts?.add(bm.ooxmlId);
        innerXml.push(`<w:bookmarkStart w:id="${bm.ooxmlId}" w:name="${escapeXml(bm.name)}"/>`);
      }
      if (
        bm.endOffset === pos &&
        exportCtx?.emittedBmStarts?.has(bm.ooxmlId) &&
        !exportCtx?.emittedBmEnds?.has(bm.ooxmlId)
      ) {
        exportCtx?.emittedBmEnds?.add(bm.ooxmlId);
        innerXml.push(`<w:bookmarkEnd w:id="${bm.ooxmlId}"/>`);
      }
    }
    for (const cmt of comments) {
      if (cmt.startIndex === pos && !exportCtx?.emittedCommentStarts?.has(cmt.ooxmlId)) {
        exportCtx?.emittedCommentStarts?.add(cmt.ooxmlId);
        innerXml.push(`<w:commentRangeStart w:id="${cmt.ooxmlId}"/>`);
      }
      if (
        cmt.endIndex + 1 === pos &&
        exportCtx?.emittedCommentStarts?.has(cmt.ooxmlId) &&
        !exportCtx?.emittedCommentEnds?.has(cmt.ooxmlId)
      ) {
        exportCtx?.emittedCommentEnds?.add(cmt.ooxmlId);
        innerXml.push(
          `<w:commentRangeEnd w:id="${cmt.ooxmlId}"/><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:commentReference w:id="${cmt.ooxmlId}"/></w:r>`
        );
      }
    }
  };

  while (cursor < spanEndExclusive) {
    flushMarkersAt(cursor);

    const hyperlinkAtCursor = hyperlinkRanges.find((r) => r.startIndex === cursor);
    if (hyperlinkAtCursor) {
      const hlProps = (hyperlinkAtCursor.properties ?? {}) as Record<string, unknown>;
      const safeUrl = sanitizeDocHyperlinkUrl(String(hlProps.url ?? ''));
      const tooltip = hlProps.tooltip ? String(hlProps.tooltip) : '';
      const tooltipAttr = tooltip ? ` w:tooltip="${escapeXml(tooltip)}"` : '';
      const nextExclude = new Set(exportCtx?.excludeRangeIds ?? []);
      nextExclude.add(hyperlinkAtCursor.rangeId);
      const innerLinkXml = serializeSpanToRunsAndSdtXml(
        body,
        hyperlinkAtCursor.startIndex,
        hyperlinkAtCursor.endIndex + 1,
        { ...(exportCtx ?? {}), excludeRangeIds: nextExclude }
      );
      if (safeUrl.startsWith('#') && safeUrl.length > 1) {
        innerXml.push(
          `<w:hyperlink w:anchor="${escapeXml(safeUrl.slice(1))}"${tooltipAttr}>${innerLinkXml}</w:hyperlink>`
        );
      } else if (safeUrl) {
        const rId = exportCtx?.allocateHyperlinkRel?.(safeUrl);
        if (rId) {
          innerXml.push(
            `<w:hyperlink r:id="${rId}"${tooltipAttr}>${innerLinkXml}</w:hyperlink>`
          );
        } else {
          innerXml.push(innerLinkXml);
        }
      } else {
        innerXml.push(innerLinkXml);
      }
      cursor = hyperlinkAtCursor.endIndex + 1;
      continue;
    }
    const noteAtCursor = noteRanges.find((r) => r.startIndex === cursor);
    if (noteAtCursor) {
      const noteId = String(noteAtCursor.properties?.noteId || '');
      if (noteId) {
        exportCtx?.referencedNoteIds?.add(noteId);
      }
      if (noteAtCursor.rangeType === CustomRangeType.ENDNOTE) {
        const wId = exportCtx?.enOoxmlIdMap?.get(noteId) ?? 1;
        innerXml.push(
          `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="${wId}"/></w:r>`
        );
      } else {
        const wId = exportCtx?.fnOoxmlIdMap?.get(noteId) ?? 1;
        innerXml.push(
          `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${wId}"/></w:r>`
        );
      }
      cursor = noteAtCursor.endIndex + 1;
      continue;
    }

    const xeAtCursor = indexEntryRanges.find((r) => r.startIndex === cursor);
    if (xeAtCursor) {
      const xeProps = (xeAtCursor.properties ?? {}) as Record<string, any>;
      const xeInstr = String(
        xeProps.fieldInstr || xeProps.indexEntry?.instrText || 'XE ""'
      ).trim();
      innerXml.push(
        `<w:r><w:rPr><w:vanish/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>` +
          `<w:r><w:rPr><w:vanish/></w:rPr><w:instrText xml:space="preserve"> ${escapeXml(xeInstr)} </w:instrText></w:r>` +
          `<w:r><w:rPr><w:vanish/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>`
      );
      cursor = xeAtCursor.endIndex + 1;
      continue;
    }

    const taAtCursor = taEntryRanges.find((r) => r.startIndex === cursor);
    if (taAtCursor) {
      const taProps = (taAtCursor.properties ?? {}) as Record<string, any>;
      const rawInstr = String(
        taProps.fieldInstr ||
          taProps.instruction ||
          taProps.authorityCitation?.instrText ||
          taProps.field?.instrText ||
          ''
      ).trim();
      const taInstr = /^TA\b/i.test(rawInstr)
        ? rawInstr
        : rawInstr
          ? `TA ${rawInstr}`
          : buildTaFieldInstrText({
              shortCitation: String(taProps.shortCitation || taProps.authorityCitation?.shortCitation || ''),
              longCitation: String(taProps.longCitation || taProps.authorityCitation?.longCitation || ''),
              category: String(taProps.category || taProps.authorityCitation?.category || 'cases'),
              passim: Boolean(taProps.passim || taProps.authorityCitation?.passim),
            });
      innerXml.push(
        `<w:r><w:rPr><w:vanish/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>` +
          `<w:r><w:rPr><w:vanish/></w:rPr><w:instrText xml:space="preserve"> ${escapeXml(taInstr)} </w:instrText></w:r>` +
          `<w:r><w:rPr><w:vanish/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>`
      );
      cursor = taAtCursor.endIndex + 1;
      continue;
    }

    const inlineFmlAtCursor = inlineFmlRangesInSpan.find((r) => r.startIndex === cursor);
    if (inlineFmlAtCursor) {
      const fmlSpec = ((inlineFmlAtCursor.properties as any)?.spec ?? {}) as Partial<IDocInlineFormula>;
      const fmlInstr = String(fmlSpec.formula || '=0').trim();
      const fmlValText = stream
        .slice(inlineFmlAtCursor.startIndex, inlineFmlAtCursor.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      const fmlStyle = findStyleAtBody(body, inlineFmlAtCursor.startIndex);
      innerXml.push(
        `<w:fldSimple w:instr=" ${escapeXml(fmlInstr)} ">${buildRunXmlWithBreaks(fmlValText, fmlStyle)}</w:fldSimple>`
      );
      cursor = inlineFmlAtCursor.endIndex + 1;
      continue;
    }

    const fieldAtCursor = docFieldRanges.find((r) => r.startIndex === cursor);
    if (fieldAtCursor) {
      const fProps = (fieldAtCursor.properties ?? {}) as Record<string, any>;
      const fldObj = fProps.field;
      const instrText = String(
        fProps.fieldInstr || fldObj?.instrText || fldObj?.fieldType || 'PAGE'
      ).trim();
      const fldValText = stream
        .slice(fieldAtCursor.startIndex, fieldAtCursor.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      const fldStyle = findStyleAtBody(body, fieldAtCursor.startIndex);
      if (fldObj?.sourceKind === 'complex' || fProps.fieldSimple === false) {
        const rPr = buildRunPrXml(fldStyle);
        const valRuns = buildRunXmlWithBreaks(fldValText, fldStyle);
        innerXml.push(
          `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>` +
            `<w:r>${rPr}<w:instrText xml:space="preserve"> ${escapeXml(instrText)} </w:instrText></w:r>` +
            `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>` +
            (valRuns || `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(fldValText)}</w:t></w:r>`) +
            `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`
        );
      } else {
        innerXml.push(
          `<w:fldSimple w:instr=" ${escapeXml(instrText)} ">${buildRunXmlWithBreaks(fldValText, fldStyle)}</w:fldSimple>`
        );
      }
      cursor = fieldAtCursor.endIndex + 1;
      continue;
    }

    const sdtAtCursor = sdtRanges.find(
      (r) =>
        r.startIndex === cursor &&
        !exportCtx?.excludeRangeIds?.has(r.rangeId)
    );
    if (sdtAtCursor) {
      const resolved = parseSdtRangeToResolved(body, sdtAtCursor);
      const sdtSliceRaw = stream.slice(sdtAtCursor.startIndex, sdtAtCursor.endIndex + 1);
      const rawTs = findStyleAtBody(body, sdtAtCursor.startIndex);
      let sdtRunStyle: ITextStyle | undefined = rawTs;
      if (resolved && !resolved.matchedHighlight && !resolved.invalidHighlight) {
        if (resolved.visualChrome === 'underline') {
          sdtRunStyle = {
            ...(rawTs ?? {}),
            bg: undefined,
            ul: rawTs?.ul?.s ? rawTs.ul : { s: 1 },
          };
        } else if (
          resolved.visualChrome === 'brackets' ||
          resolved.visualChrome === 'clean' ||
          (!resolved.showingPlaceholder && resolved.visualChrome !== 'highlight')
        ) {
          const rawBgLower = rawTs?.bg?.rgb?.trim().toLowerCase();
          const isEditorChromeBg = rawBgLower === '#f3f5ff' || rawBgLower === '#eeeff1';
          sdtRunStyle = {
            ...(rawTs ?? {}),
            bg:
              resolved.visualChrome === 'brackets' || resolved.visualChrome === 'clean' || isEditorChromeBg
                ? undefined
                : rawTs?.bg,
            ul: resolved.visualChrome === 'clean' ? undefined : rawTs?.ul,
          };
        }
      }
      const sdtRPrXml = buildRunPrXml(sdtRunStyle);
      const lockXml =
        resolved && resolved.lock !== 'unlocked'
          ? `<w:lock w:val="${escapeXml(resolved.lock)}"/>`
          : '';
      const bindingXml = resolved?.bindingPath
        ? `<w:dataBinding w:xpath="${escapeXml(resolved.bindingPath)}" w:storeItemID="yudao-dataset-store"/>`
        : '';
      let kindExtraXml = '';
      if (resolved?.kind === 'date') {
        kindExtraXml = `<w:date${resolved.value ? ` w:fullDate="${escapeXml(String(resolved.value))}"` : ''}><w:dateFormat w:val="${escapeXml(resolved.dateFormat || 'YYYY-MM-DD')}"/></w:date>`;
      } else if (resolved?.kind === 'picture' || resolved?.kind === 'signature') {
        kindExtraXml = '<w:picture/>';
      } else if (resolved?.kind === 'group') {
        kindExtraXml = '<w:group/>';
      } else if (
        resolved?.kind === 'dropDownList' ||
        resolved?.kind === 'comboBox' ||
        resolved?.kind === 'cascader'
      ) {
        const effectiveListItems =
          resolved.kind === 'cascader'
            ? flattenCascaderLeafItems(
                resolved.cascaderOptions,
                resolved.cascaderSeparator ?? ' / '
              )
            : (resolved.listItems ?? []);
        const itemsXml = effectiveListItems
          .map(
            (it) =>
              `<w:listItem w:displayText="${escapeXml(it.displayText || it.value)}" w:value="${escapeXml(it.value)}"/>`
          )
          .join('');
        kindExtraXml = `<w:dropDownList>${itemsXml}</w:dropDownList>`;
      } else if (resolved?.kind === 'repeatingSection') {
        kindExtraXml = `<w15:repeatingSection><w15:sectionTitle w:val="${escapeXml(resolved.alias || '重复节')}"/></w15:repeatingSection>`;
      }

      let sdtContentXml: string;
      if (resolved?.kind === 'group') {
        const nextExclude = new Set(exportCtx?.excludeRangeIds ?? []);
        nextExclude.add(sdtAtCursor.rangeId);
        sdtContentXml = serializeSpanToRunsAndSdtXml(
          body,
          sdtAtCursor.startIndex,
          sdtAtCursor.endIndex + 1,
          { ...(exportCtx ?? {}), excludeRangeIds: nextExclude }
        );
      } else if (resolved?.kind === 'richText') {
        const nextExclude = new Set(exportCtx?.excludeRangeIds ?? []);
        nextExclude.add(sdtAtCursor.rangeId);
        sdtContentXml = serializeSpanToRunsAndSdtXml(
          body,
          sdtAtCursor.startIndex,
          sdtAtCursor.endIndex + 1,
          { ...(exportCtx ?? {}), excludeRangeIds: nextExclude }
        );
      } else {
        sdtContentXml = buildRunXmlWithBreaks(
          sdtSliceRaw,
          sdtRunStyle,
          drawingXmlByOffset,
          sdtAtCursor.startIndex
        );
      }

      innerXml.push(
        `<w:sdt><w:sdtPr>${sdtRPrXml}<w:alias w:val="${escapeXml(resolved?.alias || '控件')}"/><w:tag w:val="${escapeXml(resolved?.tag || sdtAtCursor.rangeId)}"/>${lockXml}${bindingXml}${kindExtraXml}</w:sdtPr><w:sdtContent>${sdtContentXml}</w:sdtContent></w:sdt>`
      );
      cursor = sdtAtCursor.endIndex + 1;
      continue;
    }

    const revAtCursor = pendingRevs.find((r) => r.startIndex <= cursor && r.endIndex > cursor);
    if (revAtCursor) {
      const revEnd = Math.min(revAtCursor.endIndex, spanEndExclusive);
      const revSlice = stream.slice(cursor, revEnd).replace(/[\r\n\u0000-\u001F]/g, '');
      const wAuthor = escapeXml(revAtCursor.author || '法务审阅');
      const wDate = escapeXml(revAtCursor.createdAt || new Date().toISOString());
      if (revSlice) {
        if (revAtCursor.type === 'delete') {
          innerXml.push(
            `<w:del w:id="${revAtCursor.ooxmlId}" w:author="${wAuthor}" w:date="${wDate}"><w:r><w:delText xml:space="preserve">${escapeXml(revSlice)}</w:delText></w:r></w:del>`
          );
        } else {
          innerXml.push(
            `<w:ins w:id="${revAtCursor.ooxmlId}" w:author="${wAuthor}" w:date="${wDate}"><w:r><w:t xml:space="preserve">${escapeXml(revSlice)}</w:t></w:r></w:ins>`
          );
        }
      }
      cursor = revEnd;
      continue;
    }

    const nextSdtStart =
      sdtRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextFieldStart =
      docFieldRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextIndexEntryStart =
      indexEntryRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextTaEntryStart =
      taEntryRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextInlineFmlStart =
      inlineFmlRangesInSpan
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextNoteStart =
      noteRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextRevStart =
      pendingRevs
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextHyperlinkStart =
      hyperlinkRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextBmBoundary =
      bookmarks
        .flatMap((b) => [b.startOffset, b.endOffset])
        .filter((pos) => pos > cursor && pos < spanEndExclusive)
        .sort((a, b) => a - b)[0] ?? spanEndExclusive;
    const nextCommentBoundary =
      comments
        .flatMap((c) => [c.startIndex, c.endIndex + 1])
        .filter((pos) => pos > cursor && pos < spanEndExclusive)
        .sort((a, b) => a - b)[0] ?? spanEndExclusive;

    const limit = Math.min(
      spanEndExclusive,
      nextSdtStart,
      nextHyperlinkStart,
      nextFieldStart,
      nextIndexEntryStart,
      nextTaEntryStart,
      nextInlineFmlStart,
      nextNoteStart,
      nextRevStart,
      nextBmBoundary,
      nextCommentBoundary
    );
    const baseStyle = findStyleAtBody(body, cursor);
    let endRun = cursor + 1;
    while (endRun < limit && findStyleAtBody(body, endRun) === baseStyle) {
      endRun++;
    }
    const rawSlice = stream.slice(cursor, endRun);
    const runXml = buildRunXmlWithBreaks(rawSlice, baseStyle, drawingXmlByOffset, cursor);
    if (runXml) innerXml.push(runXml);
    cursor = endRun;
  }

  flushMarkersAt(spanEndExclusive);

  return innerXml.join('');
}

interface IOoxmlMarginTwips {
  top?: number;
  left?: number;
  bottom?: number;
  right?: number;
}

function readMarginSideTwips(rawSide: unknown): number | undefined {
  if (rawSide === null || rawSide === undefined) return undefined;
  if (typeof rawSide === 'number') {
    return Number.isFinite(rawSide) ? Math.max(0, Math.round(rawSide * 20)) : undefined;
  }
  if (typeof rawSide === 'object') {
    const val = (rawSide as { v?: unknown }).v;
    if (typeof val === 'number' && Number.isFinite(val)) {
      return Math.max(0, Math.round(val * 20));
    }
  }
  return undefined;
}

function extractCellMarginTwips(rawMargin: unknown): IOoxmlMarginTwips | null {
  if (!rawMargin || typeof rawMargin !== 'object') return null;
  const m = rawMargin as Record<string, unknown>;
  const top = readMarginSideTwips(m.top);
  const left = readMarginSideTwips(m.start !== undefined ? m.start : m.left);
  const bottom = readMarginSideTwips(m.bottom);
  const right = readMarginSideTwips(m.end !== undefined ? m.end : m.right);
  if (top === undefined && left === undefined && bottom === undefined && right === undefined) {
    return null;
  }
  return { top, left, bottom, right };
}

function marginTwipsEqual(a: IOoxmlMarginTwips, b: IOoxmlMarginTwips): boolean {
  return (
    a.top === b.top &&
    a.left === b.left &&
    a.bottom === b.bottom &&
    a.right === b.right
  );
}

/**
 * Serializes `<w:tblCellMar>` or `<w:tcMar>` in ECMA-376 `CT_TblCellMar` / `CT_TcMar` order
 * (`w:top`, `w:left`, `w:bottom`, `w:right`), explicitly writing `w:w="0"` when a side is `0`.
 */
function buildOoxmlMarginXml(tag: 'tblCellMar' | 'tcMar', twips: IOoxmlMarginTwips | null): string {
  if (!twips) return '';
  const parts: string[] = [];
  if (twips.top !== undefined) {
    parts.push(`<w:top w:w="${twips.top}" w:type="dxa"/>`);
  }
  if (twips.left !== undefined) {
    parts.push(`<w:left w:w="${twips.left}" w:type="dxa"/>`);
  }
  if (twips.bottom !== undefined) {
    parts.push(`<w:bottom w:w="${twips.bottom}" w:type="dxa"/>`);
  }
  if (twips.right !== undefined) {
    parts.push(`<w:right w:w="${twips.right}" w:type="dxa"/>`);
  }
  return parts.length > 0 ? `<w:${tag}>${parts.join('')}</w:${tag}>` : '';
}

function serializeCoreTableBorderTag(
  tag: 'top' | 'left' | 'bottom' | 'right' | 'insideH' | 'insideV',
  edge: ITableCellBorder | undefined,
  fallbackVal = 'single',
  fallbackColor = 'CBD5E1',
  fallbackSz = 4
): string {
  if (!edge) {
    return `<w:${tag} w:val="${fallbackVal}" w:sz="${fallbackSz}" w:space="0" w:color="${fallbackColor}"/>`;
  }
  const widthPt = typeof edge.width?.v === 'number' ? edge.width.v : 0.5;
  if (widthPt <= 0 || edge.dashStyle === DashStyleType.DASH_STYLE_UNSPECIFIED && widthPt === 0) {
    return `<w:${tag} w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
  }
  const wVal =
    edge.dashStyle === DashStyleType.DOT
      ? 'dotted'
      : edge.dashStyle === DashStyleType.DASH
        ? 'dashed'
        : fallbackVal;
  const wSz = Math.max(2, Math.round(widthPt * 8));
  const wCol = normalizeHex6(edge.color?.rgb) || fallbackColor;
  return `<w:${tag} w:val="${wVal}" w:sz="${wSz}" w:space="0" w:color="${wCol}"/>`;
}

function buildTableBordersOoxml(
  preset?: DocTableBorderPreset,
  borderDefaults?: ITableBorderDefaults
): string {
  if ((!preset || preset === 'all') && borderDefaults) {
    return `<w:tblBorders>${[
      serializeCoreTableBorderTag('top', borderDefaults.top),
      serializeCoreTableBorderTag('left', borderDefaults.left),
      serializeCoreTableBorderTag('bottom', borderDefaults.bottom),
      serializeCoreTableBorderTag('right', borderDefaults.right),
      serializeCoreTableBorderTag('insideH', borderDefaults.insideHorizontal),
      serializeCoreTableBorderTag('insideV', borderDefaults.insideVertical),
    ].join('')}</w:tblBorders>`;
  }
  const solid = '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>';
  if (!preset || preset === 'all') {
    return `<w:tblBorders>${solid}<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/></w:tblBorders>`;
  }
  if (preset === 'empty') {
    return '<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>';
  }
  if (preset === 'external') {
    return `<w:tblBorders>${solid}<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>`;
  }
  if (preset === 'internal') {
    return '<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/></w:tblBorders>';
  }
  return '<w:tblBorders><w:top w:val="dashed" w:sz="4" w:space="0" w:color="CBD5E1"/><w:left w:val="dashed" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="dashed" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="dashed" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideH w:val="dashed" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideV w:val="dashed" w:sz="4" w:space="0" w:color="CBD5E1"/></w:tblBorders>';
}

function buildOoxmlChartSpaceXml(chart: IDocEmbeddedChart): string {
  const categories = chart.categories?.length ? chart.categories : ['类别 1'];
  const seriesList = chart.series?.length
    ? chart.series
    : [{ name: '数据系列', values: categories.map(() => 0) }];
  const chartType: DocEmbeddedChartType = chart.chartType || 'column';

  const catPtXml = categories
    .map((cat, idx) => `<c:pt idx="${idx}"><c:v>${escapeXml(String(cat ?? ''))}</c:v></c:pt>`)
    .join('');
  const catCacheXml = `<c:strLit><c:ptCount val="${categories.length}"/>${catPtXml}</c:strLit>`;

  const buildSeriesXml = (isScatter: boolean) =>
    seriesList
      .map((s, sIdx) => {
        const vals = categories.map((_, cIdx) => {
          const n = Number(s.values?.[cIdx] ?? 0);
          return Number.isFinite(n) ? n : 0;
        });
        const valPtXml = vals
          .map((v, idx) => `<c:pt idx="${idx}"><c:v>${v}</c:v></c:pt>`)
          .join('');
        const numCacheXml = `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${valPtXml}</c:numLit>`;
        const colorHex = normalizeHex6(
          s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length]
        );
        const spPrXml = colorHex
          ? `<c:spPr><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill></a:ln></c:spPr>`
          : '';
        if (isScatter) {
          return `<c:ser><c:idx val="${sIdx}"/><c:order val="${sIdx}"/><c:tx><c:v>${escapeXml(s.name || `系列 ${sIdx + 1}`)}</c:v></c:tx>${spPrXml}<c:xVal>${catCacheXml}</c:xVal><c:yVal>${numCacheXml}</c:yVal><c:smooth val="0"/></c:ser>`;
        }
        return `<c:ser><c:idx val="${sIdx}"/><c:order val="${sIdx}"/><c:tx><c:v>${escapeXml(s.name || `系列 ${sIdx + 1}`)}</c:v></c:tx>${spPrXml}<c:cat>${catCacheXml}</c:cat><c:val>${numCacheXml}</c:val></c:ser>`;
      })
      .join('');

  const axesXml =
    '<c:catAx><c:axId val="101"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="102"/><c:crosses val="autoZero"/></c:catAx>' +
    '<c:valAx><c:axId val="102"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="101"/><c:crosses val="autoZero"/></c:valAx>';

  let plotInnerXml = '';
  if (chartType === 'pie') {
    plotInnerXml = `<c:pieChart><c:varyColors val="1"/>${buildSeriesXml(false)}</c:pieChart>`;
  } else if (chartType === 'doughnut') {
    plotInnerXml = `<c:doughnutChart><c:varyColors val="1"/>${buildSeriesXml(false)}<c:holeSize val="55"/></c:doughnutChart>`;
  } else if (chartType === 'line') {
    plotInnerXml = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${buildSeriesXml(false)}<c:axId val="101"/><c:axId val="102"/></c:lineChart>${axesXml}`;
  } else if (chartType === 'area') {
    plotInnerXml = `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${buildSeriesXml(false)}<c:axId val="101"/><c:axId val="102"/></c:areaChart>${axesXml}`;
  } else if (chartType === 'scatter') {
    plotInnerXml = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${buildSeriesXml(true)}<c:axId val="101"/><c:axId val="102"/></c:scatterChart>${axesXml}`;
  } else if (chartType === 'radar') {
    plotInnerXml = `<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>${buildSeriesXml(false)}<c:axId val="101"/><c:axId val="102"/></c:radarChart>${axesXml}`;
  } else {
    const barDir = chartType === 'horizontalBar' ? 'bar' : 'col';
    plotInnerXml = `<c:barChart><c:barDir val="${barDir}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${buildSeriesXml(false)}<c:axId val="101"/><c:axId val="102"/></c:barChart>${axesXml}`;
  }

  const titleXml = chart.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeXml(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : '<c:autoTitleDeleted val="1"/>';

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<!-- yudao-chart-type:${escapeXml(chartType)} -->\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart>${titleXml}<c:plotArea><c:layout/>${plotInnerXml}</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}

function buildInlineOoxmlChartDrawingXml(
  rIdChart: string,
  docPrId: number,
  widthPt: number,
  heightPt: number,
  chartId: string,
  chartTitle?: string
): string {
  const cx = Math.max(12700, Math.round(widthPt * 12700));
  const cy = Math.max(12700, Math.round(heightPt * 12700));
  return `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${docPrId}" name="${escapeXml(chartId)}" descr="${escapeXml(chartTitle || chartId)}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rIdChart}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

function parseOoxmlChartSpaceXml(
  chartXml: string,
  fallbackId: string,
  widthPt: number,
  heightPt: number
): IDocEmbeddedChart & { id: string } {
  const commentTypeMatch = chartXml.match(/<!--\s*yudao-chart-type:([a-zA-Z0-9_-]+)\s*-->/);
  let chartType: DocEmbeddedChartType = 'column';
  if (commentTypeMatch) {
    chartType = commentTypeMatch[1] as DocEmbeddedChartType;
  } else if (/<c:doughnutChart[\s>]/.test(chartXml)) {
    chartType = 'doughnut';
  } else if (/<c:pieChart[\s>]/.test(chartXml)) {
    chartType = 'pie';
  } else if (/<c:lineChart[\s>]/.test(chartXml)) {
    chartType = 'line';
  } else if (/<c:areaChart[\s>]/.test(chartXml)) {
    chartType = 'area';
  } else if (/<c:scatterChart[\s>]/.test(chartXml)) {
    chartType = 'scatter';
  } else if (/<c:radarChart[\s>]/.test(chartXml)) {
    chartType = 'radar';
  } else if (/<c:barChart[\s>]/.test(chartXml)) {
    const barDir = chartXml.match(/<c:barDir\b[^>]*val="([^"]+)"/)?.[1];
    chartType = barDir === 'bar' ? 'bar' : 'column';
  }

  let title = '';
  const titleBlock = chartXml.match(/<c:title[\s>]([\s\S]*?)<\/c:title>/)?.[1] || '';
  if (titleBlock) {
    const aTexts = Array.from(titleBlock.matchAll(/<a:t(?=[\s>])[^>]*>([\s\S]*?)<\/a:t>/g)).map((m) =>
      unescapeXml(m[1])
    );
    if (aTexts.length > 0) {
      title = aTexts.join('').trim();
    } else {
      const cVal = titleBlock.match(/<c:v>([\s\S]*?)<\/c:v>/)?.[1];
      if (cVal) title = unescapeXml(cVal).trim();
    }
  }

  const extractPts = (blockXml: string): string[] => {
    const pts: Array<{ idx: number; val: string }> = [];
    for (const pm of blockXml.matchAll(/<c:pt\b[^>]*idx="(\d+)"[^>]*>\s*<c:v>([\s\S]*?)<\/c:v>\s*<\/c:pt>/g)) {
      pts.push({ idx: Number(pm[1]), val: unescapeXml(pm[2]) });
    }
    if (pts.length === 0) {
      let seq = 0;
      for (const vm of blockXml.matchAll(/<c:v>([\s\S]*?)<\/c:v>/g)) {
        pts.push({ idx: seq++, val: unescapeXml(vm[1]) });
      }
    }
    pts.sort((a, b) => a.idx - b.idx);
    return pts.map((p) => p.val);
  };

  let categories: string[] = [];
  const series: IDocEmbeddedChart['series'] = [];

  for (const serMatch of chartXml.matchAll(/<c:ser[\s>]([\s\S]*?)<\/c:ser>/g)) {
    const serXml = serMatch[1] || '';
    const txBlock = serXml.match(/<c:tx[\s>]([\s\S]*?)<\/c:tx>/)?.[1] || '';
    const txPts = extractPts(txBlock);
    const serName = txPts[0] || `系列 ${series.length + 1}`;

    const catBlock =
      serXml.match(/<c:cat[\s>]([\s\S]*?)<\/c:cat>/)?.[1] ||
      serXml.match(/<c:xVal[\s>]([\s\S]*?)<\/c:xVal>/)?.[1] ||
      '';
    const catVals = extractPts(catBlock);
    if (categories.length === 0 && catVals.length > 0) {
      categories = catVals;
    }

    const valBlock =
      serXml.match(/<c:val[\s>]([\s\S]*?)<\/c:val>/)?.[1] ||
      serXml.match(/<c:yVal[\s>]([\s\S]*?)<\/c:yVal>/)?.[1] ||
      '';
    const rawVals = extractPts(valBlock);
    const numVals = rawVals.map((v) => {
      const n = Number(v);
      return Number.isFinite(n) ? n : 0;
    });

    const clrMatch = serXml.match(/<c:spPr[\s\S]*?<a:srgbClr\b[^>]*val="([0-9a-fA-F]{6})"/);
    series.push({
      name: serName,
      values: numVals,
      ...(clrMatch ? { color: `#${clrMatch[1].toUpperCase()}` } : {}),
    });
  }

  if (categories.length === 0) {
    const maxLen = Math.max(1, ...series.map((s) => s.values.length));
    categories = Array.from({ length: maxLen }, (_, i) => `类别 ${i + 1}`);
  }

  return {
    id: fallbackId,
    title,
    chartType,
    categories,
    series: series.length > 0 ? series : [{ name: '数据系列', values: categories.map(() => 0) }],
    width: widthPt,
    height: heightPt,
  };
}

function buildTcBordersOoxml(
  preset: DocTableBorderPreset | undefined,
  rIdx: number,
  cIdx: number,
  rowCount: number,
  colCount: number,
  slashType?: DocTableCellSlashType,
  cellBorders?: IDocTableCellBorders,
  cellDef?: any,
  borderDefaults?: ITableBorderDefaults,
  forceEmit = false,
  diagonalDown?: IDocTableBorderSide,
  diagonalUp?: IDocTableBorderSide
): string {
  const effDiagDown = diagonalDown ?? cellBorders?.diagonalDown;
  const effDiagUp = diagonalUp ?? cellBorders?.diagonalUp;
  const hasRestrictivePreset =
    preset === 'empty' || preset === 'external' || preset === 'internal' || preset === 'dash';
  const hasCustomCellBorders = Boolean(
    effDiagDown ||
      effDiagUp ||
      (cellBorders &&
        (cellBorders.top || cellBorders.left || cellBorders.bottom || cellBorders.right))
  );
  const hasCellDefBorders = Boolean(
    cellDef &&
      (typeof cellDef.borderTop?.width?.v === 'number' ||
        typeof cellDef.borderLeft?.width?.v === 'number' ||
        typeof cellDef.borderBottom?.width?.v === 'number' ||
        typeof cellDef.borderRight?.width?.v === 'number')
  );
  if (
    !forceEmit &&
    !hasRestrictivePreset &&
    !slashType &&
    !hasCustomCellBorders &&
    !hasCellDefBorders
  ) {
    return '';
  }

  const edgeVal = preset === 'dash' ? 'dashed' : 'single';
  const defEdgeMap: Record<'top' | 'left' | 'bottom' | 'right', string> = {
    top: 'borderTop',
    left: 'borderLeft',
    bottom: 'borderBottom',
    right: 'borderRight',
  };
  const isTop = rIdx === 0;
  const isBot = rIdx === rowCount - 1;
  const isLeft = cIdx === 0;
  const isRight = cIdx === colCount - 1;

  const resolveDefaultEdge = (tag: 'top' | 'left' | 'bottom' | 'right'): ITableCellBorder | undefined => {
    if (!borderDefaults) return undefined;
    if (tag === 'top') return isTop ? borderDefaults.top : borderDefaults.insideHorizontal;
    if (tag === 'bottom') return isBot ? borderDefaults.bottom : borderDefaults.insideHorizontal;
    if (tag === 'left') return isLeft ? borderDefaults.left : borderDefaults.insideVertical;
    return isRight ? borderDefaults.right : borderDefaults.insideVertical;
  };

  const mk = (active: boolean, tag: 'top' | 'left' | 'bottom' | 'right') => {
    const customEdge = cellBorders?.[tag];
    if (customEdge) {
      if (customEdge.style === 'none' || customEdge.widthPt === 0) {
        return `<w:${tag} w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
      }
      const wVal =
        customEdge.style === 'double'
          ? 'double'
          : customEdge.style === 'dashed'
            ? 'dashed'
            : customEdge.style === 'dotted'
              ? 'dotted'
              : 'single';
      const wSz = Math.max(2, Math.round((customEdge.widthPt ?? 1) * 8));
      const wCol = normalizeHex6(customEdge.color) || 'CBD5E1';
      return `<w:${tag} w:val="${wVal}" w:sz="${wSz}" w:space="0" w:color="${wCol}"/>`;
    }
    if (!hasRestrictivePreset && cellDef) {
      const defBorder = cellDef[defEdgeMap[tag]];
      const defWidthPt = defBorder?.width?.v;
      if (typeof defWidthPt === 'number') {
        if (defWidthPt <= 0) {
          return `<w:${tag} w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
        }
        const defVal =
          defBorder?.dashStyle === DashStyleType.DOT
            ? 'dotted'
            : defBorder?.dashStyle === DashStyleType.DASH
              ? 'dashed'
              : edgeVal;
        const wSz = Math.max(2, Math.round(defWidthPt * 8));
        const wCol = normalizeHex6(defBorder?.color?.rgb) || 'CBD5E1';
        return `<w:${tag} w:val="${defVal}" w:sz="${wSz}" w:space="0" w:color="${wCol}"/>`;
      }
    }
    if (!active) {
      return `<w:${tag} w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
    }
    const tblFallbackEdge = resolveDefaultEdge(tag);
    if (tblFallbackEdge && !hasRestrictivePreset) {
      return serializeCoreTableBorderTag(tag, tblFallbackEdge, edgeVal);
    }
    return `<w:${tag} w:val="${edgeVal}" w:sz="4" w:space="0" w:color="CBD5E1"/>`;
  };

  let topOn = true;
  let botOn = true;
  let leftOn = true;
  let rightOn = true;
  if (preset === 'empty') {
    topOn = botOn = leftOn = rightOn = false;
  } else if (preset === 'external') {
    topOn = isTop;
    botOn = isBot;
    leftOn = isLeft;
    rightOn = isRight;
  } else if (preset === 'internal') {
    topOn = !isTop;
    botOn = !isBot;
    leftOn = !isLeft;
    rightOn = !isRight;
  }

  const serializeDiagTag = (
    tag: 'tl2br' | 'tr2bl',
    spec: IDocTableBorderSide | undefined,
    fallbackOn: boolean
  ): string => {
    if (spec) {
      if (spec.style === 'none' || spec.widthPt === 0) return '';
      const wVal =
        spec.style === 'double'
          ? 'double'
          : spec.style === 'dashed'
            ? 'dashed'
            : spec.style === 'dotted'
              ? 'dotted'
              : 'single';
      const wSz = Math.max(2, Math.round((spec.widthPt ?? 0.75) * 8));
      const wCol = normalizeHex6(spec.color) || 'CBD5E1';
      return `<w:${tag} w:val="${wVal}" w:sz="${wSz}" w:space="0" w:color="${wCol}"/>`;
    }
    if (fallbackOn) {
      return `<w:${tag} w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>`;
    }
    return '';
  };

  const diagXml =
    serializeDiagTag('tl2br', effDiagDown, slashType === 'back' || slashType === 'both') +
    serializeDiagTag('tr2bl', effDiagUp, slashType === 'forward' || slashType === 'both');

  return `<w:tcBorders>${mk(topOn, 'top')}${mk(leftOn, 'left')}${mk(botOn, 'bottom')}${mk(rightOn, 'right')}${diagXml}</w:tcBorders>`;
}

function buildParagraphOpenPrXml(
  para: any,
  opts?: {
    isCodeBlockPara?: boolean;
    callout?: IDocCalloutBlock;
    quote?: IDocQuoteBlock;
    listNumIdMap?: Map<string, number>;
    isRtl?: boolean;
    sectionOrientation?: DocPageOrientation;
    basePageSizePt?: { width: number; height: number };
  }
): string {
  const pStyle = para?.paragraphStyle;
  const pPrParts: string[] = [];
  if (para?.styleId) {
    pPrParts.push(`<w:pStyle w:val="${escapeXml(String(para.styleId))}"/>`);
  } else if (pStyle?.namedStyleType >= 1 && pStyle?.namedStyleType <= 6) {
    pPrParts.push(`<w:pStyle w:val="Heading${Number(pStyle.namedStyleType)}"/>`);
  }
  const pag = pStyle?.yudaoPagination as IDocParagraphPaginationSpec | undefined;
  if (pag?.keepNext || pStyle?.keepNext) {
    pPrParts.push('<w:keepNext/>');
  }
  if (pag?.keepLines || pStyle?.keepLines) {
    pPrParts.push('<w:keepLines/>');
  }
  if (pag?.pageBreakBefore || pStyle?.pageBreakBefore) {
    pPrParts.push('<w:pageBreakBefore/>');
  }
  if (pag?.widowControl !== undefined) {
    pPrParts.push(pag.widowControl ? '<w:widowControl/>' : '<w:widowControl w:val="0"/>');
  } else if (pStyle?.widowControl !== undefined) {
    pPrParts.push(pStyle.widowControl ? '<w:widowControl/>' : '<w:widowControl w:val="0"/>');
  }
  if (para?.bullet?.listId) {
    const ilvl = Math.max(0, Number(para.bullet.nestingLevel ?? 0));
    const mappedNumId = opts?.listNumIdMap?.get(String(para.bullet.listId));
    const numId =
      mappedNumId ?? (String(para.bullet.listId).toLowerCase().includes('order') ? 2 : 1);
    pPrParts.push(`<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`);
  }
  if (opts?.callout) {
    const bdrHex = normalizeHex6(opts.callout.borderColor) || '2C53F1';
    const bgHex = normalizeHex6(opts.callout.backgroundColor) || 'F3F5FF';
    pPrParts.push(
      `<w:pBdr><w:top w:val="single" w:sz="6" w:space="4" w:color="D2DAFA"/><w:left w:val="single" w:sz="24" w:space="8" w:color="${bdrHex}"/><w:bottom w:val="single" w:sz="6" w:space="4" w:color="D2DAFA"/><w:right w:val="single" w:sz="6" w:space="6" w:color="D2DAFA"/></w:pBdr>`
    );
    pPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bgHex}"/>`);
  } else if (opts?.quote) {
    const lineHex = normalizeHex6(opts.quote.lineColor) || '2C53F1';
    pPrParts.push(
      `<w:pBdr><w:left w:val="single" w:sz="24" w:space="8" w:color="${lineHex}"/></w:pBdr>`
    );
  } else if (opts?.isCodeBlockPara) {
    pPrParts.push(
      '<w:pBdr><w:top w:val="single" w:sz="4" w:space="2" w:color="CBD5E1"/><w:left w:val="single" w:sz="12" w:space="6" w:color="3B82F6"/><w:bottom w:val="single" w:sz="4" w:space="2" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:space="4" w:color="CBD5E1"/></w:pBdr>'
    );
    pPrParts.push('<w:shd w:val="clear" w:color="auto" w:fill="F8FAFC"/>');
  } else if (pStyle?.yudaoStyledSeparator) {
    const sep = pStyle.yudaoStyledSeparator as IDocStyledSeparatorEntry;
    const ooxmlMap: Record<DocSeparatorDashStyle, string> = {
      single: 'single',
      double: 'double',
      dot: 'dotted',
      dashSmallGap: 'dashSmallGap',
      dashLargeGap: 'dashed',
      dashDot: 'dotDash',
      dashDotDot: 'dotDotDash',
      wavy: 'wave',
    };
    const wVal = ooxmlMap[sep.dashStyle] || 'single';
    const wSz = Math.max(4, Math.round((sep.strokeWidthPt || 1.2) * 8));
    const wCol = normalizeHex6(sep.color) || '7D8698';
    pPrParts.push(
      `<w:pBdr><w:bottom w:val="${wVal}" w:sz="${wSz}" w:space="2" w:color="${wCol}"/></w:pBdr>`
    );
  } else if (pStyle?.yudaoBorderShading) {
    const bs = pStyle.yudaoBorderShading as IDocParagraphBorderShadingSpec;
    const padSpace = Math.max(1, Math.round(bs.paddingPt ?? 2));
    const bdrEdges: string[] = [];
    for (const [edgeTag, rawStr] of [
      ['top', bs.topBorder],
      ['left', bs.leftBorder],
      ['bottom', bs.bottomBorder],
      ['right', bs.rightBorder],
    ] as const) {
      const parsed = parseParagraphBorderLine(rawStr);
      if (parsed) {
        const wVal = parsed.style === 'double' ? 'double' : parsed.style === 'dashed' ? 'dashed' : 'single';
        const wSz = Math.max(2, Math.round(parsed.widthPt * 8));
        const wColor = normalizeHex6(parsed.color) || '2C53F1';
        bdrEdges.push(
          `<w:${edgeTag} w:val="${wVal}" w:sz="${wSz}" w:space="${padSpace}" w:color="${wColor}"/>`
        );
      }
    }
    if (bdrEdges.length > 0) {
      pPrParts.push(`<w:pBdr>${bdrEdges.join('')}</w:pBdr>`);
    }
    const shdHex = normalizeHex6(bs.shadingFill);
    if (shdHex) {
      pPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${shdHex}"/>`);
    }
  }
  const tabStops = pStyle?.yudaoTabStops as IDocTabStop[] | undefined;
  if (Array.isArray(tabStops) && tabStops.length > 0) {
    const tabTags = tabStops
      .map((t) => {
        const val =
          t.alignment === 'center' ||
          t.alignment === 'right' ||
          t.alignment === 'decimal' ||
          t.alignment === 'bar'
            ? t.alignment
            : 'left';
        const ldr = t.leader && t.leader !== 'none' ? ` w:leader="${t.leader}"` : '';
        const posTwips = Math.max(0, Math.round((t.positionPt || 0) * 20));
        return `<w:tab w:val="${val}"${ldr} w:pos="${posTwips}"/>`;
      })
      .join('');
    pPrParts.push(`<w:tabs>${tabTags}</w:tabs>`);
  }
  if (pStyle?.snapToGrid !== undefined) {
    pPrParts.push(pStyle.snapToGrid ? '<w:snapToGrid/>' : '<w:snapToGrid w:val="0"/>');
  }
  if (opts?.isRtl || pStyle?.yudaoTextDirection === 'rtl' || pStyle?.textDirection === 2) {
    pPrParts.push('<w:bidi/>');
  }
  const spacingAttrs: string[] = [];
  if (typeof pStyle?.spaceAbove?.v === 'number') {
    spacingAttrs.push(`w:before="${Math.max(0, Math.round(pStyle.spaceAbove.v * 20))}"`);
  }
  if (pStyle?.beforeAutoSpacing !== undefined) {
    spacingAttrs.push(`w:beforeAutospacing="${pStyle.beforeAutoSpacing ? '1' : '0'}"`);
  }
  if (typeof pStyle?.spaceBelow?.v === 'number') {
    spacingAttrs.push(`w:after="${Math.max(0, Math.round(pStyle.spaceBelow.v * 20))}"`);
  }
  if (pStyle?.afterAutoSpacing !== undefined) {
    spacingAttrs.push(`w:afterAutospacing="${pStyle.afterAutoSpacing ? '1' : '0'}"`);
  }
  if (typeof pStyle?.lineSpacing === 'number' && pStyle.lineSpacing > 0) {
    if (pStyle.spacingRule === SpacingRule.EXACT) {
      spacingAttrs.push(`w:line="${Math.max(1, Math.round(pStyle.lineSpacing * 20))}"`);
      spacingAttrs.push('w:lineRule="exact"');
    } else if (pStyle.spacingRule === SpacingRule.AT_LEAST) {
      spacingAttrs.push(`w:line="${Math.max(1, Math.round(pStyle.lineSpacing * 20))}"`);
      spacingAttrs.push('w:lineRule="atLeast"');
    } else {
      spacingAttrs.push(`w:line="${Math.max(1, Math.round(pStyle.lineSpacing * 240))}"`);
      spacingAttrs.push('w:lineRule="auto"');
    }
  }
  if (spacingAttrs.length > 0) {
    pPrParts.push(`<w:spacing ${spacingAttrs.join(' ')}/>`);
  }
  if (opts?.quote) {
    pPrParts.push('<w:ind w:left="480"/>');
  } else {
    const indAttrs: string[] = [];
    if (typeof pStyle?.indentStart?.v === 'number') {
      indAttrs.push(`w:left="${Math.max(0, Math.round(pStyle.indentStart.v * 20))}"`);
    }
    if (typeof pStyle?.indentEnd?.v === 'number') {
      indAttrs.push(`w:right="${Math.max(0, Math.round(pStyle.indentEnd.v * 20))}"`);
    }
    if (typeof pStyle?.hanging?.v === 'number' && pStyle.hanging.v > 0) {
      indAttrs.push(`w:hanging="${Math.max(0, Math.round(pStyle.hanging.v * 20))}"`);
    } else if (typeof pStyle?.indentFirstLine?.v === 'number') {
      if (pStyle.indentFirstLine.u === NumberUnitType.CHARACTER) {
        indAttrs.push(
          `w:firstLineChars="${Math.max(0, Math.round(pStyle.indentFirstLine.v * 100))}"`
        );
      } else if (pStyle.indentFirstLine.v > 0) {
        indAttrs.push(`w:firstLine="${Math.max(0, Math.round(pStyle.indentFirstLine.v * 20))}"`);
      } else if (indAttrs.length === 0) {
        indAttrs.push('w:left="0"');
      }
    }
    if (indAttrs.length > 0) {
      pPrParts.push(`<w:ind ${indAttrs.join(' ')}/>`);
    }
  }
  if (pStyle?.contextualSpacing !== undefined) {
    pPrParts.push(
      pStyle.contextualSpacing ? '<w:contextualSpacing/>' : '<w:contextualSpacing w:val="0"/>'
    );
  }
  if (pStyle?.horizontalAlign === 2) {
    pPrParts.push('<w:jc w:val="center"/>');
  } else if (pStyle?.horizontalAlign === 3) {
    pPrParts.push('<w:jc w:val="right"/>');
  } else if (pStyle?.horizontalAlign === 4) {
    pPrParts.push('<w:jc w:val="both"/>');
  }
  if (pStyle?.yudaoSectionBreakType) {
    const orient = opts?.sectionOrientation ?? (pStyle?.yudaoSectionOrientation as DocPageOrientation | undefined);
    let sectPgSzXml = '';
    if (orient === 'landscape' || orient === 'portrait') {
      const bw = Math.round((opts?.basePageSizePt?.width ?? 595.28) * 20);
      const bh = Math.round((opts?.basePageSizePt?.height ?? 841.89) * 20);
      const sw = orient === 'landscape' ? Math.max(bw, bh) : Math.min(bw, bh);
      const sh = orient === 'landscape' ? Math.min(bw, bh) : Math.max(bw, bh);
      sectPgSzXml = `<w:pgSz w:w="${sw}" w:h="${sh}"${orient === 'landscape' ? ' w:orient="landscape"' : ''}/>`;
    }
    pPrParts.push(
      `<w:sectPr><w:type w:val="${escapeXml(String(pStyle.yudaoSectionBreakType))}"/>${sectPgSzXml}</w:sectPr>`
    );
  }
  return pPrParts.length ? `<w:pPr>${pPrParts.join('')}</w:pPr>` : '';
}

function serializeStoryBodyXml(
  snapshot: Partial<IDocumentData>,
  body: IDocumentBody,
  exportCtx?: IStoryExportContext
): string {
  const stream = body.dataStream || '\r\n';
  const paragraphs = [...(body.paragraphs ?? [{ startIndex: Math.max(0, stream.length - 2), paragraphId: 'p0' }])].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  const tables = [...(body.tables ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const templateMeta = readDocTemplateMetadataFromSnapshot(snapshot as IDocumentData);
  const basePageSizePt = {
    width: snapshot.documentStyle?.pageSize?.width ?? 595.28,
    height: snapshot.documentStyle?.pageSize?.height ?? 841.89,
  };
  const tocRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'toc'
  );
  const termIndexRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'termIndex'
  );
  const toaRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'tableOfAuthorities'
  );

  const isCodeSpan = (pStart: number, pEnd: number): boolean =>
    Boolean(
      exportCtx?.codeBlocks?.some((cb) => cb.endIndex > pStart && cb.startIndex <= pEnd)
    );
  const findCalloutForSpan = (pStart: number, pEnd: number): IDocCalloutBlock | undefined =>
    exportCtx?.callouts?.find(
      (c) => c.startIndex !== undefined && c.endIndex !== undefined && c.startIndex >= pStart && c.endIndex < pEnd
    );
  const findQuoteForSpan = (pStart: number, pEnd: number): IDocQuoteBlock | undefined =>
    exportCtx?.quotes?.find(
      (q) => q.startIndex !== undefined && q.endIndex !== undefined && q.startIndex >= pStart && q.endIndex < pEnd
    );

  const buildParaXml = (p: any, spanStart: number): string => {
    const isRtl =
      p?.paragraphId && body === snapshot.body
        ? getDocParagraphDirection(snapshot as IDocumentData, p.paragraphId) === 'rtl'
        : Boolean(p?.paragraphStyle?.yudaoTextDirection === 'rtl');
    const sectOrient = p?.paragraphId
      ? templateMeta.sectionOrientations?.[p.paragraphId]
      : undefined;
    const pPr = buildParagraphOpenPrXml(p, {
      isCodeBlockPara: isCodeSpan(spanStart, p.startIndex),
      callout: findCalloutForSpan(spanStart, p.startIndex),
      quote: findQuoteForSpan(spanStart, p.startIndex),
      listNumIdMap: exportCtx?.listNumIdMap,
      isRtl,
      sectionOrientation: sectOrient,
      basePageSizePt,
    });
    const contentXml = serializeSpanToRunsAndSdtXml(body, spanStart, p.startIndex, exportCtx);
    return `<w:p>${pPr}${contentXml}</w:p>`;
  };

  const blocksXml: string[] = [];
  let cursor = 0;
  let tCursor = 0;
  let pCursor = 0;
  let tocOpen = false;
  let termIndexOpen = false;
  let toaOpen = false;
  const closeTocIfNeeded = () => {
    if (tocOpen) {
      blocksXml.push(
        '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
      );
      tocOpen = false;
    }
    if (termIndexOpen) {
      blocksXml.push(
        '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
      );
      termIndexOpen = false;
    }
    if (toaOpen) {
      blocksXml.push(
        '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
      );
      toaOpen = false;
    }
  };
  const syncTocForSpan = (spanStart: number, spanEnd: number) => {
    const inToc = Boolean(
      tocRange && spanStart >= tocRange.startIndex && spanEnd <= tocRange.endIndex + 1
    );
    if (inToc && !tocOpen) {
      if (termIndexOpen) {
        blocksXml.push(
          '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
        );
        termIndexOpen = false;
      }
      const tocProps = (tocRange?.properties as any)?.toc;
      const maxLvl = Math.max(1, Math.min(6, Number(tocProps?.maxLevel ?? 3)));
      const hidePgSwitch = tocProps?.showPageNumbers === false ? ' \\n ' : '';
      blocksXml.push(
        `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o &quot;1-${maxLvl}&quot; \\h \\z \\u${hidePgSwitch}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>`
      );
      tocOpen = true;
    } else if (!inToc && tocOpen) {
      blocksXml.push(
        '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
      );
      tocOpen = false;
    }

    const inTermIdx = Boolean(
      termIndexRange && spanStart >= termIndexRange.startIndex && spanEnd <= termIndexRange.endIndex + 1
    );
    if (inTermIdx && !termIndexOpen) {
      const idxProps = (termIndexRange?.properties as any)?.termIndex as Partial<IDocTermIndexBlock> | undefined;
      const cols = idxProps?.columns === 2 ? 2 : 1;
      const grpSwitch = idxProps?.groupByInitial === false ? '' : ' \\h &quot;A&quot;';
      blocksXml.push(
        `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Index"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> INDEX \\c &quot;${cols}&quot;${grpSwitch} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>`
      );
      termIndexOpen = true;
    } else if (!inTermIdx && termIndexOpen) {
      blocksXml.push(
        '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
      );
      termIndexOpen = false;
    }

    const inToa = Boolean(
      toaRange && spanStart >= toaRange.startIndex && spanEnd <= toaRange.endIndex + 1
    );
    if (inToa && !toaOpen) {
      if (tocOpen) {
        blocksXml.push(
          '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
        );
        tocOpen = false;
      }
      if (termIndexOpen) {
        blocksXml.push(
          '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
        );
        termIndexOpen = false;
      }
      const toaProps = (toaRange?.properties ?? {}) as Record<string, any>;
      const toaCfg = toaProps.toaConfig as Partial<IDocTableOfAuthoritiesBlockConfig> | undefined;
      const rawInstr = String(
        toaCfg?.instrText || toaProps.fieldInstr || toaProps.instruction || ''
      ).trim();
      const toaInstr = /^TOA\b/i.test(rawInstr) && /\\c\b/i.test(rawInstr)
        ? rawInstr
        : buildToaFieldInstrText({
            category: toaCfg?.category ?? 'all',
            includePassim: toaCfg?.includePassim !== false,
            leader: toaCfg?.leader ?? 'dot',
          });
      blocksXml.push(
        `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Authorities"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${escapeXml(toaInstr)} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>`
      );
      toaOpen = true;
    } else if (!inToa && toaOpen) {
      blocksXml.push(
        '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
      );
      toaOpen = false;
    }
  };

  while (pCursor < paragraphs.length || tCursor < tables.length) {
    const nextTbl = tCursor < tables.length ? tables[tCursor] : null;
    const nextPara = pCursor < paragraphs.length ? paragraphs[pCursor] : null;

    if (nextTbl && (!nextPara || nextTbl.startIndex <= cursor || nextPara.startIndex >= nextTbl.startIndex)) {
      // Emit any leading text paragraph before table if needed
      while (pCursor < paragraphs.length && paragraphs[pCursor].startIndex < nextTbl.startIndex) {
        const p = paragraphs[pCursor++];
        syncTocForSpan(cursor, p.startIndex);
        blocksXml.push(buildParaXml(p, cursor));
        cursor = p.startIndex + 1;
      }
      closeTocIfNeeded();

      // Advance pCursor past all cell paragraphs inside [nextTbl.startIndex, nextTbl.endIndex)
      while (pCursor < paragraphs.length && paragraphs[pCursor].startIndex < nextTbl.endIndex) {
        pCursor++;
      }

      // Serialize `<w:tbl>`
      const parsedRows = parseTableRowsInStream(stream, nextTbl.startIndex, nextTbl.endIndex);
      const tblDef =
        exportCtx?.storyTableSource?.[nextTbl.tableId] ?? snapshot.tableSource?.[nextTbl.tableId];
      const hdrRowCount = resolveTableHeaderRowCount(snapshot, nextTbl.tableId);
      const tblDir = getDocTableDirection(snapshot as IDocumentData, nextTbl.tableId);
      const tblBorderPreset = templateMeta.tableBorderPresets?.[nextTbl.tableId];
      const tblAutoFitWindow = (tblDef as any)?.yudaoAutoFitMode === 'window';
      const colCount =
        tblDef?.tableColumns?.length || Math.max(1, ...parsedRows.map((r) => r.cells.length));
      const gridColsXml = Array.from({ length: colCount }, (_, cIdx) => {
        const colW = toPoints(tblDef?.tableColumns?.[cIdx]?.size?.width);
        const wPt = colW > 0 ? colW : Math.floor(460 / colCount);
        return `<w:gridCol w:w="${Math.max(20, Math.round(wPt * 20))}"/>`;
      }).join('');

      const buildTcWXml = (
        targetCellDef: ITableCell | undefined,
        cIdx: number,
        spanCols: number
      ): string => {
        const tcWType = targetCellDef?.tcWidthType;
        if (tcWType === 'pct') {
          const pctVal =
            typeof (targetCellDef as any)?.yudaoTcWidthPct === 'number'
              ? Math.max(1, Math.round((targetCellDef as any).yudaoTcWidthPct))
              : Math.max(1, Math.round(toPoints(targetCellDef?.size?.width) * 50));
          return `<w:tcW w:w="${pctVal}" w:type="pct"/>`;
        }
        if (tcWType === 'auto') {
          return '<w:tcW w:w="0" w:type="auto"/>';
        }
        if (tcWType === 'nil') {
          return '<w:tcW w:w="0" w:type="nil"/>';
        }
        if (tcWType === 'dxa' || targetCellDef?.size?.type === TableSizeType.SPECIFIED) {
          const wPt = toPoints(targetCellDef?.size?.width);
          if (wPt > 0) {
            return `<w:tcW w:w="${Math.max(20, Math.round(wPt * 20))}" w:type="dxa"/>`;
          }
        }
        if (tblDef?.layout === TableLayoutType.FIXED && tblDef.tableColumns?.length) {
          let sumPt = 0;
          for (let k = 0; k < spanCols; k++) {
            sumPt += toPoints(tblDef.tableColumns[cIdx + k]?.size?.width);
          }
          if (sumPt > 0) {
            return `<w:tcW w:w="${Math.max(20, Math.round(sumPt * 20))}" w:type="dxa"/>`;
          }
        }
        return '';
      };

      const tblCellMarginTwips = extractCellMarginTwips(tblDef?.cellMargin);
      const resolveCellTcMarXml = (targetCellDef?: ITableCell): string => {
        const cellTwips = extractCellMarginTwips(targetCellDef?.margin);
        if (!cellTwips) return '';
        if (tblCellMarginTwips && marginTwipsEqual(cellTwips, tblCellMarginTwips)) {
          return '';
        }
        return buildOoxmlMarginXml('tcMar', cellTwips);
      };
      const resolveCellVAlignStr = (
        cellProps?: IDocTableCellProperties,
        targetCellDef?: ITableCell
      ): string | undefined => {
        if (cellProps?.verticalAlign) {
          return cellProps.verticalAlign;
        }
        if (targetCellDef?.vAlign === VerticalAlignmentType.TOP) return 'top';
        if (targetCellDef?.vAlign === VerticalAlignmentType.CENTER) return 'center';
        if (targetCellDef?.vAlign === VerticalAlignmentType.BOTTOM) return 'bottom';
        if (targetCellDef?.vAlign === VerticalAlignmentType.BOTH) return 'both';
        return undefined;
      };

      const trXmlList = parsedRows.map((rSpan, rIdx) => {
        const rowDef = tblDef?.tableRows?.[rIdx];
        const trPrParts: string[] = [];
        if (rowDef?.cantSplit === BooleanNumber.TRUE) {
          trPrParts.push('<w:cantSplit/>');
        } else if (rowDef?.cantSplit === BooleanNumber.FALSE) {
          trPrParts.push('<w:cantSplit w:val="0"/>');
        }
        const hValPt = toPoints(rowDef?.trHeight?.val);
        const hRule = rowDef?.trHeight?.hRule;
        if (hValPt > 0 && hRule !== TableRowHeightRule.AUTO) {
          const wRule = hRule === TableRowHeightRule.EXACT ? 'exact' : 'atLeast';
          trPrParts.push(
            `<w:trHeight w:val="${Math.max(1, Math.round(hValPt * 20))}" w:hRule="${wRule}"/>`
          );
        }
        if (rowDef?.repeatHeaderRow === BooleanNumber.TRUE || rIdx < hdrRowCount) {
          trPrParts.push('<w:tblHeader/>');
        }
        const trPrXml = trPrParts.length ? `<w:trPr>${trPrParts.join('')}</w:trPr>` : '';

        const tcXmlList: string[] = [];
        rSpan.cells.forEach((cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
          const cellProps = getDocTableCellProperties(
            snapshot as IDocumentData,
            nextTbl.tableId,
            rIdx,
            cIdx
          );
          const master = findMergedMasterInTableRows(tblDef?.tableRows, rIdx, cIdx);
          if (master && cIdx > master.col) {
            return;
          }
          if (master && rIdx > master.row && cIdx === master.col) {
            const contPr: string[] = [];
            const contCellDef = cellDef ?? tblDef?.tableRows?.[master.row]?.tableCells?.[master.col];
            const contTcW = buildTcWXml(contCellDef, cIdx, master.colSpan);
            if (contTcW) {
              contPr.push(contTcW);
            }
            if (master.colSpan > 1) {
              contPr.push(`<w:gridSpan w:val="${master.colSpan}"/>`);
            }
            contPr.push('<w:vMerge/>');
            const contBordersXml = buildTcBordersOoxml(
              tblBorderPreset,
              rIdx,
              cIdx,
              parsedRows.length,
              colCount,
              undefined,
              undefined,
              contCellDef,
              tblDef?.borderDefaults,
              true
            );
            if (contBordersXml) {
              contPr.push(contBordersXml);
            }
            const contFillHex = normalizeHex6(contCellDef?.backgroundColor?.rgb);
            if (contFillHex) {
              contPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${contFillHex}"/>`);
            }
            const contTcMarXml = resolveCellTcMarXml(contCellDef);
            if (contTcMarXml) {
              contPr.push(contTcMarXml);
            }
            const contVAlign = resolveCellVAlignStr(cellProps, contCellDef);
            if (contVAlign) {
              contPr.push(`<w:vAlign w:val="${escapeXml(contVAlign)}"/>`);
            }
            tcXmlList.push(`<w:tc><w:tcPr>${contPr.join('')}</w:tcPr><w:p/></w:tc>`);
            return;
          }
          // Strict ECMA-376 CT_TcPr element order:
          // w:tcW -> w:gridSpan -> w:vMerge -> w:tcBorders -> w:shd -> w:tcMar -> w:vAlign
          const tcPrParts: string[] = [];
          const colSpan = cellDef?.columnSpan ?? 1;
          const rowSpan = cellDef?.rowSpan ?? 1;
          const tcWXml = buildTcWXml(cellDef, cIdx, colSpan);
          if (tcWXml) {
            tcPrParts.push(tcWXml);
          }
          if (colSpan > 1) {
            tcPrParts.push(`<w:gridSpan w:val="${colSpan}"/>`);
          }
          if (rowSpan > 1) {
            tcPrParts.push('<w:vMerge w:val="restart"/>');
          }
          const tcBordersXml = buildTcBordersOoxml(
            tblBorderPreset,
            rIdx,
            cIdx,
            parsedRows.length,
            colCount,
            cellProps?.slashType,
            cellProps?.borders,
            cellDef,
            tblDef?.borderDefaults,
            false,
            cellProps?.diagonalDown,
            cellProps?.diagonalUp
          );
          if (tcBordersXml) {
            tcPrParts.push(tcBordersXml);
          }
          const fillHex = normalizeHex6(cellDef?.backgroundColor?.rgb);
          if (fillHex) {
            tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${fillHex}"/>`);
          }
          const tcMarXml = resolveCellTcMarXml(cellDef);
          if (tcMarXml) {
            tcPrParts.push(tcMarXml);
          }
          const vAlignStr = resolveCellVAlignStr(cellProps, cellDef);
          if (vAlignStr) {
            tcPrParts.push(`<w:vAlign w:val="${escapeXml(vAlignStr)}"/>`);
          }

          // Multi-paragraph, multi-run, and nested SDT support inside `<w:tc>`
          const cellParas = paragraphs.filter(
            (cp) => cp.startIndex >= cSpan.contentStart && cp.startIndex <= cSpan.textEndExclusive
          );
          const cellParaXmlList: string[] = [];
          if (cellParas.length > 0) {
            let cellCur = cSpan.contentStart;
            for (const cp of cellParas) {
              const cpPr = buildParagraphOpenPrXml(cp, {
                listNumIdMap: exportCtx?.listNumIdMap,
                isRtl:
                  cp.paragraphId && body === snapshot.body
                    ? getDocParagraphDirection(snapshot as IDocumentData, cp.paragraphId) === 'rtl'
                    : Boolean((cp.paragraphStyle as any)?.yudaoTextDirection === 'rtl'),
              });
              const cpRuns = serializeSpanToRunsAndSdtXml(body, cellCur, cp.startIndex, exportCtx);
              cellParaXmlList.push(`<w:p>${cpPr}${cpRuns}</w:p>`);
              cellCur = cp.startIndex + 1;
            }
            if (cellCur < cSpan.textEndExclusive) {
              const tailRuns = serializeSpanToRunsAndSdtXml(
                body,
                cellCur,
                cSpan.textEndExclusive,
                exportCtx
              );
              if (tailRuns) {
                cellParaXmlList.push(`<w:p>${tailRuns}</w:p>`);
              }
            }
          } else {
            const cellRunsXml = serializeSpanToRunsAndSdtXml(
              body,
              cSpan.contentStart,
              cSpan.textEndExclusive,
              exportCtx
            );
            cellParaXmlList.push(`<w:p>${cellRunsXml}</w:p>`);
          }

          tcXmlList.push(
            `<w:tc><w:tcPr>${tcPrParts.join('')}</w:tcPr>${cellParaXmlList.join('')}</w:tc>`
          );
        });

        return `<w:tr>${trPrXml}${tcXmlList.join('')}</w:tr>`;
      });

      const yudaoTblWType = (tblDef as any)?.yudaoTblWidthType as
        | 'dxa'
        | 'pct'
        | 'auto'
        | 'nil'
        | undefined;
      let tblWXml: string;
      if (tblAutoFitWindow || yudaoTblWType === 'pct') {
        const pctVal = Math.max(1, Math.round(Number((tblDef as any)?.yudaoTblWidthPct ?? 5000)));
        tblWXml = `<w:tblW w:w="${pctVal}" w:type="pct"/>`;
      } else if (yudaoTblWType === 'nil') {
        tblWXml = '<w:tblW w:w="0" w:type="nil"/>';
      } else if (yudaoTblWType === 'dxa' || tblDef?.size?.type === TableSizeType.SPECIFIED) {
        const rawDxa =
          typeof (tblDef as any)?.yudaoTblWidthDxa === 'number'
            ? Math.max(20, Math.round((tblDef as any).yudaoTblWidthDxa))
            : Math.max(20, Math.round(toPoints(tblDef?.size?.width) * 20));
        tblWXml = `<w:tblW w:w="${rawDxa}" w:type="dxa"/>`;
      } else {
        tblWXml = '<w:tblW w:w="0" w:type="auto"/>';
      }
      const tblLayoutXml =
        tblDef?.layout === TableLayoutType.FIXED
          ? '<w:tblLayout w:type="fixed"/>'
          : tblDef?.layout === TableLayoutType.AUTO_FIT
            ? '<w:tblLayout w:type="autofit"/>'
            : '';
      const tblCellMarXml = buildOoxmlMarginXml('tblCellMar', tblCellMarginTwips);
      const tblStyleIdXml = escapeXml(tblDef?.styleId || 'TableGrid');
      const matchedMiniSheet = exportCtx?.miniSheetsByTableId?.get(nextTbl.tableId);
      const miniSheetPrXml = matchedMiniSheet
        ? `<w:tblCaption w:val="${escapeXml(`YUDAO_MINI_SHEET:${matchedMiniSheet.id}`)}"/><w:tblDescription w:val="${escapeXml(JSON.stringify(matchedMiniSheet))}"/>`
        : '';
      const tblPrInner = [
        `<w:tblStyle w:val="${tblStyleIdXml}"/>`,
        tblDir === 'rtl' ? '<w:bidiVisual/>' : '',
        tblWXml,
        buildTableBordersOoxml(tblBorderPreset, tblDef?.borderDefaults),
        tblLayoutXml,
        tblCellMarXml,
        miniSheetPrXml,
      ].join('');

      blocksXml.push(
        `<w:tbl><w:tblPr>${tblPrInner}</w:tblPr><w:tblGrid>${gridColsXml}</w:tblGrid>${trXmlList.join('')}</w:tbl>`
      );

      cursor = nextTbl.endIndex;
      tCursor++;
      continue;
    }

    if (nextPara) {
      pCursor++;
      const spanStart = Math.max(cursor, 0);
      syncTocForSpan(spanStart, nextPara.startIndex);
      blocksXml.push(buildParaXml(nextPara, spanStart));
      cursor = nextPara.startIndex + 1;
    }
  }
  closeTocIfNeeded();

  return blocksXml.join('\n    ');
}

/**
 * Generates standard multi-part Word `.docx` binary bytes (`Uint8Array`) from a Univer `IDocumentData` snapshot,
 * preserving styles, numbering, headers/footers, inline images, tables (`gridSpan`, `vMerge`, `tblHeader`),
 * page breaks (`w:br w:type="page"`), document page setup, and `<w:sdt>` Structured Document Tags!
 */
const KNOWN_DOCX_EXPORT_OPTION_KEYS = new Set([
  'signatureImageDataUrl',
  'watermarkLayer',
  'watermarkText',
  'imageWatermarkDataUrl',
  'password',
  'encryptionOptions',
  'data',
]);

function resolveDocxExportArgs(
  dataOrOptions?: Record<string, unknown> | IDocxExportOptions,
  explicitExportOptions?: IDocxExportOptions
): {
  data?: Record<string, unknown>;
  exportOptions?: IDocxExportOptions;
} {
  if (explicitExportOptions !== undefined) {
    return {
      data: dataOrOptions as Record<string, unknown> | undefined,
      exportOptions: explicitExportOptions,
    };
  }
  if (!dataOrOptions || typeof dataOrOptions !== 'object') {
    return {};
  }
  const keys = Object.keys(dataOrOptions);
  const isOptionsEnvelope =
    keys.length > 0 &&
    keys.every((k) => KNOWN_DOCX_EXPORT_OPTION_KEYS.has(k)) &&
    keys.some(
      (k) =>
        k === 'password' ||
        k === 'encryptionOptions' ||
        k === 'signatureImageDataUrl' ||
        k === 'watermarkLayer' ||
        k === 'watermarkText' ||
        k === 'imageWatermarkDataUrl'
    );
  if (isOptionsEnvelope) {
    const opts = dataOrOptions as IDocxExportOptions;
    return {
      data: opts.data,
      exportOptions: opts,
    };
  }
  return {
    data: dataOrOptions as Record<string, unknown>,
  };
}

function buildOoxmlBibliographySourcesXml(
  sources: IDocCitationSource[],
  style: CitationStyle = 'GBT7714'
): string {
  const styleMap: Record<CitationStyle, { xsl: string; styleName: string }> = {
    GBT7714: { xsl: '\\GB7714.XSL', styleName: 'GBT7714' },
    APA: { xsl: '\\APASixthEditionOfficeOnline.xsl', styleName: 'APA' },
    IEEE: { xsl: '\\IEEE2006OfficeOnline.xsl', styleName: 'IEEE' },
    MLA: { xsl: '\\MLASeventhEditionOfficeOnline.xsl', styleName: 'MLA' },
    Chicago: { xsl: '\\Chicago.XSL', styleName: 'Chicago' },
    Harvard: { xsl: '\\HarvardAnglia2008OfficeOnline.xsl', styleName: 'Harvard - Anglia' },
    Vancouver: { xsl: '\\ISO690Nmerical.XSL', styleName: 'Vancouver' },
    AMA: { xsl: '\\AMA.XSL', styleName: 'AMA' },
    Turabian: { xsl: '\\Turabian.XSL', styleName: 'Turabian' },
    Bluebook: { xsl: '\\Bluebook.XSL', styleName: 'Bluebook' },
    OSCOLA: { xsl: '\\OSCOLA.XSL', styleName: 'OSCOLA' },
    ACS: { xsl: '\\ACS.XSL', styleName: 'ACS' },
  };
  const { xsl, styleName } = styleMap[style] ?? styleMap.GBT7714;

  const mapSourceTypeOoxml = (src: IDocCitationSource): string => {
    const raw = String(src.sourceType || src.type || '').trim();
    const upper = raw.toUpperCase();
    if (upper === 'J' || raw === 'journal' || src.journal) return 'JournalArticle';
    if (upper === 'C' || raw === 'conference' || src.conferenceName) {
      return 'ConferenceProceedings';
    }
    if (upper === 'EB/OL' || raw === 'online') return 'InternetSite';
    if (upper === 'S' || raw === 'standard' || src.standardNumber) return 'Standard';
    if (upper === 'R' || raw === 'report') return 'Report';
    if (upper === 'P' || raw === 'patent') return 'Patent';
    if (upper === 'D' || raw === 'thesis') return 'Report';
    return 'Book';
  };

  const itemsXml = sources
    .map((src) => {
      const rawAuthors = (src.author ?? '')
        .split(/\s*(?:;|；)\s*|\s*[,，、]\s*(?=[\u4e00-\u9fa5])/)
        .map((s) => s.trim())
        .filter(Boolean);
      const personsXml = (rawAuthors.length > 0 ? rawAuthors : [src.author || ''])
        .map((person) => {
          if (person.includes(',')) {
            const [last, first] = person.split(',').map((p) => p.trim());
            return `<b:Person><b:Last>${escapeXml(last || '')}</b:Last>${first ? `<b:First>${escapeXml(first)}</b:First>` : ''}</b:Person>`;
          }
          return `<b:Person><b:Last>${escapeXml(person)}</b:Last></b:Person>`;
        })
        .join('');

      const tag = src.tag || src.id;
      const fields: string[] = [
        `<b:Tag>${escapeXml(tag)}</b:Tag>`,
        `<b:SourceType>${mapSourceTypeOoxml(src)}</b:SourceType>`,
        `<b:Guid>{${escapeXml(src.id)}}</b:Guid>`,
        `<b:Author><b:Author><b:NameList>${personsXml}</b:NameList></b:Author></b:Author>`,
        `<b:Title>${escapeXml(src.title || '')}</b:Title>`,
        `<b:Year>${escapeXml(src.year || '')}</b:Year>`,
      ];
      if (src.journal) fields.push(`<b:JournalName>${escapeXml(src.journal)}</b:JournalName>`);
      if (src.conferenceName) {
        fields.push(`<b:ConferenceName>${escapeXml(src.conferenceName)}</b:ConferenceName>`);
      }
      if (src.publisher) fields.push(`<b:Publisher>${escapeXml(src.publisher)}</b:Publisher>`);
      if (src.city) fields.push(`<b:City>${escapeXml(src.city)}</b:City>`);
      if (src.volume) fields.push(`<b:Volume>${escapeXml(src.volume)}</b:Volume>`);
      if (src.issue) fields.push(`<b:Issue>${escapeXml(src.issue)}</b:Issue>`);
      if (src.pages) fields.push(`<b:Pages>${escapeXml(src.pages)}</b:Pages>`);
      if (src.url) fields.push(`<b:URL>${escapeXml(src.url)}</b:URL>`);
      if (src.accessDate) fields.push(`<b:YearAccessed>${escapeXml(src.accessDate)}</b:YearAccessed>`);
      if (src.standardNumber) {
        fields.push(`<b:StandardNumber>${escapeXml(src.standardNumber)}</b:StandardNumber>`);
      }
      if (src.doi) fields.push(`<b:DOI>${escapeXml(src.doi)}</b:DOI>`);

      return `  <b:Source>${fields.join('')}</b:Source>`;
    })
    .join('\n');

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<b:Sources SelectedStyle="${escapeXml(xsl)}" StyleName="${escapeXml(styleName)}" xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">\n` +
    `${itemsXml}\n` +
    '</b:Sources>'
  );
}

function parseOoxmlBibliographySourcesXml(xml: string): {
  style?: CitationStyle;
  sources: IDocCitationSource[];
} | null {
  const rootMatch = xml.match(/<(?:b:)?Sources\b([^>]*)>([\s\S]*?)<\/(?:b:)?Sources>/);
  if (!rootMatch) return null;
  const attrs = rootMatch[1] || '';
  const bodyXml = rootMatch[2] || '';

  const rawSelected = unescapeXml(
    attrs.match(/\bStyleName="([^"]*)"/)?.[1] ||
      attrs.match(/\bSelectedStyle="([^"]*)"/)?.[1] ||
      ''
  ).toUpperCase();
  let style: CitationStyle | undefined;
  if (rawSelected.includes('7714') || rawSelected.includes('GB')) style = 'GBT7714';
  else if (rawSelected.includes('IEEE')) style = 'IEEE';
  else if (rawSelected.includes('MLA')) style = 'MLA';
  else if (rawSelected.includes('APA')) style = 'APA';

  const readTag = (srcXml: string, tagName: string): string | undefined => {
    const m = srcXml.match(
      new RegExp(`<(?:b:)?${tagName}\\b[^>]*>([\\s\\S]*?)<\\/(?:b:)?${tagName}>`)
    );
    return m ? unescapeXml(m[1].trim()) : undefined;
  };

  const sources: IDocCitationSource[] = [];
  for (const sm of bodyXml.matchAll(/<(?:b:)?Source\b[^>]*>([\s\S]*?)<\/(?:b:)?Source>/g)) {
    const sInner = sm[1] || '';
    const tag = readTag(sInner, 'Tag');
    const guidRaw = readTag(sInner, 'Guid')?.replace(/^\{|\}$/g, '');
    const id = guidRaw || tag || `cit_${generateRandomId(6)}`;
    const ooxmlType = (readTag(sInner, 'SourceType') || '').toLowerCase();

    const persons: string[] = [];
    for (const pm of sInner.matchAll(/<(?:b:)?Person\b[^>]*>([\s\S]*?)<\/(?:b:)?Person>/g)) {
      const pInner = pm[1] || '';
      const last = readTag(pInner, 'Last') || '';
      const first = readTag(pInner, 'First') || '';
      const full = first ? `${last}, ${first}` : last;
      if (full.trim()) persons.push(full.trim());
    }
    const corporate = readTag(sInner, 'Corporate');
    const author =
      persons.length > 0
        ? persons.every((p) => /[\u4e00-\u9fa5]/.test(p) && !p.includes(','))
          ? persons.join(', ')
          : persons.join('; ')
        : corporate || '佚名';

    const title = readTag(sInner, 'Title') || '';
    const year = readTag(sInner, 'Year') || '';
    const journal = readTag(sInner, 'JournalName');
    const conferenceName = readTag(sInner, 'ConferenceName');
    const publisher = readTag(sInner, 'Publisher');
    const city = readTag(sInner, 'City');
    const volume = readTag(sInner, 'Volume');
    const issue = readTag(sInner, 'Issue');
    const pages = readTag(sInner, 'Pages');
    const url = readTag(sInner, 'URL');
    const accessDate = readTag(sInner, 'YearAccessed');
    const standardNumber = readTag(sInner, 'StandardNumber');
    const doi = readTag(sInner, 'DOI');

    let sourceType: IDocCitationSource['sourceType'];
    if (ooxmlType === 'journalarticle') sourceType = 'journal';
    else if (ooxmlType === 'conferenceproceedings') sourceType = 'conference';
    else if (ooxmlType === 'internetsite') sourceType = 'online';
    else if (ooxmlType === 'standard') sourceType = 'standard';
    else if (ooxmlType === 'report') sourceType = 'report';
    else if (ooxmlType === 'patent') sourceType = 'patent';
    else if (ooxmlType === 'book') sourceType = 'book';

    sources.push({
      id,
      ...(tag ? { tag } : {}),
      author,
      title,
      year,
      ...(sourceType ? { sourceType } : {}),
      ...(journal ? { journal } : {}),
      ...(conferenceName ? { conferenceName } : {}),
      ...(publisher ? { publisher } : {}),
      ...(city ? { city } : {}),
      ...(volume ? { volume } : {}),
      ...(issue ? { issue } : {}),
      ...(pages ? { pages } : {}),
      ...(url ? { url } : {}),
      ...(accessDate ? { accessDate } : {}),
      ...(standardNumber ? { standardNumber } : {}),
      ...(doi ? { doi } : {}),
    });
  }

  return { ...(style ? { style } : {}), sources };
}

export function exportDocxBytes(
  rawSnapshot: IDocumentData,
  dataOrOptions?: Record<string, unknown> | IDocxExportOptions,
  explicitExportOptions?: IDocxExportOptions
): Uint8Array {
  const { data, exportOptions } = resolveDocxExportArgs(dataOrOptions, explicitExportOptions);
  const evaluatedSnapshot = evaluateDocTableFormulas(
    data ? fillDatasetIntoDocSnapshot(rawSnapshot, data) : rawSnapshot
  );
  // Materialize any standalone YUDAO_DOCS_MINI_SHEETS entries that do not yet have a backing body table
  let workingSnapshotWithMiniSheets = evaluatedSnapshot;
  const rawMetaForSheets = readDocTemplateMetadataFromSnapshot(evaluatedSnapshot);
  if (rawMetaForSheets.miniSheets && Object.keys(rawMetaForSheets.miniSheets).length > 0) {
    const existingTblIds = new Set((evaluatedSnapshot.body?.tables ?? []).map((t) => t.tableId));
    for (const ms of Object.values(rawMetaForSheets.miniSheets)) {
      if (!ms) continue;
      const expectedTblId = ms.tableId || `tbl_ms_${ms.id}`;
      if (!existingTblIds.has(expectedTblId)) {
        const ins = insertDocMiniSheetInSnapshot(
          workingSnapshotWithMiniSheets,
          { ...ms, tableId: expectedTblId },
          ms.anchorIndex
        );
        workingSnapshotWithMiniSheets = ins.snapshot;
        existingTblIds.add(ins.miniSheet.tableId!);
      }
    }
  }
  const snapshot: IDocumentData =
    Object.keys(workingSnapshotWithMiniSheets.drawings ?? {}).length === 0 &&
    (workingSnapshotWithMiniSheets.resources ?? []).some((r) => r.name === 'DOC_DRAWING_PLUGIN')
      ? (normalizeDocDrawingsAndPluginResource({
          ...workingSnapshotWithMiniSheets,
          resources: workingSnapshotWithMiniSheets.resources
            ? [...workingSnapshotWithMiniSheets.resources]
            : undefined,
        }) as IDocumentData)
      : workingSnapshotWithMiniSheets;
  const body: IDocumentBody = snapshot.body ?? {
    dataStream: '\r\n',
    paragraphs: [{ startIndex: 0, paragraphId: 'p0' }],
  };

  const relEntries: Array<{ id: string; type: string; target: string; targetMode?: 'External' }> = [
    {
      id: 'rIdStyles',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
      target: 'styles.xml',
    },
    {
      id: 'rIdNumbering',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
      target: 'numbering.xml',
    },
  ];
  const extraZipFiles: IZipEntryInput[] = [];
  const imageExts = new Map<string, string>();
  const drawingXmlByOffset = new Map<number, string>();
  const hyperlinkRelByUrl = new Map<string, string>();
  let linkSeq = 1;
  const allocateHyperlinkRel = (url: string): string => {
    const existing = hyperlinkRelByUrl.get(url);
    if (existing) return existing;
    const rId = `rIdLink${linkSeq++}`;
    hyperlinkRelByUrl.set(url, rId);
    relEntries.push({
      id: rId,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
      target: escapeXml(url),
      targetMode: 'External',
    });
    return rId;
  };

  // Prepare footnotes & endnotes (`word/footnotes.xml` + `word/endnotes.xml`)
  const allNotes = Object.values(snapshot.notes ?? {});
  const footnoteList = allNotes.filter((n) => n && n.type !== 'endnote' && n.body);
  const endnoteList = allNotes.filter((n) => n && n.type === 'endnote' && n.body);
  const fnOoxmlIdMap = new Map<string, number>();
  const enOoxmlIdMap = new Map<string, number>();
  const referencedNoteIds = new Set<string>();

  footnoteList.forEach((n, idx) => {
    fnOoxmlIdMap.set(n.noteId, idx + 1);
  });
  endnoteList.forEach((n, idx) => {
    enOoxmlIdMap.set(n.noteId, idx + 1);
  });

  const exportMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  const liveChartsForExport = listLiveDocCharts(snapshot);
  const liveChartsById = new Map<string, IDocEmbeddedChart & { id: string }>();
  for (const ch of liveChartsForExport) {
    liveChartsById.set(ch.id, ch);
  }
  for (const [cid, ch] of Object.entries(exportMeta.docCharts ?? {})) {
    if (!liveChartsById.has(cid)) {
      liveChartsById.set(cid, { ...ch, id: cid });
    }
  }
  const emittedChartIds = new Set<string>();
  const chartContentTypeOverrides: string[] = [];
  let chartSeq = 1;

  const liveSmartArtsForExport = listLiveSmartArts(snapshot);
  const liveSmartArtsById = new Map<string, IDocSmartArtSpec & { id: string }>();
  for (const sa of liveSmartArtsForExport) {
    liveSmartArtsById.set(sa.id, sa);
  }
  for (const [sid, sa] of Object.entries(exportMeta.smartArts ?? {})) {
    if (!liveSmartArtsById.has(sid)) {
      liveSmartArtsById.set(sid, { ...sa, id: sid });
    }
  }
  const emittedSmartArtIds = new Set<string>();

  // Collect inline images, native OOXML charts, & note customBlocks from `body.customBlocks` + `snapshot.drawings`
  let imgSeq = 1;
  for (const block of body.customBlocks ?? []) {
    if ((block.noteType === 'footnote' || block.noteType === 'endnote') && block.noteId) {
      referencedNoteIds.add(block.noteId);
      if (block.noteType === 'endnote') {
        const wId = enOoxmlIdMap.get(block.noteId) ?? 1;
        drawingXmlByOffset.set(
          block.startIndex,
          `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="${wId}"/></w:r>`
        );
      } else {
        const wId = fnOoxmlIdMap.get(block.noteId) ?? 1;
        drawingXmlByOffset.set(
          block.startIndex,
          `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${wId}"/></w:r>`
        );
      }
      continue;
    }

    const chartSpec = liveChartsById.get(block.blockId);
    if (chartSpec) {
      const drawing = (snapshot.drawings as Record<string, any> | undefined)?.[block.blockId];
      const wPt = chartSpec.width ?? drawing?.docTransform?.size?.width ?? 360;
      const hPt = chartSpec.height ?? drawing?.docTransform?.size?.height ?? 220;
      const rIdChart = `rIdChart${chartSeq}`;
      const chartTarget = `charts/chart${chartSeq}.xml`;
      relEntries.push({
        id: rIdChart,
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
        target: chartTarget,
      });
      extraZipFiles.push({
        name: `word/${chartTarget}`,
        content: buildOoxmlChartSpaceXml(chartSpec),
      });
      chartContentTypeOverrides.push(
        `\n  <Override PartName="/word/${chartTarget}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`
      );
      drawingXmlByOffset.set(
        block.startIndex,
        buildInlineOoxmlChartDrawingXml(
          rIdChart,
          500 + chartSeq,
          wPt,
          hPt,
          block.blockId,
          chartSpec.title
        )
      );
      emittedChartIds.add(block.blockId);
      chartSeq++;
      continue;
    }

    const drawing = (snapshot.drawings as Record<string, any> | undefined)?.[block.blockId];
    const smartArtSpec = liveSmartArtsById.get(block.blockId);
    const renderedSmartArtFallback =
      smartArtSpec && !(drawing?.source || drawing?.imageSource)
        ? renderSmartArtToSvgDataUri(smartArtSpec)
        : undefined;
    const source =
      drawing?.source || drawing?.imageSource || renderedSmartArtFallback?.dataUri;
    if (typeof source === 'string' && source.startsWith('data:image/')) {
      const decoded = decodeDataUriImage(source);
      if (decoded) {
        let mediaBytes = decoded.bytes;
        if (smartArtSpec && decoded.ext === 'svg') {
          const svgStr = new TextDecoder().decode(decoded.bytes);
          const marker = `<!-- yudao-smartart:${encodeURIComponent(JSON.stringify(smartArtSpec))} -->`;
          const injectedSvg = svgStr.includes('yudao-smartart:')
            ? svgStr
            : svgStr.replace(/<\/svg>\s*$/i, `${marker}</svg>`);
          mediaBytes = new TextEncoder().encode(injectedSvg);
          emittedSmartArtIds.add(block.blockId);
        } else if (smartArtSpec) {
          emittedSmartArtIds.add(block.blockId);
        }
        const rId = `rIdImg${imgSeq}`;
        const mediaName = `media/image${imgSeq}.${decoded.ext}`;
        const wPt =
          drawing?.docTransform?.size?.width ??
          renderedSmartArtFallback?.widthPt ??
          140;
        const hPt =
          drawing?.docTransform?.size?.height ??
          renderedSmartArtFallback?.heightPt ??
          90;
        const drwTransform =
          exportMeta.imageTransforms?.[block.blockId] ??
          (drawing?.yudaoTransform as IDocImageTransformSpec | undefined);
        relEntries.push({
          id: rId,
          type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
          target: mediaName,
        });
        extraZipFiles.push({
          name: `word/${mediaName}`,
          content: mediaBytes,
        });
        imageExts.set(decoded.ext, decoded.mime);
        const baseDrawingXml = buildInlineImageDrawingXml(
          rId,
          imgSeq,
          wPt,
          hPt,
          block.blockId,
          drwTransform,
          drawing
        );
        const embedSpec = exportMeta.embedBlocks?.[block.blockId];
        if (embedSpec?.url) {
          const rIdLink = `rIdEmbedLink${imgSeq}`;
          relEntries.push({
            id: rIdLink,
            type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
            target: escapeXml(sanitizeDocEmbedUrl(embedSpec.url)),
            targetMode: 'External',
          });
          drawingXmlByOffset.set(
            block.startIndex,
            `<w:hyperlink r:id="${rIdLink}">${baseDrawingXml}</w:hyperlink>`
          );
        } else {
          drawingXmlByOffset.set(block.startIndex, baseDrawingXml);
        }
        imgSeq++;
      }
    }
  }

  // Optional Multi-Header & Multi-Footer parts (`default`, `first`, `even`)
  let sectHeaderFooterRefs = '';
  let contentTypeOverrides = `
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>${chartContentTypeOverrides.join('')}`;

  const docStyle = snapshot.documentStyle;
  const firstSectionBreak = body.sectionBreaks?.[body.sectionBreaks.length - 1];

  const resolveStorySlots = <T extends { body?: IDocumentBody }>(
    map: Record<string, T> | undefined,
    explicitIds: { default?: string; first?: string; even?: string }
  ): Array<{ slot: 'default' | 'first' | 'even'; entry: T }> => {
    if (!map) return [];
    const usedKeys = new Set<string>();
    const resolved: Partial<Record<'default' | 'first' | 'even', T>> = {};

    for (const slot of ['default', 'first', 'even'] as const) {
      const id = explicitIds[slot];
      if (id && map[id]?.body) {
        resolved[slot] = map[id];
        usedKeys.add(id);
      }
    }

    for (const [key, entry] of Object.entries(map)) {
      if (usedKeys.has(key) || !entry?.body) continue;
      const lower = key.toLowerCase();
      if (!resolved.first && lower.includes('first')) {
        resolved.first = entry;
        usedKeys.add(key);
      } else if (!resolved.even && lower.includes('even')) {
        resolved.even = entry;
        usedKeys.add(key);
      } else if (!resolved.default) {
        resolved.default = entry;
        usedKeys.add(key);
      } else if (!resolved.first) {
        resolved.first = entry;
        usedKeys.add(key);
      } else if (!resolved.even) {
        resolved.even = entry;
        usedKeys.add(key);
      }
    }

    const out: Array<{ slot: 'default' | 'first' | 'even'; entry: T }> = [];
    for (const slot of ['default', 'first', 'even'] as const) {
      if (resolved[slot]) out.push({ slot, entry: resolved[slot]! });
    }
    return out;
  };

  const resolvedHeaders = resolveStorySlots(snapshot.headers, {
    default: docStyle?.defaultHeaderId ?? firstSectionBreak?.defaultHeaderId,
    first: docStyle?.firstPageHeaderId ?? firstSectionBreak?.firstPageHeaderId,
    even: docStyle?.evenPageHeaderId ?? firstSectionBreak?.evenPageHeaderId,
  });

  const resolvedFooters = resolveStorySlots(snapshot.footers, {
    default: docStyle?.defaultFooterId ?? firstSectionBreak?.defaultFooterId,
    first: docStyle?.firstPageFooterId ?? firstSectionBreak?.firstPageFooterId,
    even: docStyle?.evenPageFooterId ?? firstSectionBreak?.evenPageFooterId,
  });

  const collectHfDrawings = (hfBody: IDocumentBody, relsFileTarget: string): Map<number, string> => {
    const hfDrawingMap = new Map<number, string>();
    const hfRels: string[] = [];
    for (const blk of hfBody.customBlocks ?? []) {
      const drw = (snapshot.drawings as Record<string, any> | undefined)?.[blk.blockId];
      const src = drw?.source || drw?.imageSource;
      if (typeof src === 'string' && src.startsWith('data:image/')) {
        const dec = decodeDataUriImage(src);
        if (dec) {
          const rId = `rIdHfImg${imgSeq}`;
          const mediaName = `media/image${imgSeq}.${dec.ext}`;
          const wPt = drw?.docTransform?.size?.width ?? 90;
          const hPt = drw?.docTransform?.size?.height ?? 36;
          const hfDrwTransform =
            exportMeta.imageTransforms?.[blk.blockId] ??
            (drw?.yudaoTransform as IDocImageTransformSpec | undefined);
          extraZipFiles.push({ name: `word/${mediaName}`, content: dec.bytes });
          imageExts.set(dec.ext, dec.mime);
          hfRels.push(
            `  <Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${mediaName}"/>`
          );
          hfDrawingMap.set(
            blk.startIndex,
            buildInlineImageDrawingXml(rId, imgSeq, wPt, hPt, blk.blockId, hfDrwTransform, drw)
          );
          imgSeq++;
        }
      }
    }
    if (hfRels.length > 0) {
      extraZipFiles.push({
        name: `word/_rels/${relsFileTarget}.rels`,
        content:
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n' +
          hfRels.join('\n') +
          '\n</Relationships>',
      });
    }
    return hfDrawingMap;
  };

  resolvedHeaders.forEach(({ slot, entry }, idx) => {
    const seq = idx + 1;
    const rId = `rIdHeader${seq}`;
    const target = `header${seq}.xml`;
    relEntries.push({
      id: rId,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
      target,
    });
    sectHeaderFooterRefs += `<w:headerReference w:type="${slot}" r:id="${rId}"/>`;
    contentTypeOverrides += `\n  <Override PartName="/word/${target}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`;
    const hfDrw = collectHfDrawings(entry.body!, target);
    const hdrBodyXml = serializeStoryBodyXml(snapshot, entry.body!, {
      drawingXmlByOffset: hfDrw,
      storyTableSource: (entry as any).tableSource,
    });
    extraZipFiles.push({
      name: `word/${target}`,
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">${hdrBodyXml}</w:hdr>`,
    });
  });

  resolvedFooters.forEach(({ slot, entry }, idx) => {
    const seq = idx + 1;
    const rId = `rIdFooter${seq}`;
    const target = `footer${seq}.xml`;
    relEntries.push({
      id: rId,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
      target,
    });
    sectHeaderFooterRefs += `<w:footerReference w:type="${slot}" r:id="${rId}"/>`;
    contentTypeOverrides += `\n  <Override PartName="/word/${target}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`;
    const hfDrw = collectHfDrawings(entry.body!, target);
    const ftrBodyXml = serializeStoryBodyXml(snapshot, entry.body!, {
      drawingXmlByOffset: hfDrw,
      storyTableSource: (entry as any).tableSource,
    });
    extraZipFiles.push({
      name: `word/${target}`,
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">${ftrBodyXml}</w:ftr>`,
    });
  });

  // Optional header image or text watermark (`imageWatermarkDataUrl` / `watermarkText` + `watermarkLayer`)
  const effWmLayer =
    exportOptions?.watermarkLayer ?? exportMeta.printConfig?.watermarkLayer ?? 'behind';
  const effWmWrap: DocImageWrapType = effWmLayer === 'front' ? 'inFrontOfText' : 'behindText';
  const wmDataUrl =
    exportOptions?.imageWatermarkDataUrl ?? exportMeta.printConfig?.imageWatermarkDataUrl;
  const wmTextVal = exportOptions?.watermarkText ?? exportMeta.printConfig?.watermarkText;
  if (wmDataUrl && wmDataUrl.startsWith('data:image/')) {
    const decodedWm = decodeDataUriImage(wmDataUrl);
    if (decodedWm && !resolvedHeaders.some((h) => h.slot === 'default')) {
      const wmMediaName = `media/watermark.${decodedWm.ext}`;
      extraZipFiles.push({
        name: `word/${wmMediaName}`,
        content: decodedWm.bytes,
      });
      imageExts.set(decodedWm.ext, decodedWm.mime);
      const rIdHdrWm = 'rIdHeaderWm';
      const hdrWmTarget = 'header_wm.xml';
      relEntries.push({
        id: rIdHdrWm,
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
        target: hdrWmTarget,
      });
      sectHeaderFooterRefs += `<w:headerReference w:type="default" r:id="${rIdHdrWm}"/>`;
      contentTypeOverrides += `\n  <Override PartName="/word/${hdrWmTarget}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`;
      extraZipFiles.push({
        name: 'word/_rels/header_wm.xml.rels',
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n  <Relationship Id="rIdWmImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${wmMediaName}"/>\n</Relationships>`,
      });
      const wmDrawingXml = buildInlineImageDrawingXml(
        'rIdWmImg',
        999,
        320,
        220,
        'YudaoImageWatermark',
        { wrapType: effWmWrap, behindDoc: effWmLayer !== 'front' }
      );
      extraZipFiles.push({
        name: `word/${hdrWmTarget}`,
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p>${wmDrawingXml}</w:p></w:hdr>`,
      });
    }
  } else if (wmTextVal && !resolvedHeaders.some((h) => h.slot === 'default')) {
    const rIdHdrWm = 'rIdHeaderWm';
    const hdrWmTarget = 'header_wm.xml';
    const wmCol = escapeXml(exportMeta.printConfig?.watermarkColor || '#94A3B8');
    const wmOp = Math.max(0.04, Math.min(1, exportMeta.printConfig?.watermarkOpacity ?? 0.16));
    const wmFs = Math.max(14, exportMeta.printConfig?.watermarkFontSizePt ?? 28);
    const wmRot = exportMeta.printConfig?.watermarkRotationDeg ?? -28;
    const wmSvg = `<svg xmlns="http://www.w3.org/2000/svg" width="400" height="240" viewBox="0 0 400 240"><text x="200" y="130" text-anchor="middle" fill="${wmCol}" fill-opacity="${wmOp}" font-size="${wmFs}" font-weight="700" transform="rotate(${wmRot} 200 120)">${escapeXml(wmTextVal)}</text></svg>`;
    const wmSvgBytes = new TextEncoder().encode(wmSvg);
    const wmMediaName = 'media/watermark_text.svg';
    extraZipFiles.push({
      name: `word/${wmMediaName}`,
      content: wmSvgBytes,
    });
    imageExts.set('svg', 'image/svg+xml');
    relEntries.push({
      id: rIdHdrWm,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
      target: hdrWmTarget,
    });
    sectHeaderFooterRefs += `<w:headerReference w:type="default" r:id="${rIdHdrWm}"/>`;
    contentTypeOverrides += `\n  <Override PartName="/word/${hdrWmTarget}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`;
    extraZipFiles.push({
      name: 'word/_rels/header_wm.xml.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n  <Relationship Id="rIdWmImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${wmMediaName}"/>\n</Relationships>`,
    });
    const wmDrawingXml = buildInlineImageDrawingXml(
      'rIdWmImg',
      999,
      360,
      220,
      'YudaoTextWatermark',
      { wrapType: effWmWrap, behindDoc: effWmLayer !== 'front' }
    );
    extraZipFiles.push({
      name: `word/${hdrWmTarget}`,
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p>${wmDrawingXml}</w:p></w:hdr>`,
    });
  }

  const explicitUseFirstHf =
    docStyle?.useFirstPageHeaderFooter ?? firstSectionBreak?.useFirstPageHeaderFooter;
  const hasFirstPageHf =
    explicitUseFirstHf === BooleanNumber.TRUE ||
    (explicitUseFirstHf === undefined &&
      (resolvedHeaders.some((h) => h.slot === 'first') ||
        resolvedFooters.some((f) => f.slot === 'first')));

  const explicitEvenOdd =
    docStyle?.evenAndOddHeaders ?? firstSectionBreak?.evenAndOddHeaders;
  const hasEvenPageHf =
    explicitEvenOdd === BooleanNumber.TRUE ||
    (explicitEvenOdd === undefined &&
      (resolvedHeaders.some((h) => h.slot === 'even') ||
        resolvedFooters.some((f) => f.slot === 'even')));

  const liveDocFields = listDocFields(snapshot);
  const liveIndexEntries = listDocIndexEntries(snapshot);
  const hasTocField = Boolean(
    (body.customRanges ?? []).some(
      (r) =>
        (r.properties as any)?.yudaoBlockKind === 'toc' ||
        (r.properties as any)?.yudaoBlockKind === 'termIndex'
    )
  );
  const hasTableFormulaField = Boolean(
    (body.customRanges ?? []).some(
      (r) =>
        (r.properties as any)?.yudaoBlockKind === 'tableFormulaField' ||
        (r.properties as any)?.yudaoBlockKind === 'inlineFormula'
    )
  );
  const wantUpdateFields =
    liveDocFields.length > 0 ||
    liveIndexEntries.length > 0 ||
    hasTocField ||
    hasTableFormulaField;
  const wantAutoHyphenation = Boolean(exportMeta.printConfig?.autoHyphenation);
  const pgBorderAndGutterExport = getDocPageBorderAndGutterFromSnapshot(snapshot);
  const wantGutterAtTop =
    pgBorderAndGutterExport.gutterPosition === 'top' ||
    exportMeta.printConfig?.gutterPosition === 'top';
  const fnSettings = exportMeta.noteSettings?.footnote;
  const enSettings = exportMeta.noteSettings?.endnote;
  const mapNoteFmtOoxml = (fmt?: DocNoteNumberFormat) =>
    fmt === 'lowerRoman' ? 'lowerRoman' : fmt === 'circled' ? 'chicago' : 'decimal';

  if (
    hasEvenPageHf ||
    wantAutoHyphenation ||
    wantGutterAtTop ||
    fnSettings ||
    enSettings ||
    wantUpdateFields
  ) {
    relEntries.push({
      id: 'rIdSettings',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
      target: 'settings.xml',
    });
    contentTypeOverrides += `\n  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`;
    const fnPrXml = fnSettings
      ? `  <w:footnotePr><w:numFmt w:val="${mapNoteFmtOoxml(fnSettings.numberFormat)}"/><w:numStart w:val="${fnSettings.startAt}"/><w:numRestart w:val="${fnSettings.restartRule}"/></w:footnotePr>`
      : '';
    const enPrXml = enSettings
      ? `  <w:endnotePr><w:numFmt w:val="${mapNoteFmtOoxml(enSettings.numberFormat)}"/><w:numStart w:val="${enSettings.startAt}"/><w:numRestart w:val="${enSettings.restartRule}"/></w:endnotePr>`
      : '';
    const settingsInner = [
      hasEvenPageHf ? '  <w:evenAndOddHeaders/>' : '',
      wantAutoHyphenation ? '  <w:autoHyphenation/>' : '',
      wantGutterAtTop ? '  <w:gutterAtTop/>' : '',
      wantUpdateFields ? '  <w:updateFields w:val="true"/>' : '',
      fnPrXml,
      enPrXml,
    ]
      .filter(Boolean)
      .join('\n');
    extraZipFiles.push({
      name: 'word/settings.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n${settingsInner}\n</w:settings>`,
    });
  }

  // Serialize Footnotes & Endnotes parts
  if (footnoteList.length > 0) {
    relEntries.push({
      id: 'rIdFootnotes',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
      target: 'footnotes.xml',
    });
    contentTypeOverrides += `\n  <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`;
    const fnItemsXml = footnoteList
      .map((n, idx) => {
        const wId = idx + 1;
        const inner = serializeStoryBodyXml(snapshot, n.body);
        return `  <w:footnote w:id="${wId}">${inner}</w:footnote>`;
      })
      .join('\n');
    extraZipFiles.push({
      name: 'word/footnotes.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>\n  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>\n${fnItemsXml}\n</w:footnotes>`,
    });
  }

  if (endnoteList.length > 0) {
    relEntries.push({
      id: 'rIdEndnotes',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
      target: 'endnotes.xml',
    });
    contentTypeOverrides += `\n  <Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>`;
    const enItemsXml = endnoteList
      .map((n, idx) => {
        const wId = idx + 1;
        const inner = serializeStoryBodyXml(snapshot, n.body);
        return `  <w:endnote w:id="${wId}">${inner}</w:endnote>`;
      })
      .join('\n');
    extraZipFiles.push({
      name: 'word/endnotes.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n  <w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>\n  <w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>\n${enItemsXml}\n</w:endnotes>`,
    });
  }

  // Collect pending track-changes revisions & rich block metadata from `YUDAO_DOCS_TEMPLATE_RESOURCE`
  const templateMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  const liveComments = listDocCommentsFromSnapshot(snapshot).map((c, idx) => ({
    ...c,
    ooxmlId: idx + 1,
  }));
  if (liveComments.length > 0) {
    relEntries.push({
      id: 'rIdComments',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
      target: 'comments.xml',
    });
    contentTypeOverrides += `\n  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>`;
    const commentsItemsXml = liveComments
      .map((c) => {
        const initials = escapeXml(c.initials || computeAuthorInitials(c.author));
        const doneAttr = c.resolved ? ' w15:done="1"' : '';
        const mainParasXml = (c.content || '')
          .split(/\r?\n/)
          .map(
            (ln) => `<w:p><w:r><w:t xml:space="preserve">${escapeXml(ln)}</w:t></w:r></w:p>`
          )
          .join('');
        const replyParasXml = (c.replies ?? [])
          .map(
            (rep) =>
              `<w:p w:yudaoReplyId="${escapeXml(rep.id)}" w:yudaoReplyAuthor="${escapeXml(rep.author)}" w:yudaoReplyDate="${escapeXml(rep.createdAt)}" w:yudaoReplyInitials="${escapeXml(rep.initials || computeAuthorInitials(rep.author))}"><w:r><w:t xml:space="preserve">${escapeXml(rep.content)}</w:t></w:r></w:p>`
          )
          .join('');
        return `  <w:comment w:id="${c.ooxmlId}" w:author="${escapeXml(c.author)}" w:date="${escapeXml(c.createdAt)}" w:initials="${initials}"${doneAttr}>${mainParasXml}${replyParasXml}</w:comment>`;
      })
      .join('\n');
    extraZipFiles.push({
      name: 'word/comments.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">\n${commentsItemsXml}\n</w:comments>`,
    });
  }
  const pendingRevisions = (templateMeta.revisions ?? [])
    .filter((r) => r.status === 'pending' && r.endIndex > r.startIndex)
    .map((r, idx) => ({ ...r, ooxmlId: idx + 1 }));
  const liveCallouts = listDocCallouts(snapshot);
  const liveQuotes = listDocQuotes(snapshot);
  const liveBookmarks = listDocBookmarks(snapshot).map((bm, idx) => ({ ...bm, ooxmlId: idx + 1 }));
  const liveLatexArr = listLiveLatexFormulas(snapshot);
  const liveChartsArr = listLiveDocCharts(snapshot);
  const liveShapesArr = listLiveDocShapes(snapshot);
  const liveInlineFormulas = listDocInlineFormulas(snapshot);
  const liveMiniSheetsArr = listDocMiniSheets(snapshot);
  const miniSheetsByTableId = new Map<string, IDocMiniSheet>();
  for (const ms of liveMiniSheetsArr) {
    if (ms.tableId) {
      miniSheetsByTableId.set(ms.tableId, ms);
    }
  }
  const serializedMiniSheetsMap =
    liveMiniSheetsArr.length > 0
      ? Object.fromEntries(liveMiniSheetsArr.map((ms) => [ms.id, ms]))
      : templateMeta.miniSheets;
  const liveSmartArtsArr = Array.from(liveSmartArtsById.values());
  const liveCaptions = listDocCaptions(snapshot);
  const liveCrossRefs = listDocCrossRefs(snapshot);
  const liveCitations = listDocCitations(snapshot);
  const effLnCfg = getDocLineNumberingFromSnapshot(snapshot);

  const serializedLatexMap =
    liveLatexArr.length > 0
      ? Object.fromEntries(liveLatexArr.map((f) => [f.id, f]))
      : templateMeta.latexFormulas;
  const serializedChartMap =
    liveChartsArr.length > 0
      ? Object.fromEntries(liveChartsArr.map((c) => [c.id, c]))
      : templateMeta.docCharts;
  const serializedShapeMap =
    liveShapesArr.length > 0
      ? Object.fromEntries(liveShapesArr.map((s) => [s.id, s]))
      : templateMeta.docShapes;
  const serializedSmartArtMap =
    liveSmartArtsArr.length > 0
      ? Object.fromEntries(liveSmartArtsArr.map((sa) => [sa.id, sa]))
      : templateMeta.smartArts;
  const serializedInlineFmlMap =
    liveInlineFormulas.length > 0
      ? Object.fromEntries(liveInlineFormulas.map((f) => [f.id, f]))
      : templateMeta.inlineFormulas;
  const serializedFieldsMap =
    liveDocFields.length > 0
      ? Object.fromEntries(liveDocFields.map((f) => [f.id, f]))
      : templateMeta.docFields;

  const liveAreas = getDocAreasFromSnapshot(snapshot);
  const liveMainBadge = getDocMainBadgeFromSnapshot(snapshot);
  const liveLabelBadgesArr = getDocLabelBadgesFromSnapshot(snapshot);
  const liveStyledSepsArr = getStyledSeparatorsFromSnapshot(snapshot);
  const liveEmbedBlocksArr = getDocEmbedBlocksFromSnapshot(snapshot);
  const serializedLabelBadgesMap =
    liveLabelBadgesArr.length > 0
      ? Object.fromEntries(liveLabelBadgesArr.map((b) => [b.id, b]))
      : templateMeta.labelBadges;
  const serializedStyledSepsMap =
    liveStyledSepsArr.length > 0
      ? Object.fromEntries(liveStyledSepsArr.map((s) => [s.id, s]))
      : templateMeta.styledSeparators;
  const serializedEmbedBlocksMap =
    liveEmbedBlocksArr.length > 0
      ? Object.fromEntries(liveEmbedBlocksArr.map((e) => [e.id, e]))
      : templateMeta.embedBlocks;

  const liveSdtControls = listDocSdtControls(snapshot);
  const serializedSdtExtendedSpecs: NonNullable<typeof templateMeta.sdtExtendedSpecs> = {};
  for (const ctrl of liveSdtControls) {
    if (
      ctrl.kind === 'cascader' ||
      ctrl.kind === 'checkbox' ||
      ctrl.kind === 'radio' ||
      ctrl.kind === 'multiSelect' ||
      ctrl.kind === 'number' ||
      ctrl.kind === 'dateRange' ||
      ctrl.kind === 'picture' ||
      ctrl.kind === 'group' ||
      ctrl.kind === 'signature' ||
      ctrl.segmentId ||
      ctrl.conceptId ||
      ctrl.deletable !== undefined ||
      ctrl.cascaderOptions?.length ||
      ctrl.cascaderSeparator !== undefined ||
      ctrl.visualChrome !== undefined ||
      ctrl.prefix !== undefined ||
      ctrl.postfix !== undefined ||
      ctrl.preText !== undefined ||
      ctrl.postText !== undefined ||
      ctrl.minWidthPt !== undefined ||
      ctrl.underlineBlank !== undefined ||
      ctrl.pasteDisabled !== undefined ||
      ctrl.hint !== undefined ||
      ctrl.calculatorEnabled !== undefined ||
      ctrl.checkboxMarkType !== undefined ||
      ctrl.layoutDirection !== undefined ||
      ctrl.options?.length
    ) {
      serializedSdtExtendedSpecs[ctrl.id] = {
        id: ctrl.id,
        tag: ctrl.tag,
        kind: ctrl.kind,
        ...(ctrl.segmentId ? { segmentId: ctrl.segmentId } : {}),
        ...(ctrl.conceptId ? { conceptId: ctrl.conceptId } : {}),
        ...(ctrl.deletable !== undefined ? { deletable: ctrl.deletable } : {}),
        ...(ctrl.cascaderOptions?.length ? { cascaderOptions: ctrl.cascaderOptions } : {}),
        ...(ctrl.cascaderSeparator !== undefined
          ? { cascaderSeparator: ctrl.cascaderSeparator }
          : {}),
        ...(ctrl.options?.length ? { options: ctrl.options } : {}),
        ...(ctrl.checkboxMarkType ? { checkboxMarkType: ctrl.checkboxMarkType } : {}),
        ...(ctrl.layoutDirection ? { layoutDirection: ctrl.layoutDirection } : {}),
        ...(ctrl.visualChrome ? { visualChrome: ctrl.visualChrome } : {}),
        ...(ctrl.prefix !== undefined ? { prefix: ctrl.prefix } : {}),
        ...(ctrl.postfix !== undefined ? { postfix: ctrl.postfix } : {}),
        ...(ctrl.preText !== undefined ? { preText: ctrl.preText } : {}),
        ...(ctrl.postText !== undefined ? { postText: ctrl.postText } : {}),
        ...(ctrl.minWidthPt !== undefined ? { minWidthPt: ctrl.minWidthPt } : {}),
        ...(ctrl.underlineBlank !== undefined ? { underlineBlank: ctrl.underlineBlank } : {}),
        ...(ctrl.pasteDisabled !== undefined ? { pasteDisabled: ctrl.pasteDisabled } : {}),
        ...(ctrl.hint !== undefined ? { hint: ctrl.hint } : {}),
        ...(ctrl.calculatorEnabled !== undefined
          ? { calculatorEnabled: ctrl.calculatorEnabled }
          : {}),
        sdtValue: ctrl.showingPlaceholder ? '' : ctrl.value,
      };
    }
  }

  // Build dynamic list `numId` mapping (`word/numbering.xml`) across all listIds in `snapshot`
  const listNumIdMap = new Map<string, number>();
  const distinctLists: Array<{
    listId: string;
    numId: number;
    abstractNumId: number;
    glyphType: DocListGlyphType;
    levels?: Record<number, DocListGlyphType>;
  }> = [];
  let nextNumId = 3; // 1 = default bullet, 2 = default decimal
  for (const p of body.paragraphs ?? []) {
    const lid = p.bullet?.listId;
    if (!lid || listNumIdMap.has(lid)) continue;
    const assignedNumId = nextNumId++;
    listNumIdMap.set(lid, assignedNumId);
    const def = templateMeta.listDefinitions?.[lid];
    const gType = resolveListIdGlyphType(
      lid,
      Number(p.bullet?.nestingLevel ?? 0),
      templateMeta.listDefinitions,
      p.bullet?.listType
    );
    distinctLists.push({
      listId: lid,
      numId: assignedNumId,
      abstractNumId: assignedNumId - 1,
      glyphType: def?.glyphType ?? gType,
      levels: def?.levels,
    });
  }

  if (
    (templateMeta.medicalFormulas && Object.keys(templateMeta.medicalFormulas).length > 0) ||
    (templateMeta.barcodeBlocks && Object.keys(templateMeta.barcodeBlocks).length > 0) ||
    Boolean(templateMeta.codeBlocks?.length) ||
    Boolean(templateMeta.activeRole) ||
    liveCallouts.length > 0 ||
    liveQuotes.length > 0 ||
    liveBookmarks.length > 0 ||
    Boolean(serializedLatexMap && Object.keys(serializedLatexMap).length > 0) ||
    Boolean(serializedChartMap && Object.keys(serializedChartMap).length > 0) ||
    Boolean(serializedShapeMap && Object.keys(serializedShapeMap).length > 0) ||
    Boolean(serializedSmartArtMap && Object.keys(serializedSmartArtMap).length > 0) ||
    Boolean(serializedInlineFmlMap && Object.keys(serializedInlineFmlMap).length > 0) ||
    Boolean(serializedFieldsMap && Object.keys(serializedFieldsMap).length > 0) ||
    Boolean(templateMeta.tableRowLoops && Object.keys(templateMeta.tableRowLoops).length > 0) ||
    Boolean(templateMeta.tableRepeatHeaders && Object.keys(templateMeta.tableRepeatHeaders).length > 0) ||
    Boolean(templateMeta.repeatingSections && Object.keys(templateMeta.repeatingSections).length > 0) ||
    Boolean(templateMeta.tocConfig) ||
    Boolean(templateMeta.imageTransforms && Object.keys(templateMeta.imageTransforms).length > 0) ||
    Boolean(templateMeta.printConfig && Object.keys(templateMeta.printConfig).length > 0) ||
    Boolean(effLnCfg.enabled || templateMeta.lineNumbering) ||
    Boolean(templateMeta.columnGroupConfig) ||
    liveCaptions.length > 0 ||
    liveCrossRefs.length > 0 ||
    liveCitations.length > 0 ||
    Boolean(templateMeta.citationStyle) ||
    liveIndexEntries.length > 0 ||
    Boolean(templateMeta.termIndexConfig) ||
    Boolean(templateMeta.buildingBlocks?.length) ||
    liveAreas.length > 0 ||
    Boolean(liveMainBadge) ||
    Boolean(serializedLabelBadgesMap && Object.keys(serializedLabelBadgesMap).length > 0) ||
    Boolean(templateMeta.cascadeRules?.length) ||
    Boolean(templateMeta.cascadeBaselines && Object.keys(templateMeta.cascadeBaselines).length > 0) ||
    Boolean(serializedStyledSepsMap && Object.keys(serializedStyledSepsMap).length > 0) ||
    Boolean(serializedEmbedBlocksMap && Object.keys(serializedEmbedBlocksMap).length > 0) ||
    Boolean(templateMeta.macros && Object.keys(templateMeta.macros).length > 0) ||
    Boolean(templateMeta.graffitiStrokes?.length) ||
    Boolean(templateMeta.noteSettings) ||
    Boolean(templateMeta.company) ||
    Boolean(templateMeta.customProperties && Object.keys(templateMeta.customProperties).length > 0) ||
    Boolean(templateMeta.copyPastePolicy) ||
    Boolean(templateMeta.sectionOrientations && Object.keys(templateMeta.sectionOrientations).length > 0) ||
    Boolean(templateMeta.paragraphDirections && Object.keys(templateMeta.paragraphDirections).length > 0) ||
    Boolean(templateMeta.tableDirections && Object.keys(templateMeta.tableDirections).length > 0) ||
    Boolean(templateMeta.tableBorderPresets && Object.keys(templateMeta.tableBorderPresets).length > 0) ||
    Boolean(templateMeta.tableCellProperties && Object.keys(templateMeta.tableCellProperties).length > 0) ||
    Boolean(templateMeta.listDefinitions && Object.keys(templateMeta.listDefinitions).length > 0) ||
    Boolean(templateMeta.listParagraphChecks && Object.keys(templateMeta.listParagraphChecks).length > 0) ||
    liveComments.length > 0 ||
    Boolean(templateMeta.titleProperties && Object.keys(templateMeta.titleProperties).length > 0) ||
    Boolean(serializedMiniSheetsMap && Object.keys(serializedMiniSheetsMap).length > 0) ||
    Object.keys(serializedSdtExtendedSpecs).length > 0
  ) {
    extraZipFiles.push({
      name: 'docProps/yudao-meta.json',
      content: JSON.stringify({
        medicalFormulas: templateMeta.medicalFormulas,
        barcodeBlocks: templateMeta.barcodeBlocks,
        codeBlocks: templateMeta.codeBlocks,
        activeRole: templateMeta.activeRole,
        callouts: liveCallouts,
        quotes: liveQuotes,
        bookmarks: liveBookmarks.map(({ ooxmlId: _oid, ...rest }) => rest),
        comments: liveComments.map(({ ooxmlId: _cid, ...rest }) => rest),
        titleProperties: templateMeta.titleProperties,
        tableOrder: (body.tables ?? []).map((t) => t.tableId),
        latexFormulas: serializedLatexMap,
        docCharts: serializedChartMap,
        docShapes: serializedShapeMap,
        smartArts: serializedSmartArtMap,
        inlineFormulas: serializedInlineFmlMap,
        docFields: serializedFieldsMap,
        captions: liveCaptions,
        crossRefs: liveCrossRefs,
        citationSources: liveCitations,
        citationStyle: templateMeta.citationStyle,
        indexEntries: liveIndexEntries,
        termIndexConfig: templateMeta.termIndexConfig,
        buildingBlocks: templateMeta.buildingBlocks,
        imageTransforms: templateMeta.imageTransforms,
        printConfig: templateMeta.printConfig,
        lineNumbering: templateMeta.lineNumbering ?? (effLnCfg.enabled ? effLnCfg : undefined),
        columnGroupConfig: templateMeta.columnGroupConfig,
        tableRowLoops: templateMeta.tableRowLoops,
        tableRepeatHeaders: templateMeta.tableRepeatHeaders,
        repeatingSections: templateMeta.repeatingSections,
        tocConfig: templateMeta.tocConfig,
        docAreas: liveAreas,
        mainBadge: liveMainBadge,
        labelBadges: serializedLabelBadgesMap,
        cascadeRules: templateMeta.cascadeRules,
        cascadeBaselines: templateMeta.cascadeBaselines,
        cascadeHeadingBaselines: templateMeta.cascadeHeadingBaselines,
        styledSeparators: serializedStyledSepsMap,
        embedBlocks: serializedEmbedBlocksMap,
        macros: templateMeta.macros,
        graffitiStrokes: templateMeta.graffitiStrokes,
        sdtExtendedSpecs: serializedSdtExtendedSpecs,
        noteSettings: templateMeta.noteSettings,
        company: templateMeta.company,
        customProperties: templateMeta.customProperties,
        copyPastePolicy: templateMeta.copyPastePolicy,
        sectionOrientations: templateMeta.sectionOrientations,
        paragraphDirections: templateMeta.paragraphDirections,
        tableDirections: templateMeta.tableDirections,
        tableBorderPresets: templateMeta.tableBorderPresets,
        tableCellProperties: templateMeta.tableCellProperties,
        listDefinitions: templateMeta.listDefinitions,
        listParagraphChecks: templateMeta.listParagraphChecks,
        miniSheets: serializedMiniSheetsMap,
      }),
    });
  }

  let bodyBlocksXml = serializeStoryBodyXml(snapshot, body, {
    drawingXmlByOffset,
    pendingRevisions,
    fnOoxmlIdMap,
    enOoxmlIdMap,
    referencedNoteIds,
    codeBlocks: templateMeta.codeBlocks,
    bookmarks: liveBookmarks,
    emittedBmStarts: new Set<number>(),
    emittedBmEnds: new Set<number>(),
    comments: liveComments,
    emittedCommentStarts: new Set<number>(),
    emittedCommentEnds: new Set<number>(),
    allocateHyperlinkRel,
    callouts: liveCallouts,
    quotes: liveQuotes,
    listNumIdMap,
    miniSheetsByTableId,
  });

  // Emit standalone YUDAO_DOCS_CHARTS entries that were defined via resources without an inline `\b` customBlock
  for (const [chartId, chartSpec] of liveChartsById.entries()) {
    if (emittedChartIds.has(chartId)) continue;
    const wPt = chartSpec.width ?? 360;
    const hPt = chartSpec.height ?? 220;
    const rIdChart = `rIdChart${chartSeq}`;
    const chartTarget = `charts/chart${chartSeq}.xml`;
    relEntries.push({
      id: rIdChart,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
      target: chartTarget,
    });
    extraZipFiles.push({
      name: `word/${chartTarget}`,
      content: buildOoxmlChartSpaceXml(chartSpec),
    });
    contentTypeOverrides += `\n  <Override PartName="/word/${chartTarget}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`;
    const standaloneChartDrawingXml = buildInlineOoxmlChartDrawingXml(
      rIdChart,
      500 + chartSeq,
      wPt,
      hPt,
      chartId,
      chartSpec.title
    );
    bodyBlocksXml += `\n    <w:p>${standaloneChartDrawingXml}</w:p>`;
    emittedChartIds.add(chartId);
    chartSeq++;
  }

  // Emit standalone YUDAO_DOCS_SMARTART entries defined via resources without an inline `\b` customBlock
  for (const [saId, saSpec] of liveSmartArtsById.entries()) {
    if (emittedSmartArtIds.has(saId)) continue;
    const renderedSa = renderSmartArtToSvgDataUri(saSpec);
    const decodedSa = decodeDataUriImage(renderedSa.dataUri);
    if (!decodedSa) continue;
    const svgStr = new TextDecoder().decode(decodedSa.bytes);
    const marker = `<!-- yudao-smartart:${encodeURIComponent(JSON.stringify(saSpec))} -->`;
    const injectedSvg = svgStr.includes('yudao-smartart:')
      ? svgStr
      : svgStr.replace(/<\/svg>\s*$/i, `${marker}</svg>`);
    const rIdSa = `rIdImg${imgSeq}`;
    const mediaName = `media/image${imgSeq}.${decodedSa.ext}`;
    relEntries.push({
      id: rIdSa,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      target: mediaName,
    });
    extraZipFiles.push({
      name: `word/${mediaName}`,
      content: new TextEncoder().encode(injectedSvg),
    });
    imageExts.set(decodedSa.ext, decodedSa.mime);
    const saDrawingXml = buildInlineImageDrawingXml(
      rIdSa,
      imgSeq,
      renderedSa.widthPt,
      renderedSa.heightPt,
      saId
    );
    bodyBlocksXml += `\n    <w:p>${saDrawingXml}</w:p>`;
    emittedSmartArtIds.add(saId);
    imgSeq++;
  }

  // Append handwritten signature image (`signatureImageDataUrl`) at document sign-off when provided
  const sigDataUrl =
    exportOptions?.signatureImageDataUrl ?? templateMeta.printConfig?.signatureImageDataUrl;
  if (sigDataUrl && sigDataUrl.startsWith('data:image/')) {
    const decodedSig = decodeDataUriImage(sigDataUrl);
    if (decodedSig) {
      const sigMediaName = `media/signature.${decodedSig.ext}`;
      extraZipFiles.push({
        name: `word/${sigMediaName}`,
        content: decodedSig.bytes,
      });
      imageExts.set(decodedSig.ext, decodedSig.mime);
      relEntries.push({
        id: 'rIdSignatureImg',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        target: sigMediaName,
      });
      const sigDrawingXml = buildInlineImageDrawingXml(
        'rIdSignatureImg',
        998,
        120,
        48,
        'YudaoHandwrittenSignature'
      );
      bodyBlocksXml += `\n    <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t xml:space="preserve">签署人手写签名：</w:t></w:r>${sigDrawingXml}</w:p>`;
    }
  }

  // Ensure any unreferenced notes in `snapshot.notes` also emit explicit `<w:footnoteReference>` / `<w:endnoteReference>` in body
  const unreferencedNoteRuns: string[] = [];
  for (const fn of footnoteList) {
    if (!referencedNoteIds.has(fn.noteId)) {
      const wId = fnOoxmlIdMap.get(fn.noteId) ?? 1;
      unreferencedNoteRuns.push(
        `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${wId}"/></w:r>`
      );
    }
  }
  for (const en of endnoteList) {
    if (!referencedNoteIds.has(en.noteId)) {
      const wId = enOoxmlIdMap.get(en.noteId) ?? 1;
      unreferencedNoteRuns.push(
        `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="${wId}"/></w:r>`
      );
    }
  }
  if (unreferencedNoteRuns.length > 0) {
    const lastCloseP = bodyBlocksXml.lastIndexOf('</w:p>');
    if (lastCloseP >= 0) {
      bodyBlocksXml =
        bodyBlocksXml.slice(0, lastCloseP) +
        unreferencedNoteRuns.join('') +
        bodyBlocksXml.slice(lastCloseP);
    } else {
      bodyBlocksXml += `\n    <w:p>${unreferencedNoteRuns.join('')}</w:p>`;
    }
  }

  const trailingOrient = templateMeta.sectionOrientations?.__trailing__;
  const basePageWTw = Math.round((docStyle?.pageSize?.width ?? 595.28) * 20);
  const basePageHTw = Math.round((docStyle?.pageSize?.height ?? 841.89) * 20);
  const pageW =
    trailingOrient === 'landscape'
      ? Math.max(basePageWTw, basePageHTw)
      : trailingOrient === 'portrait'
        ? Math.min(basePageWTw, basePageHTw)
        : basePageWTw;
  const pageH =
    trailingOrient === 'landscape'
      ? Math.min(basePageWTw, basePageHTw)
      : trailingOrient === 'portrait'
        ? Math.max(basePageWTw, basePageHTw)
        : basePageHTw;
  const orientAttr = pageW > pageH ? ' w:orient="landscape"' : '';
  const marTop = Math.round((docStyle?.marginTop ?? firstSectionBreak?.marginTop ?? 56) * 20);
  const marBottom = Math.round(
    (docStyle?.marginBottom ?? firstSectionBreak?.marginBottom ?? 56) * 20
  );
  const marLeft = Math.round((docStyle?.marginLeft ?? firstSectionBreak?.marginLeft ?? 64) * 20);
  const marRight = Math.round((docStyle?.marginRight ?? firstSectionBreak?.marginRight ?? 64) * 20);
  const marHeader = Math.round(
    (docStyle?.marginHeader ?? firstSectionBreak?.marginHeader ?? 36) * 20
  );
  const marFooter = Math.round(
    (docStyle?.marginFooter ?? firstSectionBreak?.marginFooter ?? 36) * 20
  );
  const resolvedPgBorderGutter = getDocPageBorderAndGutterFromSnapshot(snapshot);
  const gutterTwips = Math.max(
    0,
    Math.round(
      (resolvedPgBorderGutter.gutterPt || templateMeta.printConfig?.gutterPt || 0) * 20
    )
  );
  const gutterAttr = gutterTwips > 0 ? ` w:gutter="${gutterTwips}"` : '';

  let pgBordersXml = '';
  if (resolvedPgBorderGutter.borderStyle && resolvedPgBorderGutter.borderStyle !== 'none') {
    const bVal =
      resolvedPgBorderGutter.borderStyle === 'double'
        ? 'double'
        : resolvedPgBorderGutter.borderStyle === 'dashed'
          ? 'dashed'
          : 'single';
    const bSz = Math.max(2, Math.round((resolvedPgBorderGutter.borderWidthPt || 1) * 8));
    const bSpace = Math.max(
      0,
      Math.round(
        resolvedPgBorderGutter.borderMarginPt ?? templateMeta.printConfig?.pageBorder?.marginPt ?? 24
      )
    );
    const bColor = normalizeHex6(resolvedPgBorderGutter.borderColor) || '2C53F1';
    const displayAttr =
      resolvedPgBorderGutter.scope === 'firstPageOnly' ? ' w:display="firstPage"' : '';
    pgBordersXml = `\n      <w:pgBorders w:offsetFrom="page"${displayAttr}><w:top w:val="${bVal}" w:sz="${bSz}" w:space="${bSpace}" w:color="${bColor}"/><w:left w:val="${bVal}" w:sz="${bSz}" w:space="${bSpace}" w:color="${bColor}"/><w:bottom w:val="${bVal}" w:sz="${bSz}" w:space="${bSpace}" w:color="${bColor}"/><w:right w:val="${bVal}" w:sz="${bSz}" w:space="${bSpace}" w:color="${bColor}"/></w:pgBorders>`;
  }

  const lnNumXml = effLnCfg.enabled
    ? `\n      <w:lnNumType w:countBy="${Math.max(1, effLnCfg.countBy ?? 1)}" w:start="${Math.max(1, effLnCfg.start ?? 1)}" w:restart="${effLnCfg.restart ?? 'newPage'}" w:distance="${Math.max(0, Math.round(effLnCfg.distanceDxa ?? 360))}"/>`
    : '';

  // Multi-column section (`<w:cols w:num="..." w:space="..." w:equalWidth="0" w:sep="1"><w:col .../></w:cols>`)
  const colCfg = getColumnGroupConfigFromSnapshot(snapshot);
  let colsXml = '';
  if (colCfg && colCfg.columnCount > 1) {
    const colSpaceTwips = Math.max(120, Math.round(colCfg.gapPt * 20));
    const sepAttr = colCfg.separatorLine ? ' w:sep="1"' : '';
    if (!colCfg.equalWidth) {
      const availTwips = Math.max(
        2000,
        pageW - marLeft - marRight - gutterTwips - (colCfg.columnCount - 1) * colSpaceTwips
      );
      const colChildren = colCfg.widthRatios
        .map(
          (ratio, idx) =>
            `<w:col w:w="${Math.max(400, Math.round(availTwips * ratio))}" w:space="${idx < colCfg.columnCount - 1 ? colSpaceTwips : 0}"/>`
        )
        .join('');
      colsXml = `\n      <w:cols w:num="${colCfg.columnCount}" w:space="${colSpaceTwips}" w:equalWidth="0"${sepAttr}>${colChildren}</w:cols>`;
    } else {
      colsXml = `\n      <w:cols w:num="${colCfg.columnCount}" w:space="${colSpaceTwips}"${sepAttr}/>`;
    }
  } else {
    let colCount = 1;
    let colSpaceTwips = 720;
    if (Array.isArray((docStyle as any)?.columnProperties) && (docStyle as any).columnProperties.length > 1) {
      colCount = (docStyle as any).columnProperties.length;
      const pad = (docStyle as any).columnProperties[0]?.paddingEnd;
      if (typeof pad === 'number') colSpaceTwips = Math.max(120, Math.round(pad * 20));
    } else if (firstSectionBreak?.columnProperties && firstSectionBreak.columnProperties.length > 1) {
      colCount = firstSectionBreak.columnProperties.length;
      const pad = firstSectionBreak.columnProperties[0]?.paddingEnd;
      if (typeof pad === 'number') colSpaceTwips = Math.max(120, Math.round(pad * 20));
    }
    if (colCount > 1) {
      colsXml = `\n      <w:cols w:num="${colCount}" w:space="${colSpaceTwips}"/>`;
    }
  }
  const titlePgXml = hasFirstPageHf ? '\n      <w:titlePg/>' : '';
  let docGridXml = '';
  const savedGrid = (docStyle as any)?.yudaoDocGrid as
    | { type?: string; linePitch?: number; charSpace?: number }
    | undefined;
  const effGridType = firstSectionBreak?.gridType ?? (docStyle as any)?.gridType;
  const effLinePitch = firstSectionBreak?.linePitch ?? (docStyle as any)?.linePitch;
  const effCharSpace = firstSectionBreak?.charSpace ?? (docStyle as any)?.charSpace;
  if (
    savedGrid ||
    effGridType !== undefined ||
    typeof effLinePitch === 'number' ||
    typeof effCharSpace === 'number'
  ) {
    const gAttrs: string[] = [];
    const gTypeStr =
      savedGrid?.type ??
      (effGridType === GridType.LINES
        ? 'lines'
        : effGridType === GridType.LINES_AND_CHARS
          ? 'linesAndChars'
          : effGridType === GridType.SNAP_TO_CHARS
            ? 'snapToChars'
            : effGridType === GridType.DEFAULT
              ? 'default'
              : undefined);
    if (gTypeStr) gAttrs.push(`w:type="${escapeXml(gTypeStr)}"`);
    const lpTwips =
      typeof savedGrid?.linePitch === 'number'
        ? Math.round(savedGrid.linePitch)
        : typeof effLinePitch === 'number' && effLinePitch > 0
          ? Math.round(effLinePitch * 20)
          : undefined;
    if (lpTwips !== undefined) gAttrs.push(`w:linePitch="${lpTwips}"`);
    const csVal =
      typeof savedGrid?.charSpace === 'number'
        ? Math.round(savedGrid.charSpace)
        : typeof effCharSpace === 'number' && effCharSpace !== 0
          ? Math.round(effCharSpace)
          : undefined;
    if (csVal !== undefined) gAttrs.push(`w:charSpace="${csVal}"`);
    if (gAttrs.length > 0) {
      docGridXml = `\n      <w:docGrid ${gAttrs.join(' ')}/>`;
    }
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/wordprocessingml" xmlns:w06="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">`.replace(
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/wordprocessingml" xmlns:w06=',
    'xmlns:w='
  ) + `
  <w:body>
    ${bodyBlocksXml}
    <w:sectPr>
      ${sectHeaderFooterRefs}${titlePgXml}
      <w:pgSz w:w="${pageW}" w:h="${pageH}"${orientAttr}/>
      <w:pgMar w:top="${marTop}" w:right="${marRight}" w:bottom="${marBottom}" w:left="${marLeft}" w:header="${marHeader}" w:footer="${marFooter}"${gutterAttr}/>${pgBordersXml}${lnNumXml}${colsXml}${docGridXml}
    </w:sectPr>
  </w:body>
</w:document>`;

  const defTs = docStyle?.textStyle;
  const defRFonts = (defTs as any)?.yudaoRFonts as
    | { ascii?: string; hAnsi?: string; eastAsia?: string; cs?: string; hint?: string }
    | undefined;
  const defLatin =
    defTs?.ff &&
    (!defRFonts?.eastAsia || defTs.ff !== defRFonts.eastAsia || defRFonts.ascii || defRFonts.hAnsi)
      ? defTs.ff
      : defRFonts?.ascii || defRFonts?.hAnsi || 'Calibri';
  const defHAnsi = defRFonts?.hAnsi || defLatin;
  const defEa = defTs?.eastAsiaFontFamily || defRFonts?.eastAsia || 'Microsoft YaHei';
  const defCs = defRFonts?.cs || (defTs?.ff ? defLatin : 'Times New Roman');
  const defHintAttr =
    defTs?.fontHint || defRFonts?.hint
      ? ` w:hint="${escapeXml(String(defTs?.fontHint || defRFonts?.hint))}"`
      : '';
  const defSzHalfPt = Math.max(2, Math.round((defTs?.fs ?? 11) * 2));
  const defExtraRPr = defTs
    ? buildRunPrXml({
        ...defTs,
        ff: undefined,
        eastAsiaFontFamily: undefined,
        fontHint: undefined,
        fs: undefined,
        ...({ yudaoRFonts: undefined } as any),
      }).replace(/^<w:rPr>|<\/w:rPr>$/g, '')
    : '';
  const pPrDefaultInner = docStyle?.defaultParagraphStyle
    ? buildParagraphOpenPrXml({ paragraphStyle: docStyle.defaultParagraphStyle })
    : '';
  const pPrDefaultXml = pPrDefaultInner
    ? `\n    <w:pPrDefault>\n      ${pPrDefaultInner}\n    </w:pPrDefault>`
    : '';

  const defaultParaStyleId = docStyle?.defaultParagraphStyleId || 'Normal';
  const snapshotStyles = snapshot.styles ?? {};
  const serializeNamedStyleXml = (
    styleId: string,
    st: {
      name?: string;
      type?: DocStyleType;
      basedOn?: string;
      link?: string;
      customStyle?: boolean;
      paragraphStyle?: any;
      textStyle?: ITextStyle;
    },
    isDefault = false,
    outlineLvl?: number
  ): string => {
    const wType =
      st.type === DocStyleType.character
        ? 'character'
        : st.type === DocStyleType.table
          ? 'table'
          : st.type === DocStyleType.numbering
            ? 'numbering'
            : 'paragraph';
    const defAttr = isDefault ? ' w:default="1"' : '';
    const customAttr = st.customStyle ? ' w:customStyle="1"' : '';
    const nameXml = `<w:name w:val="${escapeXml(st.name || styleId)}"/>`;
    const basedOnXml = st.basedOn ? `<w:basedOn w:val="${escapeXml(st.basedOn)}"/>` : '';
    const linkXml = st.link ? `<w:link w:val="${escapeXml(st.link)}"/>` : '';
    let pPrXml = st.paragraphStyle
      ? buildParagraphOpenPrXml({ paragraphStyle: st.paragraphStyle })
      : '';
    if (typeof outlineLvl === 'number') {
      const outlineTag = `<w:outlineLvl w:val="${outlineLvl}"/>`;
      if (pPrXml) {
        pPrXml = pPrXml.replace(/^<w:pPr>/, `<w:pPr>${outlineTag}`);
      } else {
        pPrXml = `<w:pPr>${outlineTag}</w:pPr>`;
      }
    }
    const rPrXml = st.textStyle ? buildRunPrXml(st.textStyle) : '';
    return `  <w:style w:type="${wType}"${defAttr}${customAttr} w:styleId="${escapeXml(styleId)}">${nameXml}${basedOnXml}${linkXml}${pPrXml}${rPrXml}</w:style>`;
  };

  const styleBlocksXml: string[] = [];
  const emittedStyleIds = new Set<string>();
  if (snapshotStyles[defaultParaStyleId]) {
    styleBlocksXml.push(
      serializeNamedStyleXml(defaultParaStyleId, snapshotStyles[defaultParaStyleId], true)
    );
    emittedStyleIds.add(defaultParaStyleId);
  } else {
    styleBlocksXml.push(
      `  <w:style w:type="paragraph" w:default="1" w:styleId="${escapeXml(defaultParaStyleId)}"><w:name w:val="Normal"/></w:style>`
    );
    emittedStyleIds.add(defaultParaStyleId);
  }
  if (!emittedStyleIds.has('Normal')) {
    if (snapshotStyles.Normal) {
      styleBlocksXml.push(serializeNamedStyleXml('Normal', snapshotStyles.Normal, false));
    } else {
      styleBlocksXml.push(
        '  <w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
      );
    }
    emittedStyleIds.add('Normal');
  }
  for (let lvl = 1; lvl <= 6; lvl++) {
    const hId = `Heading${lvl}`;
    if (snapshotStyles[hId]) {
      styleBlocksXml.push(serializeNamedStyleXml(hId, snapshotStyles[hId], false, lvl - 1));
    } else {
      styleBlocksXml.push(
        `  <w:style w:type="paragraph" w:styleId="${hId}"><w:name w:val="heading ${lvl}"/><w:pPr><w:outlineLvl w:val="${lvl - 1}"/></w:pPr></w:style>`
      );
    }
    emittedStyleIds.add(hId);
  }
  for (const [sId, st] of Object.entries(snapshotStyles)) {
    if (emittedStyleIds.has(sId) || sId === 'TableGrid' || !st) continue;
    styleBlocksXml.push(serializeNamedStyleXml(sId, st, false));
    emittedStyleIds.add(sId);
  }

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="${escapeXml(defLatin)}" w:hAnsi="${escapeXml(defHAnsi)}" w:eastAsia="${escapeXml(defEa)}" w:cs="${escapeXml(defCs)}"${defHintAttr}/>${defExtraRPr}
        <w:sz w:val="${defSzHalfPt}"/>
        <w:szCs w:val="${defSzHalfPt}"/>
      </w:rPr>
    </w:rPrDefault>${pPrDefaultXml}
  </w:docDefaults>
${styleBlocksXml.join('\n')}
  <w:style w:type="table" w:styleId="TableGrid">
    <w:name w:val="Table Grid"/>
    <w:tblPr>
      <w:tblBorders>
        <w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        <w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        <w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
      </w:tblBorders>
    </w:tblPr>
  </w:style>
</w:styles>`;

  const mapGlyphToOoxmlFmt = (g: DocListGlyphType): { fmt: string; text: (lvl: number) => string } => {
    if (g === 'decimal') {
      return {
        fmt: 'decimal',
        text: (lvl) => `${Array.from({ length: lvl + 1 }, (_, k) => `%${k + 1}`).join('.')}.`,
      };
    }
    if (g === 'lowerLetter') return { fmt: 'lowerLetter', text: (lvl) => `%${lvl + 1}.` };
    if (g === 'upperRoman') return { fmt: 'upperRoman', text: (lvl) => `%${lvl + 1}.` };
    if (g === 'chineseCounting') return { fmt: 'chineseCounting', text: (lvl) => `%${lvl + 1}、` };
    if (g === 'checkbox') return { fmt: 'bullet', text: () => '\u2610' };
    const bullets = ['\u2022', '\u25E6', '-'];
    return { fmt: 'bullet', text: (lvl) => bullets[lvl % bullets.length] };
  };

  const extraAbstractNumsXml = distinctLists
    .map((dl) => {
      const lvls = Array.from({ length: 9 }, (_, lvl) => {
        const g = dl.levels?.[lvl] ?? dl.glyphType;
        const { fmt, text } = mapGlyphToOoxmlFmt(g);
        const leftTw = (lvl + 1) * 360;
        return `    <w:lvl w:ilvl="${lvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${escapeXml(text(lvl))}"/><w:pPr><w:ind w:left="${leftTw}" w:hanging="360"/></w:pPr></w:lvl>`;
      }).join('\n');
      return `  <w:abstractNum w:abstractNumId="${dl.abstractNumId}" w:yudaoListId="${escapeXml(dl.listId)}">\n${lvls}\n  </w:abstractNum>`;
    })
    .join('\n');

  const extraNumsXml = distinctLists
    .map(
      (dl) =>
        `  <w:num w:numId="${dl.numId}"><w:abstractNumId w:val="${dl.abstractNumId}"/></w:num>`
    )
    .join('\n');

  const numberingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
  </w:abstractNum>
${extraAbstractNumsXml ? `${extraAbstractNumsXml}\n` : ''}  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
${extraNumsXml ? `${extraNumsXml}\n` : ''}</w:numbering>`;

  // Optional `docProps/app.xml` (`<Company>`) and `docProps/custom.xml` (`customProperties`)
  const rootRelsExtra: string[] = [];
  if (templateMeta.company) {
    contentTypeOverrides += `\n  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>`;
    rootRelsExtra.push(
      '  <Relationship Id="rIdAppProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
    );
    extraZipFiles.push({
      name: 'docProps/app.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Company>${escapeXml(templateMeta.company)}</Company></Properties>`,
    });
  }

  const userCustomProps = Object.entries(templateMeta.customProperties ?? {}).filter(
    ([k]) => !k.startsWith('__')
  );
  if (userCustomProps.length > 0) {
    contentTypeOverrides += `\n  <Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>`;
    rootRelsExtra.push(
      '  <Relationship Id="rIdCustomProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>'
    );
    const propsXml = userCustomProps
      .map(([name, val], idx) => {
        const pid = idx + 2;
        if (typeof val === 'boolean') {
          return `  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="${escapeXml(name)}"><vt:bool>${val ? 'true' : 'false'}</vt:bool></property>`;
        }
        if (typeof val === 'number' && Number.isFinite(val)) {
          const tag = Number.isInteger(val) ? 'vt:i4' : 'vt:r8';
          return `  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="${escapeXml(name)}"><${tag}>${val}</${tag}></property>`;
        }
        return `  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="${escapeXml(name)}"><vt:lpwstr>${escapeXml(String(val))}</vt:lpwstr></property>`;
      })
      .join('\n');
    extraZipFiles.push({
      name: 'docProps/custom.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">\n${propsXml}\n</Properties>`,
    });
  }

  // Emit standard Word `<b:Sources>` Bibliography CustomXML part when citation sources exist
  if (liveCitations.length > 0) {
    relEntries.push({
      id: 'rIdBibliographyXml',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml',
      target: '../customXml/itemBibliography.xml',
    });
    contentTypeOverrides += `\n  <Override PartName="/customXml/itemBibliography.xml" ContentType="application/xml"/>`;
    extraZipFiles.push({
      name: 'customXml/itemBibliography.xml',
      content: buildOoxmlBibliographySourcesXml(
        liveCitations,
        templateMeta.citationStyle ?? 'GBT7714'
      ),
    });
  }

  const imageDefaultsXml = Array.from(imageExts.entries())
    .map(([ext, mime]) => `\n  <Default Extension="${ext}" ContentType="${mime}"/>`)
    .join('');

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>${imageDefaultsXml}${contentTypeOverrides}
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>${rootRelsExtra.length ? `\n${rootRelsExtra.join('\n')}` : ''}
</Relationships>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${relEntries
    .map(
      (r) =>
        `<Relationship Id="${r.id}" Type="${r.type}" Target="${r.target}"${r.targetMode ? ` TargetMode="${r.targetMode}"` : ''}/>`
    )
    .join('\n  ')}
</Relationships>`;

  const plainZipBytes = packStoreZip([
    { name: '[Content_Types].xml', content: contentTypesXml },
    { name: '_rels/.rels', content: rootRelsXml },
    { name: 'word/_rels/document.xml.rels', content: docRelsXml },
    { name: 'word/styles.xml', content: stylesXml },
    { name: 'word/numbering.xml', content: numberingXml },
    { name: 'word/document.xml', content: documentXml },
    ...extraZipFiles,
  ]);

  if (exportOptions?.password !== undefined) {
    return encryptDocxBytes(
      plainZipBytes,
      exportOptions.password,
      exportOptions.encryptionOptions
    );
  }
  return plainZipBytes;
}

export interface IDocBatchDocxFileItem {
  fileName: string;
  bytes: Uint8Array;
}

/**
 * Expands `templateSnapshot` across `records` and returns an array of `{ fileName, bytes }` Word `.docx` binaries.
 */
export function exportBatchDocxFiles(
  templateSnapshot: IDocumentData,
  records: Array<Record<string, unknown>>,
  fileNamePattern?: string
): IDocBatchDocxFileItem[] {
  const baseTitle = (templateSnapshot.title || 'document').replace(/[/\\:*?"<>|]/g, '_');
  const pattern = fileNamePattern?.trim() || '${title}_${_index}.docx';
  const effectiveRecords = records.length > 0 ? records : [{}];

  return effectiveRecords.map((record, idx) => {
    const ctx: Record<string, unknown> = {
      ...record,
      title: baseTitle,
      _index: idx + 1,
      index: idx + 1,
    };
    let resolvedName = pattern.replace(/\$?\{([a-zA-Z0-9_\u4e00-\u9fa5.-]+)\}/g, (_m, key: string) => {
      const val = resolvePathValue(ctx, key) ?? ctx[key];
      return val != null && typeof val !== 'object' ? String(val) : String(idx + 1);
    });
    resolvedName = resolvedName.replace(/[/\\:*?"<>|]/g, '_').trim() || `${baseTitle}_${idx + 1}`;
    if (!resolvedName.toLowerCase().endsWith('.docx')) {
      resolvedName += '.docx';
    }
    return {
      fileName: resolvedName,
      bytes: exportDocxBytes(templateSnapshot, record),
    };
  });
}

export { exportBatchDocxFiles as exportBatchDocxArchives };

export interface IDocHtmlPrintOptions extends Partial<IDocPrintConfig> {
  watermarkText?: string;
  imageWatermarkDataUrl?: string;
  imageWatermarkOpacity?: number;
  redHeaderTitle?: string;
  showPageFooter?: boolean;
  /** Render legal left-gutter line numbers (`1, 2, 3...`) */
  showLineNumbers?: boolean;
  /** Render vector red multi-page straddle seal (`跨页骑缝章`) on right page edge */
  straddleSealText?: string;
  /** Optional handwritten signature PNG/SVG data URL appended at sign-off */
  signatureImageDataUrl?: string;
  /** Pre-printed certificate mode: hides static boilerplate text while keeping filled SDT & dynamic bound values at exact layout coordinates */
  printFieldsOnly?: boolean;
}

/**
 * Exports clean standalone A4 print-ready HTML string preserving tables (`thead` repeat & evaluated formulas),
 * page breaks, SDT badges (honoring `visualChrome`, risk alert highlights, and `printFieldsOnly`),
 * inline medical/barcode drawings, code blocks, legal line numbers, straddle seal (`骑缝章`),
 * handwritten signature, Red-Header banner, and tiled diagonal watermark.
 */
export function exportDocHtmlString(
  rawSnapshot: IDocumentData,
  data?: Record<string, unknown>,
  printOptions?: IDocHtmlPrintOptions
): string {
  const dynamicFieldSpans: Array<{ start: number; end: number }> = [];
  const snapshot = evaluateDocTableFormulas(
    data
      ? fillDatasetIntoDocSnapshot(rawSnapshot, data, {
          dynamicFieldSpansOut: printOptions?.printFieldsOnly ? dynamicFieldSpans : undefined,
        })
      : rawSnapshot
  );
  const body: IDocumentBody = snapshot.body ?? {
    dataStream: '\r\n',
    paragraphs: [{ startIndex: 0, paragraphId: 'p0' }],
  };
  const stream = body.dataStream || '\r\n';
  const paragraphs = [...(body.paragraphs ?? [{ startIndex: Math.max(0, stream.length - 2), paragraphId: 'p0' }])].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  const tables = [...(body.tables ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const sdtRanges = (body.customRanges ?? []).filter((r) => r.rangeType === CustomRangeType.SDT);
  const hyperlinkRanges = (body.customRanges ?? []).filter(
    (r) => r.rangeType === CustomRangeType.HYPERLINK
  );
  const inlineFormulaRanges = (body.customRanges ?? []).filter(
    (r) => (r.properties as any)?.yudaoBlockKind === 'inlineFormula'
  );
  const liveBookmarks = listDocBookmarks(snapshot);
  const liveComments = listDocCommentsFromSnapshot(snapshot);
  const liveCallouts = listDocCallouts(snapshot);
  const liveQuotes = listDocQuotes(snapshot);
  const liveAreas = getDocAreasFromSnapshot(snapshot).filter((a) => !a.hide);
  const liveMainBadge = getDocMainBadgeFromSnapshot(snapshot);
  const labelBadgeMap = new Map<string, IDocLabelBadge>(
    getDocLabelBadgesFromSnapshot(snapshot).map((b) => [b.id, b])
  );
  const embedBlockMap = new Map<string, IDocEmbedBlock>(
    getDocEmbedBlocksFromSnapshot(snapshot).map((e) => [e.id, e])
  );
  const customBlocks = body.customBlocks ?? [];
  const templateMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  const fieldsOnly = Boolean(printOptions?.printFieldsOnly);
  const liveNotes = listDocNotesFromSnapshot(snapshot);
  const noteById = new Map(liveNotes.map((n) => [n.id, n]));
  const noteRanges = (body.customRanges ?? []).filter(
    (r) => r.rangeType === CustomRangeType.FOOTNOTE || r.rangeType === CustomRangeType.ENDNOTE
  );
  const listInfoByParaId = new Map(
    getDocListsFromSnapshot(snapshot).map((li) => [li.paragraphId, li])
  );
  const effPrintCfg: IDocPrintConfig = {
    ...(templateMeta.printConfig ?? {}),
    ...(printOptions ?? {}),
  };

  const renderCornerBadgeHtml = (
    badge: IDocCornerBadge,
    className: string,
    extraDataAttr: string
  ): string => {
    const fg = badge.color || '#2C53F1';
    const bg = badge.backgroundColor || '#F3F5FF';
    const bdr = badge.borderColor || '#D2DAFA';
    const posStyle =
      typeof badge.leftPt === 'number'
        ? `left:${badge.leftPt}pt;`
        : badge.position === 'top-left'
          ? 'left:12pt;'
          : 'right:12pt;';
    const topPt = typeof badge.topPt === 'number' ? badge.topPt : 8;
    const sizeCss = [
      typeof badge.widthPt === 'number' ? `min-width:${badge.widthPt}pt;` : '',
      typeof badge.heightPt === 'number' ? `min-height:${badge.heightPt}pt;` : '',
    ].join('');
    const imgHtml = badge.imageDataUrl
      ? `<img src="${escapeXml(badge.imageDataUrl)}" alt="${escapeXml(badge.text || 'Badge')}" style="height:14pt;width:auto;object-fit:contain;"/>`
      : '';
    const txtHtml = badge.text ? `<span>${escapeXml(badge.text)}</span>` : '';
    return `<div class="${className}" ${extraDataAttr} style="position:absolute;top:${topPt}pt;${posStyle}${sizeCss}display:inline-flex;align-items:center;gap:4pt;padding:2pt 8pt;border-radius:4px;background:${escapeXml(bg)};color:${escapeXml(fg)};border:1px solid ${escapeXml(bdr)};font-size:9pt;font-weight:600;z-index:11;">${imgHtml}${txtHtml}</div>`;
  };

  const isDynamicPos = (offset: number): boolean =>
    dynamicFieldSpans.some((sp) => offset >= sp.start && offset < sp.end);

  const computeSdtHtmlStyle = (resolved: ReturnType<typeof parseSdtRangeToResolved>): string => {
    if (fieldsOnly) {
      if (resolved?.showingPlaceholder) {
        return 'background:transparent;border:none;color:transparent;visibility:hidden;padding:0;';
      }
      return 'background:transparent;border:none;color:#0f172a;padding:0;';
    }
    const hitRule = resolved?.matchedHighlight;
    if (hitRule) {
      return `background:${hitRule.backgroundColor || (hitRule.level === 'warning' ? '#fef3c7' : '#fee2e2')};color:${hitRule.textColor || (hitRule.level === 'warning' ? '#b45309' : '#b91c1c')};border:1px solid ${hitRule.level === 'warning' ? '#f59e0b' : '#ef4444'};font-weight:700;padding:1px 5px;border-radius:3px;`;
    }
    if (resolved?.visualChrome === 'underline') {
      return 'background:transparent;border-bottom:1px solid #0f172a;padding:0 6px;border-radius:0;';
    }
    if (resolved?.visualChrome === 'brackets') {
      return 'background:transparent;padding:0 1px;';
    }
    if (resolved?.visualChrome === 'clean') {
      return 'background:transparent;border:none;padding:0;';
    }
    return 'background:#eff6ff;border-bottom:1px dashed #3b82f6;padding:1px 4px;border-radius:3px;';
  };

  const renderSpanHtml = (
    spanStart: number,
    spanEnd: number,
    excludeSdtIds?: Set<string>
  ): string => {
    const spans: string[] = [];
    let cursor = spanStart;
    while (cursor < spanEnd) {
      for (const bm of liveBookmarks) {
        if (bm.startOffset === cursor) {
          spans.push(
            `<span id="${escapeXml(bm.name)}" data-bookmark-name="${escapeXml(bm.name)}"></span>`
          );
        }
      }
      if (effPrintCfg.includeComments && !fieldsOnly) {
        liveComments.forEach((cmt, cIdx) => {
          if (cmt.endIndex + 1 === cursor) {
            spans.push(
              `<sup id="cmtref-${cIdx + 1}" class="yudao-doc-comment-ref" data-comment-id="${escapeXml(cmt.id)}"><a href="#cmt-${cIdx + 1}" style="color:#b45309;background:#fef3c7;padding:0 3px;border-radius:3px;text-decoration:none;font-weight:600;">[C${cIdx + 1}]</a></sup>`
            );
          }
        });
      }

      const hlRng = hyperlinkRanges.find(
        (r) =>
          r.startIndex === cursor &&
          r.endIndex < spanEnd &&
          !excludeSdtIds?.has(r.rangeId)
      );
      if (hlRng && !fieldsOnly) {
        const hlProps = (hlRng.properties ?? {}) as Record<string, unknown>;
        const safeUrl = sanitizeDocHyperlinkUrl(String(hlProps.url ?? ''));
        const tooltip = hlProps.tooltip ? String(hlProps.tooltip) : '';
        const titleAttr = tooltip ? ` title="${escapeXml(tooltip)}"` : '';
        const targetAttr = safeUrl.startsWith('#')
          ? ''
          : ' target="_blank" rel="noopener noreferrer"';
        const nextExcl = new Set(excludeSdtIds ?? []);
        nextExcl.add(hlRng.rangeId);
        const innerLinkHtml = renderSpanHtml(hlRng.startIndex, hlRng.endIndex + 1, nextExcl);
        spans.push(
          `<a href="${escapeXml(safeUrl || 'about:blank')}"${targetAttr}${titleAttr} style="color:#2563eb;text-decoration:underline;">${innerLinkHtml}</a>`
        );
        cursor = hlRng.endIndex + 1;
        continue;
      }

      const noteRng = noteRanges.find((r) => r.startIndex === cursor && r.endIndex < spanEnd);
      if (noteRng && !fieldsOnly) {
        const noteId = String(noteRng.properties?.noteId || '');
        const entry = noteById.get(noteId);
        const isEnd = noteRng.rangeType === CustomRangeType.ENDNOTE || entry?.noteType === 'endnote';
        const num = entry?.number ?? 1;
        const pfx = isEnd ? 'en' : 'fn';
        const rawLbl =
          stream.slice(noteRng.startIndex, noteRng.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '') ||
          entry?.formattedMark ||
          `${num}`;
        spans.push(
          `<sup id="${pfx}ref-${num}" class="yudao-doc-note-ref" data-note-id="${escapeXml(noteId)}"><a href="#${pfx}-${num}" style="color:#2C53F1;text-decoration:none;font-weight:600;">[${escapeXml(rawLbl)}]</a></sup>`
        );
        cursor = noteRng.endIndex + 1;
        continue;
      }

      const inlineFml = inlineFormulaRanges.find((r) => r.startIndex === cursor && r.endIndex < spanEnd);
      if (inlineFml) {
        const fmlSpec = (inlineFml.properties as any)?.spec;
        const fmlText = stream
          .slice(inlineFml.startIndex, inlineFml.endIndex + 1)
          .replace(/[\r\n\u0000-\u001F]/g, '');
        spans.push(
          `<span class="yudao-doc-inline-formula" data-formula-id="${escapeXml(inlineFml.rangeId)}" data-formula="${escapeXml(fmlSpec?.formula || '')}" style="${fieldsOnly ? 'color:#1B1C1F;' : 'color:#2C53F1;background:#F3F5FF;padding:1px 4px;border-radius:3px;font-weight:600;'}">${escapeXml(fmlText)}</span>`
        );
        cursor = inlineFml.endIndex + 1;
        continue;
      }

      const sdt = sdtRanges.find(
        (r) =>
          r.startIndex === cursor &&
          r.endIndex < spanEnd &&
          !excludeSdtIds?.has(r.rangeId)
      );
      if (sdt) {
        const resolved = parseSdtRangeToResolved(body, sdt);
        const rawSlice = stream.slice(sdt.startIndex, sdt.endIndex + 1);
        const hitRule = resolved?.matchedHighlight;
        const badgeStyle = computeSdtHtmlStyle(resolved);
        const riskAttr = hitRule && !fieldsOnly ? ` data-sdt-risk="${escapeXml(hitRule.keyword)}"` : '';
        const chromeAttr = resolved?.visualChrome
          ? ` data-sdt-chrome="${escapeXml(resolved.visualChrome)}"`
          : '';
        let innerSdtHtml: string;
        if (
          (resolved?.kind === 'picture' ||
            resolved?.kind === 'signature' ||
            resolved?.kind === 'group' ||
            resolved?.kind === 'richText') &&
          (rawSlice.includes(DataStreamTreeTokenType.CUSTOM_BLOCK) ||
            resolved?.kind === 'group' ||
            resolved?.kind === 'richText')
        ) {
          const nextExcl = new Set(excludeSdtIds ?? []);
          nextExcl.add(sdt.rangeId);
          innerSdtHtml = renderSpanHtml(sdt.startIndex, sdt.endIndex + 1, nextExcl);
        } else {
          const text = rawSlice.replace(/[\r\n\u0000-\u001F]/g, '');
          innerSdtHtml = escapeXml(text);
        }
        spans.push(
          `<span data-sdt-id="${escapeXml(sdt.rangeId)}" data-sdt-tag="${escapeXml(resolved?.tag || '')}" data-sdt-kind="${escapeXml(resolved?.kind || 'text')}"${chromeAttr}${riskAttr} style="${badgeStyle}">${innerSdtHtml}</span>`
        );
        cursor = sdt.endIndex + 1;
        continue;
      }

      if (stream[cursor] === DataStreamTreeTokenType.PAGE_BREAK) {
        spans.push('<div style="page-break-after:always;break-after:page;height:0;"></div>');
        cursor++;
        continue;
      }

      if (stream[cursor] === DataStreamTreeTokenType.CUSTOM_BLOCK) {
        const blk = customBlocks.find((b) => b.startIndex === cursor);
        if (blk && !fieldsOnly && (blk.noteType === 'footnote' || blk.noteType === 'endnote') && blk.noteId) {
          const entry = noteById.get(blk.noteId);
          const isEnd = blk.noteType === 'endnote' || entry?.noteType === 'endnote';
          const num = entry?.number ?? 1;
          const pfx = isEnd ? 'en' : 'fn';
          spans.push(
            `<sup id="${pfx}ref-${num}" class="yudao-doc-note-ref" data-note-id="${escapeXml(blk.noteId)}"><a href="#${pfx}-${num}" style="color:#2C53F1;text-decoration:none;font-weight:600;">[${escapeXml(entry?.formattedMark || String(num))}]</a></sup>`
          );
          cursor++;
          continue;
        }
        if (blk && !fieldsOnly) {
          const hitLabelBadge =
            labelBadgeMap.get(blk.blockId) ?? templateMeta.labelBadges?.[blk.blockId];
          if (hitLabelBadge) {
            spans.push(
              `<span class="yudao-doc-label-badge" data-label-badge-id="${escapeXml(hitLabelBadge.id)}" data-label-tone="${escapeXml(hitLabelBadge.tone)}" style="display:inline-flex;align-items:center;padding:1px 8px;border-radius:999px;background:${escapeXml(hitLabelBadge.backgroundColor)};color:${escapeXml(hitLabelBadge.color)};border:1px solid ${escapeXml(hitLabelBadge.borderColor)};font-size:9pt;font-weight:600;line-height:1.4;vertical-align:middle;">${escapeXml(hitLabelBadge.text)}</span>`
            );
            cursor++;
            continue;
          }
          const hitEmbedBlock =
            embedBlockMap.get(blk.blockId) ?? templateMeta.embedBlocks?.[blk.blockId];
          if (hitEmbedBlock) {
            const safeUrl = sanitizeDocEmbedUrl(hitEmbedBlock.url);
            const wPt = Math.max(160, hitEmbedBlock.widthPt || 420);
            const hPt = Math.max(72, hitEmbedBlock.heightPt || 180);
            if (hitEmbedBlock.kind === 'video') {
              const posterAttr = hitEmbedBlock.posterDataUrl
                ? ` poster="${escapeXml(hitEmbedBlock.posterDataUrl)}"`
                : '';
              spans.push(
                `<div class="yudao-doc-embed-block" data-embed-id="${escapeXml(hitEmbedBlock.id)}" data-embed-kind="video" style="margin:8pt 0;border:1px solid #E3E5EA;border-radius:6px;overflow:hidden;background:#1B1C1F;max-width:100%;width:${wPt}pt;"><video controls src="${escapeXml(safeUrl)}"${posterAttr} title="${escapeXml(hitEmbedBlock.title)}" style="width:100%;height:${hPt}pt;display:block;"></video></div>`
              );
            } else {
              spans.push(
                `<div class="yudao-doc-embed-block" data-embed-id="${escapeXml(hitEmbedBlock.id)}" data-embed-kind="iframe" style="margin:8pt 0;border:1px solid #E3E5EA;border-radius:6px;overflow:hidden;background:#F9FAFB;max-width:100%;width:${wPt}pt;"><iframe sandbox="allow-scripts allow-same-origin" src="${escapeXml(safeUrl)}" title="${escapeXml(hitEmbedBlock.title)}" style="width:100%;height:${hPt}pt;border:none;display:block;"></iframe></div>`
              );
            }
            cursor++;
            continue;
          }
        }
        const drw = blk ? (snapshot.drawings as Record<string, any> | undefined)?.[blk.blockId] : undefined;
        const src = drw?.source || drw?.imageSource;
        if (blk && typeof src === 'string' && src) {
          const wPt = drw?.docTransform?.size?.width ?? 90;
          const hPt = drw?.docTransform?.size?.height ?? 36;
          const isBoundBarcode = Boolean(templateMeta.barcodeBlocks?.[blk.blockId]?.spec?.bindingPath);
          const hideImg = fieldsOnly && !isBoundBarcode;
          spans.push(
            `<img class="yudao-doc-inline-drawing" data-block-id="${escapeXml(blk.blockId)}" src="${escapeXml(src)}" alt="${escapeXml(drw?.title || blk.blockId)}" style="width:${wPt}pt;height:${hPt}pt;vertical-align:middle;${hideImg ? 'visibility:hidden;' : ''}"/>`
          );
        }
        cursor++;
        continue;
      }

      const nextSdt = sdtRanges
        .filter((r) => r.startIndex > cursor && r.startIndex < spanEnd && !excludeSdtIds?.has(r.rangeId))
        .sort((a, b) => a.startIndex - b.startIndex)[0];
      const nextHlRng = !fieldsOnly
        ? hyperlinkRanges
            .filter((r) => r.startIndex > cursor && r.startIndex < spanEnd && !excludeSdtIds?.has(r.rangeId))
            .sort((a, b) => a.startIndex - b.startIndex)[0]
        : undefined;
      const nextInlineFml = inlineFormulaRanges
        .filter((r) => r.startIndex > cursor && r.startIndex < spanEnd)
        .sort((a, b) => a.startIndex - b.startIndex)[0];
      const nextNoteRng = noteRanges
        .filter((r) => r.startIndex > cursor && r.startIndex < spanEnd)
        .sort((a, b) => a.startIndex - b.startIndex)[0];
      const nextCommentEnd =
        effPrintCfg.includeComments && !fieldsOnly
          ? liveComments
              .map((c) => c.endIndex + 1)
              .filter((pos) => pos > cursor && pos < spanEnd)
              .sort((a, b) => a - b)[0]
          : undefined;
      const limit = Math.min(
        spanEnd,
        nextSdt ? nextSdt.startIndex : spanEnd,
        nextHlRng ? nextHlRng.startIndex : spanEnd,
        nextInlineFml ? nextInlineFml.startIndex : spanEnd,
        nextNoteRng ? nextNoteRng.startIndex : spanEnd,
        nextCommentEnd !== undefined ? nextCommentEnd : spanEnd
      );
      const baseStyle = findStyleAtBody(body, cursor);
      const curIsDynamic = isDynamicPos(cursor);
      let endRun = cursor + 1;
      while (
        endRun < limit &&
        stream[endRun] !== DataStreamTreeTokenType.PAGE_BREAK &&
        stream[endRun] !== DataStreamTreeTokenType.CUSTOM_BLOCK &&
        findStyleAtBody(body, endRun) === baseStyle &&
        isDynamicPos(endRun) === curIsDynamic
      ) {
        endRun++;
      }
      const chunk = stream.slice(cursor, endRun).replace(/[\r\n\u0000-\u001F]/g, '');
      if (chunk) {
        const styles: string[] = [];
        if (baseStyle?.ff) styles.push(`font-family:'${escapeXml(baseStyle.ff)}',sans-serif`);
        if (baseStyle?.bl === 1) styles.push('font-weight:700');
        if (baseStyle?.it === 1) styles.push('font-style:italic');
        if (!fieldsOnly && (baseStyle?.ul?.s === 1 || baseStyle?.st?.s === 1)) {
          const decLines: string[] = [];
          if (baseStyle?.ul?.s === 1) decLines.push('underline');
          if (baseStyle?.st?.s === 1) decLines.push('line-through');
          styles.push(`text-decoration-line:${decLines.join(' ')}`);
          if (baseStyle?.ul?.s === 1) {
            const ulCss = resolveUnderlineCssStyle(baseStyle.ul);
            if (ulCss.style !== 'solid') {
              styles.push(`text-decoration-style:${ulCss.style}`);
            }
            if (ulCss.color) {
              styles.push(`text-decoration-color:${escapeXml(ulCss.color)}`);
            }
          }
        }
        if (baseStyle?.fs) {
          styles.push(`font-size:${baseStyle.fs}pt`);
        }
        const scriptTag =
          baseStyle?.va === 3 ? 'sup' : baseStyle?.va === 2 ? 'sub' : null;
        if (fieldsOnly && !curIsDynamic) {
          styles.push('color:transparent');
          styles.push('visibility:hidden');
          const innerBoilerplate = `<span class="yudao-print-boilerplate" style="${styles.join(';')}">${escapeXml(chunk)}</span>`;
          spans.push(scriptTag ? `<${scriptTag}>${innerBoilerplate}</${scriptTag}>` : innerBoilerplate);
        } else {
          if (baseStyle?.cl?.rgb) styles.push(`color:${baseStyle.cl.rgb}`);
          if (baseStyle?.bg?.rgb && !fieldsOnly) styles.push(`background:${baseStyle.bg.rgb}`);
          if (scriptTag) {
            spans.push(
              styles.length
                ? `<${scriptTag} style="${styles.join(';')}">${escapeXml(chunk)}</${scriptTag}>`
                : `<${scriptTag}>${escapeXml(chunk)}</${scriptTag}>`
            );
          } else {
            spans.push(
              styles.length
                ? `<span style="${styles.join(';')}">${escapeXml(chunk)}</span>`
                : escapeXml(chunk)
            );
          }
        }
      }
      cursor = endRun;
    }
    if (effPrintCfg.includeComments && !fieldsOnly) {
      liveComments.forEach((cmt, cIdx) => {
        if (cmt.endIndex + 1 === spanEnd) {
          spans.push(
            `<sup id="cmtref-${cIdx + 1}" class="yudao-doc-comment-ref" data-comment-id="${escapeXml(cmt.id)}"><a href="#cmt-${cIdx + 1}" style="color:#b45309;background:#fef3c7;padding:0 3px;border-radius:3px;text-decoration:none;font-weight:600;">[C${cIdx + 1}]</a></sup>`
          );
        }
      });
    }
    return spans.join('');
  };

  const isCodeBlockSpan = (pStart: number, pEnd: number): boolean =>
    Boolean(
      templateMeta.codeBlocks?.some((cb) => cb.endIndex > pStart && cb.startIndex <= pEnd)
    );

  const renderParaTagHtml = (p: any, pStart: number, pEnd: number, prefixHtml: string): string => {
    const isRtl =
      p?.paragraphId && getDocParagraphDirection(snapshot, p.paragraphId) === 'rtl';
    const dirAttr = isRtl ? ' dir="rtl"' : '';
    const align = p?.paragraphStyle?.horizontalAlign;
    const textAlign =
      align === 2 ? 'center' : align === 3 ? 'right' : align === 4 ? 'justify' : isRtl ? 'right' : 'left';
    const inner = renderSpanHtml(pStart, pEnd);
    if (!fieldsOnly) {
      const hitCallout = liveCallouts.find(
        (c) => c.startIndex !== undefined && c.endIndex !== undefined && c.startIndex >= pStart && c.endIndex < pEnd
      );
      if (hitCallout) {
        const bg = hitCallout.backgroundColor || '#F3F5FF';
        const bdr = hitCallout.borderColor || '#2C53F1';
        const tc = hitCallout.textColor || '#1B1C1F';
        return `<div class="yudao-doc-callout"${dirAttr} data-callout-id="${escapeXml(hitCallout.id)}" data-callout-preset="${escapeXml(hitCallout.preset)}" style="margin:8pt 0;padding:8pt 12pt;background:${escapeXml(bg)};border:1px solid #D2DAFA;border-left:4px solid ${escapeXml(bdr)};border-radius:4px;color:${escapeXml(tc)};line-height:1.6;">${prefixHtml}${inner || '&nbsp;'}</div>`;
      }
      const hitQuote = liveQuotes.find(
        (q) => q.startIndex !== undefined && q.endIndex !== undefined && q.startIndex >= pStart && q.endIndex < pEnd
      );
      if (hitQuote) {
        const lineCol = hitQuote.lineColor || '#2C53F1';
        const tc = hitQuote.textColor || '#4E5565';
        return `<blockquote class="yudao-doc-quote"${dirAttr} data-quote-id="${escapeXml(hitQuote.id)}" style="margin:8pt 0;padding:6pt 12pt;border-left:3px solid ${escapeXml(lineCol)};background:#F9FAFB;color:${escapeXml(tc)};font-style:italic;line-height:1.65;">${prefixHtml}${inner || '&nbsp;'}</blockquote>`;
      }
    }
    if (!fieldsOnly && isCodeBlockSpan(pStart, pEnd)) {
      return `<p class="yudao-doc-code-line" style="margin:0;padding:3px 10px;line-height:1.5;background:#f8fafc;border-left:3px solid #3b82f6;border-right:1px solid #e2e8f0;border-top:1px solid #f1f5f9;border-bottom:1px solid #e2e8f0;font-family:'Consolas','Menlo',monospace;font-size:9.5pt;">${prefixHtml}${inner || '&nbsp;'}</p>`;
    }
    if (!fieldsOnly && p?.paragraphStyle?.yudaoStyledSeparator) {
      const sep = p.paragraphStyle.yudaoStyledSeparator as IDocStyledSeparatorEntry;
      const renderedSep = renderStyledSeparatorSvg(
        sep.dashStyle,
        sep.color || '#7D8698',
        sep.strokeWidthPt || 1.2
      );
      return `<div class="yudao-doc-styled-separator" data-separator-id="${escapeXml(sep.id)}" data-separator-style="${escapeXml(sep.dashStyle)}" style="margin:8pt 0;line-height:0;">${renderedSep.svg}</div>`;
    }
    if (!fieldsOnly && p?.paragraphStyle?.yudaoHorizontalDivider) {
      const divStyle = p.paragraphStyle.yudaoHorizontalDivider;
      const cssBdr =
        divStyle === 'double'
          ? '3px double #7D8698'
          : divStyle === 'dashed'
            ? '1px dashed #7D8698'
            : '1px solid #E3E5EA';
      return `<hr class="yudao-doc-divider" data-divider-style="${escapeXml(String(divStyle))}" style="border:none;border-bottom:${cssBdr};margin:10pt 0;"/>`;
    }
    const listInfo = p?.paragraphId ? listInfoByParaId.get(p.paragraphId) : undefined;
    if (listInfo && !fieldsOnly) {
      const indentPx = listInfo.nestingLevel * 20;
      if (listInfo.glyphType === 'checkbox') {
        const chkAttr = listInfo.checked ? ' checked' : '';
        return `<li class="yudao-doc-task-item"${dirAttr} data-list-id="${escapeXml(listInfo.listId)}" data-list-level="${listInfo.nestingLevel}" style="list-style:none;margin:0 0 4pt ${indentPx}px;line-height:1.65;"><input type="checkbox" disabled${chkAttr} style="margin-right:6px;vertical-align:middle;"/>${prefixHtml}${inner || '&nbsp;'}</li>`;
      }
      return `<li${dirAttr} data-list-id="${escapeXml(listInfo.listId)}" data-list-level="${listInfo.nestingLevel}" data-list-marker="${escapeXml(listInfo.marker)}" style="margin:0 0 4pt ${indentPx}px;line-height:1.65;">${prefixHtml}${inner || '&nbsp;'}</li>`;
    }
    const extraParaCss: string[] = [];
    const belongsToArea = Boolean(p?.paragraphStyle?.yudaoAreaId);
    if (!fieldsOnly && !belongsToArea && p?.paragraphStyle?.yudaoBorderShading) {
      const bs = p.paragraphStyle.yudaoBorderShading as IDocParagraphBorderShadingSpec;
      if (bs.shadingFill) extraParaCss.push(`background:${escapeXml(bs.shadingFill)}`);
      if (bs.paddingPt) extraParaCss.push(`padding:${bs.paddingPt}pt`);
      for (const [cssProp, rawStr] of [
        ['border-top', bs.topBorder],
        ['border-bottom', bs.bottomBorder],
        ['border-left', bs.leftBorder],
        ['border-right', bs.rightBorder],
      ] as const) {
        const parsed = parseParagraphBorderLine(rawStr);
        if (parsed) {
          extraParaCss.push(
            `${cssProp}:${parsed.widthPt}pt ${parsed.style === 'double' ? 'double' : parsed.style === 'dashed' ? 'dashed' : 'solid'} ${parsed.color}`
          );
        }
      }
    }
    const headingLvl = Number(p?.paragraphStyle?.namedStyleType ?? 0);
    if (headingLvl >= 1 && headingLvl <= 6 && !fieldsOnly) {
      return `<h${headingLvl}${dirAttr} style="margin:10pt 0 6pt;line-height:1.4;text-align:${textAlign};${extraParaCss.join(';')}">${prefixHtml}${inner || '&nbsp;'}</h${headingLvl}>`;
    }
    return `<p${dirAttr} style="margin:0 0 8pt;line-height:1.65;text-align:${textAlign};${extraParaCss.join(';')}">${prefixHtml}${inner || '&nbsp;'}</p>`;
  };

  const htmlBlocks: string[] = [];
  let cursor = 0;
  let tIdx = 0;
  let pIdx = 0;
  let lineNo = Math.max(1, effPrintCfg.lineNumberStart ?? 1);
  const lnCountBy = Math.max(1, effPrintCfg.lineNumberCountBy ?? 1);
  let lnRenderedCount = 0;
  const renderLinePrefix = () => {
    if (!effPrintCfg.showLineNumbers || fieldsOnly) return '';
    const curNo = lineNo++;
    lnRenderedCount++;
    const showNum = (lnRenderedCount - 1) % lnCountBy === 0;
    return `<span class="yudao-doc-lineno" style="display:inline-block;width:28px;margin-left:-34px;margin-right:6px;text-align:right;color:#94a3b8;font-size:8.5pt;font-family:monospace;user-select:none;">${showNum ? curNo : ''}</span>`;
  };

  let openListTag: 'ol' | 'ul' | null = null;
  let openListId: string | null = null;
  const syncListWrapper = (p: any) => {
    const li = !fieldsOnly && p?.paragraphId ? listInfoByParaId.get(p.paragraphId) : undefined;
    if (!li) {
      if (openListTag) {
        htmlBlocks.push(`</${openListTag}>`);
        openListTag = null;
        openListId = null;
      }
      return;
    }
    const wantOrdered =
      li.glyphType === 'decimal' ||
      li.glyphType === 'lowerLetter' ||
      li.glyphType === 'upperRoman' ||
      li.glyphType === 'chineseCounting';
    const wantTag: 'ol' | 'ul' = wantOrdered ? 'ol' : 'ul';
    if (openListTag === wantTag && openListId === li.listId) return;
    if (openListTag) {
      htmlBlocks.push(`</${openListTag}>`);
    }
    const listStyleType =
      li.glyphType === 'lowerLetter'
        ? 'lower-alpha'
        : li.glyphType === 'upperRoman'
          ? 'upper-roman'
          : li.glyphType === 'chineseCounting'
            ? 'cjk-ideographic'
            : li.glyphType === 'checkbox'
              ? 'none'
              : wantOrdered
                ? 'decimal'
                : 'disc';
    const padLeft = li.glyphType === 'checkbox' ? '4px' : '22px';
    htmlBlocks.push(
      `<${wantTag} class="yudao-doc-list" data-list-id="${escapeXml(li.listId)}" data-glyph-type="${escapeXml(li.glyphType)}" style="margin:4pt 0 8pt;padding-left:${padLeft};list-style-type:${listStyleType};">`
    );
    openListTag = wantTag;
    openListId = li.listId;
  };

  const paraAreaByIndex = new Map<number, IDocAreaRegion>();
  for (const area of liveAreas) {
    for (let k = area.startParagraphIndex; k <= area.endParagraphIndex; k++) {
      paraAreaByIndex.set(k, area);
    }
  }
  let openAreaId: string | null = null;
  const syncAreaWrapper = (targetArea: IDocAreaRegion | undefined) => {
    const nextId = fieldsOnly ? null : (targetArea?.id ?? null);
    if (openAreaId === nextId) return;
    syncListWrapper(null);
    if (openAreaId !== null) {
      htmlBlocks.push('</section>');
      openAreaId = null;
    }
    if (targetArea && !fieldsOnly) {
      const bg = targetArea.backgroundColor || '#F9FAFB';
      const bdr = targetArea.borderColor || '#D2DAFA';
      const areaBadgeHtml = targetArea.badge
        ? renderCornerBadgeHtml(
            targetArea.badge,
            'yudao-doc-area-badge',
            `data-doc-area-badge="${escapeXml(targetArea.id)}"`
          )
        : '';
      htmlBlocks.push(
        `<section class="yudao-doc-area" data-doc-area-id="${escapeXml(targetArea.id)}" data-doc-area-name="${escapeXml(targetArea.name)}" data-doc-area-mode="${escapeXml(targetArea.mode)}" style="position:relative;margin:10pt 0;padding:10pt 12pt;background:${escapeXml(bg)};border:1px solid ${escapeXml(bdr)};border-left:3px solid ${escapeXml(bdr)};border-radius:6px;">${areaBadgeHtml}`
      );
      openAreaId = targetArea.id;
    }
  };

  while (pIdx < paragraphs.length || tIdx < tables.length) {
    const nextTbl = tIdx < tables.length ? tables[tIdx] : null;
    const nextPara = pIdx < paragraphs.length ? paragraphs[pIdx] : null;

    if (nextTbl && (!nextPara || nextTbl.startIndex <= cursor || nextPara.startIndex >= nextTbl.startIndex)) {
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.startIndex) {
        const curParaIdx = pIdx;
        const p = paragraphs[pIdx++];
        syncAreaWrapper(paraAreaByIndex.get(curParaIdx));
        syncListWrapper(p);
        htmlBlocks.push(renderParaTagHtml(p, cursor, p.startIndex, renderLinePrefix()));
        cursor = p.startIndex + 1;
      }
      syncListWrapper(null);
      const tblFirstParaIdx = pIdx;
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.endIndex) {
        pIdx++;
      }
      syncAreaWrapper(paraAreaByIndex.get(tblFirstParaIdx));

      const parsedRows = parseTableRowsInStream(stream, nextTbl.startIndex, nextTbl.endIndex);
      const tblDef = snapshot.tableSource?.[nextTbl.tableId];
      const hdrCount = resolveTableHeaderRowCount(snapshot, nextTbl.tableId);
      const repeatHdr = hdrCount > 0;
      const tblDir = getDocTableDirection(snapshot, nextTbl.tableId);
      const tblDirAttr = tblDir === 'rtl' ? ' dir="rtl"' : '';
      const tblBorderPreset = templateMeta.tableBorderPresets?.[nextTbl.tableId];
      const totalCols =
        tblDef?.tableColumns?.length || Math.max(1, ...parsedRows.map((r) => r.cells.length));

      const formatCustomEdgeCss = (edge?: IDocCellBorderEdgeSpec): string | null => {
        if (!edge) return null;
        if (edge.style === 'none' || edge.widthPt === 0) return 'none';
        const cssStyle =
          edge.style === 'double'
            ? 'double'
            : edge.style === 'dashed'
              ? 'dashed'
              : edge.style === 'dotted'
                ? 'dotted'
                : 'solid';
        const w = edge.widthPt ?? 1;
        const c = edge.color || '#cbd5e1';
        return `${w}pt ${cssStyle} ${escapeXml(c)}`;
      };

      const buildCellBorderCss = (
        rIndex: number,
        cIdx: number,
        rowSpanVal: number,
        colSpanVal: number,
        cellBorders?: IDocTableCellBorders
      ): string => {
        if (fieldsOnly) return 'border:1px solid transparent;';
        const styleTok = tblBorderPreset === 'dash' ? 'dashed' : 'solid';
        const on = `1px ${styleTok} #cbd5e1`;
        const off = '1px solid transparent';
        const isTop = rIndex === 0;
        const isBot = rIndex + Math.max(1, rowSpanVal) - 1 >= parsedRows.length - 1;
        const isLeft = cIdx === 0;
        const isRight = cIdx + Math.max(1, colSpanVal) - 1 >= totalCols - 1;

        let topCss = on;
        let botCss = on;
        let leftCss = on;
        let rightCss = on;
        if (tblBorderPreset === 'empty') {
          topCss = botCss = leftCss = rightCss = off;
        } else if (tblBorderPreset === 'external') {
          topCss = isTop ? on : off;
          botCss = isBot ? on : off;
          leftCss = isLeft ? on : off;
          rightCss = isRight ? on : off;
        } else if (tblBorderPreset === 'internal') {
          topCss = !isTop ? on : off;
          botCss = !isBot ? on : off;
          leftCss = !isLeft ? on : off;
          rightCss = !isRight ? on : off;
        }

        if (cellBorders) {
          topCss = formatCustomEdgeCss(cellBorders.top) ?? topCss;
          botCss = formatCustomEdgeCss(cellBorders.bottom) ?? botCss;
          leftCss = formatCustomEdgeCss(cellBorders.left) ?? leftCss;
          rightCss = formatCustomEdgeCss(cellBorders.right) ?? rightCss;
        }

        if (topCss === botCss && botCss === leftCss && leftCss === rightCss) {
          return `border:${topCss};`;
        }
        return `border-top:${topCss};border-bottom:${botCss};border-left:${leftCss};border-right:${rightCss};`;
      };

      const renderTr = (rSpan: (typeof parsedRows)[number], rIndex: number, isHeader: boolean) => {
        const rowDef = tblDef?.tableRows?.[rIndex];
        const tag = isHeader ? 'th' : 'td';
        const cellsHtml = rSpan.cells
          .map((cSpan, cIdx) => {
            const cDef = rowDef?.tableCells?.[cIdx];
            const master = findMergedMasterInTableRows(tblDef?.tableRows, rIndex, cIdx);
            if (
              (cDef && (cDef.rowSpan === 0 || cDef.columnSpan === 0)) ||
              (master && (master.row !== rIndex || master.col !== cIdx))
            ) {
              return '';
            }
            const effColSpan = master ? master.colSpan : (cDef?.columnSpan ?? 1);
            const effRowSpan = master ? master.rowSpan : (cDef?.rowSpan ?? 1);
            const cellProps = getDocTableCellProperties(snapshot, nextTbl.tableId, rIndex, cIdx);
            const colspanAttr = effColSpan > 1 ? ` colspan="${effColSpan}"` : '';
            const rowspanAttr = effRowSpan > 1 ? ` rowspan="${effRowSpan}"` : '';
            const bg = fieldsOnly
              ? 'transparent'
              : cellProps?.backgroundColor || cDef?.backgroundColor?.rgb || (isHeader ? '#f8fafc' : 'transparent');
            const bdrCss = buildCellBorderCss(rIndex, cIdx, effRowSpan, effColSpan, cellProps?.borders);
            const vAlignCss =
              cellProps?.verticalAlign === 'top'
                ? 'vertical-align:top;'
                : cellProps?.verticalAlign === 'bottom'
                  ? 'vertical-align:bottom;'
                  : cellProps?.verticalAlign === 'center'
                    ? 'vertical-align:middle;'
                    : '';
            const slashType = cellProps?.slashType;
            let slashSvg = '';
            if (!fieldsOnly && slashType && slashType !== 'none') {
              const lines: string[] = [];
              if (slashType === 'back' || slashType === 'both') {
                lines.push('<line x1="0" y1="0" x2="100" y2="100" stroke="#94a3b8" stroke-width="1.2" vector-effect="non-scaling-stroke"/>');
              }
              if (slashType === 'forward' || slashType === 'both') {
                lines.push('<line x1="100" y1="0" x2="0" y2="100" stroke="#94a3b8" stroke-width="1.2" vector-effect="non-scaling-stroke"/>');
              }
              slashSvg = `<svg class="yudao-cell-slash" data-slash-type="${escapeXml(slashType)}" viewBox="0 0 100 100" preserveAspectRatio="none" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none;">${lines.join('')}</svg>`;
            }
            const cellParas = paragraphs.filter(
              (cp) => cp.startIndex >= cSpan.contentStart && cp.startIndex <= cSpan.textEndExclusive
            );
            let cellInnerHtml: string;
            if (cellParas.length > 1) {
              let cCur = cSpan.contentStart;
              const pChunks: string[] = [];
              for (const cp of cellParas) {
                pChunks.push(`<div>${renderSpanHtml(cCur, cp.startIndex) || '&nbsp;'}</div>`);
                cCur = cp.startIndex + 1;
              }
              cellInnerHtml = pChunks.join('');
            } else {
              cellInnerHtml = renderSpanHtml(cSpan.contentStart, cSpan.textEndExclusive) || '&nbsp;';
            }
            return `<${tag}${colspanAttr}${rowspanAttr} style="position:relative;${bdrCss}${vAlignCss}padding:6px 8px;background:${bg};font-size:10.5pt;">${slashSvg}${cellInnerHtml}</${tag}>`;
          })
          .join('');
        return `<tr>${cellsHtml}</tr>`;
      };

      const tblPresetAttr = tblBorderPreset ? ` data-border-preset="${escapeXml(tblBorderPreset)}"` : '';
      if (repeatHdr && parsedRows.length > 0) {
        const clampedHdr = Math.min(hdrCount, parsedRows.length);
        const headHtml = `<thead>${parsedRows
          .slice(0, clampedHdr)
          .map((r, i) => renderTr(r, i, true))
          .join('')}</thead>`;
        const bodyHtml = `<tbody>${parsedRows
          .slice(clampedHdr)
          .map((r, i) => renderTr(r, clampedHdr + i, false))
          .join('')}</tbody>`;
        htmlBlocks.push(
          `<table${tblDirAttr}${tblPresetAttr} style="width:100%;border-collapse:collapse;margin:8pt 0 12pt;">${headHtml}${bodyHtml}</table>`
        );
      } else {
        const rowsHtml = parsedRows.map((r, i) => renderTr(r, i, false)).join('');
        htmlBlocks.push(
          `<table${tblDirAttr}${tblPresetAttr} style="width:100%;border-collapse:collapse;margin:8pt 0 12pt;"><tbody>${rowsHtml}</tbody></table>`
        );
      }

      cursor = nextTbl.endIndex;
      tIdx++;
      continue;
    }

    if (nextPara) {
      const curParaIdx = pIdx;
      pIdx++;
      syncAreaWrapper(paraAreaByIndex.get(curParaIdx));
      syncListWrapper(nextPara);
      htmlBlocks.push(
        renderParaTagHtml(nextPara, Math.max(0, cursor), nextPara.startIndex, renderLinePrefix())
      );
      cursor = nextPara.startIndex + 1;
    }
  }
  syncListWrapper(null);
  syncAreaWrapper(undefined);

  const estPageBreaks = (stream.match(/\f/g) ?? []).length;
  const estPageCount = Math.max(1, estPageBreaks + 1);
  const startPgNo = Math.max(1, effPrintCfg.startPageNo ?? 1);
  const toCnNum = (n: number): string => {
    const d = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
    if (n <= 0) return '零';
    if (n < 10) return d[n];
    if (n === 10) return '十';
    if (n < 20) return `十${d[n % 10]}`;
    if (n < 100) return `${d[Math.floor(n / 10)]}十${n % 10 === 0 ? '' : d[n % 10]}`;
    return String(n);
  };
  const fmtPgNum = (n: number) =>
    effPrintCfg.pageNumberType === 'chinese' ? toCnNum(n) : String(n);
  const resolvedWmText = effPrintCfg.watermarkText
    ? effPrintCfg.watermarkText
        .replace(/\{pageNo\}/g, fmtPgNum(startPgNo))
        .replace(/\{pageCount\}/g, fmtPgNum(estPageCount))
    : '';

  const wmLayer = effPrintCfg.watermarkLayer ?? 'behind';
  const wmZIndex = wmLayer === 'front' ? 50 : 0;
  const textWmColor = effPrintCfg.watermarkColor || '#334155';
  const textWmOpacity = Math.max(0.02, Math.min(1, effPrintCfg.watermarkOpacity ?? 0.12));
  const textWmFsPt = Math.max(10, effPrintCfg.watermarkFontSizePt ?? 16);
  const textWmRotDeg = effPrintCfg.watermarkRotationDeg ?? -28;
  const textWmRepeat = effPrintCfg.watermarkRepeat !== false;
  const textWmGapPt = Math.max(16, effPrintCfg.watermarkGapPt ?? 48);

  const textWmHtml =
    resolvedWmText && !fieldsOnly
      ? textWmRepeat
        ? `<div class="yudao-doc-watermark" data-watermark-layer="${wmLayer}" style="position:fixed;inset:0;pointer-events:none;z-index:${wmZIndex};display:grid;grid-template-columns:repeat(3,1fr);gap:${textWmGapPt}pt;padding:36pt;opacity:${textWmOpacity};">
        ${Array.from({ length: 12 })
          .map(
            () =>
              `<span style="transform:rotate(${textWmRotDeg}deg);font-size:${textWmFsPt}pt;font-weight:700;color:${escapeXml(textWmColor)};white-space:nowrap;">${escapeXml(resolvedWmText)}</span>`
          )
          .join('')}
      </div>`
        : `<div class="yudao-doc-watermark" data-watermark-layer="${wmLayer}" style="position:fixed;inset:0;pointer-events:none;z-index:${wmZIndex};display:flex;align-items:center;justify-content:center;opacity:${textWmOpacity};">
        <span style="transform:rotate(${textWmRotDeg}deg);font-size:${textWmFsPt}pt;font-weight:700;color:${escapeXml(textWmColor)};white-space:nowrap;">${escapeXml(resolvedWmText)}</span>
      </div>`
      : '';

  const imageWmOpacity = Math.max(
    0.02,
    Math.min(1, effPrintCfg.imageWatermarkOpacity ?? effPrintCfg.watermarkOpacity ?? 0.16)
  );
  const imageWmRot = effPrintCfg.imageWatermarkRotationDeg ?? effPrintCfg.watermarkRotationDeg ?? 0;
  const imageWmGap = Math.max(16, effPrintCfg.imageWatermarkGapPt ?? 64);
  const imageWmRepeat = effPrintCfg.imageWatermarkRepeat ?? effPrintCfg.watermarkRepeat ?? false;
  const imageWmHtml =
    effPrintCfg.imageWatermarkDataUrl && !fieldsOnly
      ? imageWmRepeat
        ? `<div class="yudao-doc-watermark yudao-doc-image-watermark" data-watermark-layer="${wmLayer}" style="position:fixed;inset:0;pointer-events:none;z-index:${wmZIndex};display:grid;grid-template-columns:repeat(3,1fr);gap:${imageWmGap}pt;padding:36pt;opacity:${imageWmOpacity};">
        ${Array.from({ length: 9 })
          .map(
            () =>
              `<img src="${escapeXml(effPrintCfg.imageWatermarkDataUrl!)}" alt="Watermark" style="max-width:140pt;max-height:90pt;object-fit:contain;transform:rotate(${imageWmRot}deg);"/>`
          )
          .join('')}
      </div>`
        : `<div class="yudao-doc-watermark yudao-doc-image-watermark" data-watermark-layer="${wmLayer}" style="position:fixed;inset:0;pointer-events:none;z-index:${wmZIndex};display:flex;align-items:center;justify-content:center;opacity:${imageWmOpacity};">
        <img src="${escapeXml(effPrintCfg.imageWatermarkDataUrl)}" alt="Watermark" style="max-width:65%;max-height:65%;object-fit:contain;${imageWmRot ? `transform:rotate(${imageWmRot}deg);` : ''}"/>
      </div>`
      : '';

  const watermarkHtml = `${imageWmHtml}${textWmHtml}`;

  const sigImgUrl = printOptions?.signatureImageDataUrl ?? effPrintCfg.signatureImageDataUrl;
  const straddleSealHtml = printOptions?.straddleSealText
    ? `<div class="yudao-straddle-seal" style="position:fixed;right:-58px;top:38%;width:116px;height:116px;pointer-events:none;z-index:12;opacity:0.86;">
        <svg viewBox="0 0 120 120" width="116" height="116" xmlns="http://www.w3.org/2000/svg">
          <circle cx="60" cy="60" r="54" fill="none" stroke="#dc2626" stroke-width="3.5"/>
          <circle cx="60" cy="60" r="49" fill="none" stroke="#dc2626" stroke-width="1"/>
          <polygon points="60,36 65,50 80,50 68,59 72,73 60,64 48,73 52,59 40,50 55,50" fill="#dc2626"/>
          <text x="60" y="27" text-anchor="middle" fill="#dc2626" font-size="10.5" font-weight="800">${escapeXml(printOptions.straddleSealText.slice(0, 10))}</text>
          <text x="60" y="96" text-anchor="middle" fill="#dc2626" font-size="9.5" font-weight="700">合同骑缝专用章</text>
        </svg>
      </div>`
    : '';

  const signatureHtml = sigImgUrl
    ? `<div class="yudao-doc-signature" style="margin-top:18pt;display:flex;justify-content:flex-end;align-items:center;gap:12px;">
        <span style="font-size:10.5pt;color:${fieldsOnly ? 'transparent' : '#334155'};font-weight:600;">签署人手写签名：</span>
        <img src="${escapeXml(sigImgUrl)}" alt="手写签名" style="height:54px;max-width:180px;object-fit:contain;${fieldsOnly ? '' : 'border-bottom:1px solid #94a3b8;padding-bottom:2px;'}"/>
      </div>`
    : '';

  const redHeaderHtml =
    printOptions?.redHeaderTitle && !fieldsOnly
      ? `<div style="text-align:center;margin-bottom:18pt;">
        <div style="color:#dc2626;font-size:22pt;font-weight:800;letter-spacing:2px;font-family:'STZhongsong','SimSun',serif;">${escapeXml(printOptions.redHeaderTitle)}</div>
        <div style="margin-top:8pt;border-top:2.5px solid #dc2626;border-bottom:1px solid #dc2626;height:3px;"></div>
      </div>`
      : '';

  const htmlFootnotes = !fieldsOnly ? liveNotes.filter((n) => n.noteType === 'footnote') : [];
  const htmlEndnotes = !fieldsOnly ? liveNotes.filter((n) => n.noteType === 'endnote') : [];
  const footnotesSectionHtml =
    htmlFootnotes.length > 0
      ? `<aside class="yudao-doc-footnotes" style="margin-top:20pt;padding-top:10pt;border-top:1px solid #94A3B8;font-size:9.5pt;color:#4E5565;">
        <ol style="margin:0;padding-left:20px;">${htmlFootnotes
          .map(
            (fn) =>
              `<li id="fn-${fn.number}" value="${fn.number}" style="margin-bottom:4pt;line-height:1.5;">${escapeXml(fn.text)} <a href="#fnref-${fn.number}" aria-label="返回引用处" style="color:#2C53F1;text-decoration:none;margin-left:4px;">&#8593;</a></li>`
          )
          .join('')}</ol>
      </aside>`
      : '';
  const endnotesSectionHtml =
    htmlEndnotes.length > 0
      ? `<aside class="yudao-doc-endnotes" style="margin-top:16pt;padding-top:10pt;border-top:1px dashed #CBD5E1;font-size:9.5pt;color:#4E5565;">
        <div style="font-weight:700;margin-bottom:4pt;color:#1B1C1F;">尾注</div>
        <ol style="margin:0;padding-left:20px;">${htmlEndnotes
          .map(
            (en) =>
              `<li id="en-${en.number}" value="${en.number}" style="margin-bottom:4pt;line-height:1.5;">${escapeXml(en.text)} <a href="#enref-${en.number}" aria-label="返回引用处" style="color:#2C53F1;text-decoration:none;margin-left:4px;">&#8593;</a></li>`
          )
          .join('')}</ol>
      </aside>`
      : '';

  const commentsSectionHtml =
    effPrintCfg.includeComments && !fieldsOnly && liveComments.length > 0
      ? `<aside class="yudao-doc-comments" style="margin-top:18pt;padding-top:10pt;border-top:1px solid #E3E5EA;font-size:9.5pt;color:#31363F;">
        <div style="font-weight:700;margin-bottom:6pt;color:#1B1C1F;">文档批注 (${liveComments.length})</div>
        <ol style="margin:0;padding-left:20px;">${liveComments
          .map((cmt, cIdx) => {
            const statusLabel = cmt.resolved ? ' [已解决]' : '';
            const quoteHtml = cmt.quoteText
              ? `<span style="color:#7D8698;margin-right:6px;">「${escapeXml(cmt.quoteText)}」</span>`
              : '';
            const repliesHtml =
              cmt.replies && cmt.replies.length > 0
                ? `<ul style="margin:4pt 0 0;padding-left:16px;color:#4E5565;">${cmt.replies
                    .map(
                      (rep) =>
                        `<li><strong>${escapeXml(rep.author)}:</strong> ${escapeXml(rep.content)}</li>`
                    )
                    .join('')}</ul>`
                : '';
            return `<li id="cmt-${cIdx + 1}" data-comment-id="${escapeXml(cmt.id)}" style="margin-bottom:6pt;line-height:1.5;">${quoteHtml}<strong>${escapeXml(cmt.author)}${statusLabel}:</strong> ${escapeXml(cmt.content)} <a href="#cmtref-${cIdx + 1}" style="color:#2C53F1;text-decoration:none;margin-left:4px;">&#8593;</a>${repliesHtml}</li>`;
          })
          .join('')}</ol>
      </aside>`
      : '';

  const pageNumberLabel = effPrintCfg.pageNumberFormat
    ? effPrintCfg.pageNumberFormat
        .replace(/\{pageNo\}/g, fmtPgNum(startPgNo))
        .replace(/\{pageCount\}/g, fmtPgNum(estPageCount))
    : 'A4 矢量排版输出';
  const showFooterNow =
    printOptions?.showPageFooter !== false &&
    !fieldsOnly &&
    (effPrintCfg.fromPageNo === undefined || 1 >= effPrintCfg.fromPageNo);
  const footerJustify =
    effPrintCfg.pageNumberFormat && effPrintCfg.pageNumberAlign === 'center'
      ? 'justify-content:center;gap:16px;'
      : 'justify-content:space-between;';
  const footerHtml = showFooterNow
    ? `<div style="margin-top:24pt;padding-top:8pt;border-top:1px solid #e2e8f0;display:flex;${footerJustify}font-size:9.5pt;color:#64748b;">
          <span>文档标题：${escapeXml(snapshot.title || '标准合同文书')}</span>
          <span>${escapeXml(pageNumberLabel)}</span>
        </div>`
    : '';

  const mainBadgeHtml =
    liveMainBadge && !fieldsOnly
      ? renderCornerBadgeHtml(liveMainBadge, 'yudao-doc-main-badge', 'data-doc-main-badge="true"')
      : '';

  const graffitiStrokes = !fieldsOnly ? (templateMeta.graffitiStrokes ?? []) : [];
  const graffitiHtml =
    graffitiStrokes.length > 0
      ? `<svg class="yudao-doc-graffiti-layer" data-graffiti-count="${graffitiStrokes.length}" viewBox="0 0 595.28 841.89" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none;z-index:10;">${graffitiStrokes
          .map((s) => {
            const pts = s.points.map((pt) => `${pt.xPt.toFixed(1)},${pt.yPt.toFixed(1)}`).join(' ');
            return `<polyline points="${pts}" fill="none" stroke="${escapeXml(s.color)}" stroke-width="${s.widthPt}" stroke-linecap="round" stroke-linejoin="round"/>`;
          })
          .join('')}</svg>`
      : '';

  const colCfg = getColumnGroupConfigFromSnapshot(snapshot);
  const contentBodyHtml =
    colCfg && colCfg.columnCount > 1 && !fieldsOnly
      ? `<div class="yudao-doc-columns" data-column-count="${colCfg.columnCount}" style="column-count:${colCfg.columnCount};column-gap:${colCfg.gapPt}pt;${colCfg.separatorLine ? 'column-rule:1px solid #CBD5E1;' : ''}">\n${htmlBlocks.join('\n')}\n</div>`
      : htmlBlocks.join('\n');

  const bodyLeftPad = effPrintCfg.showLineNumbers && !fieldsOnly ? 'padding-left:36px;' : '';
  const pbCfg = !fieldsOnly ? effPrintCfg.pageBorder : undefined;
  const pageBorderCss =
    pbCfg && pbCfg.style !== 'none'
      ? `border:${pbCfg.widthPt || 1}pt ${pbCfg.style === 'double' ? 'double' : pbCfg.style === 'dashed' ? 'dashed' : 'solid'} ${escapeXml(pbCfg.color || '#2C53F1')};padding:${pbCfg.marginPt ?? 24}pt;`
      : '';
  const bodyAttr = fieldsOnly ? ' data-print-fields-only="true"' : '';
  const isLandscape =
    templateMeta.sectionOrientations?.__trailing__ === 'landscape' ||
    (snapshot.documentStyle?.pageSize?.width ?? 595) >
      (snapshot.documentStyle?.pageSize?.height ?? 842);

  return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8">
  <title>${escapeXml(snapshot.title || 'Document')}</title>
  <style>
    @page { size: A4 ${isLandscape ? 'landscape' : 'portrait'}; margin: 18mm 20mm; }
    thead { display: table-header-group; }
    tr { break-inside: avoid; page-break-inside: avoid; }
    @media print { body { margin: 0 !important; max-width: none !important; } }
  </style>
</head>
<body${bodyAttr} style="position:relative;max-width:${isLandscape ? '980px' : '720px'};margin:32px auto;${pageBorderCss}${bodyLeftPad}font-family:'PingFang SC','Microsoft YaHei',sans-serif;color:#0f172a;">
${watermarkHtml}
<div class="yudao-doc-body-layer" style="position:relative;z-index:2;">
${mainBadgeHtml}
${graffitiHtml}
${straddleSealHtml}
${redHeaderHtml}
${contentBodyHtml}
${footnotesSectionHtml}
${endnotesSectionHtml}
${commentsSectionHtml}
${signatureHtml}
${footerHtml}
</div>
</body>
</html>`;
}

async function extractAllDocxZipEntries(bytes: Uint8Array): Promise<Map<string, Uint8Array>> {
  if (!bytes || bytes.length < 22) {
    throw new DocxImportError('INVALID_ZIP', '无效的 DOCX 文件：字节长度不足，不是合法的 ZIP 归档（建议改用服务端导入或检查文件是否损坏）');
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const decoder = new TextDecoder();

  let eocdOffset = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) {
    throw new DocxImportError('INVALID_ZIP', '无效的 DOCX 文件：未找到 ZIP 中央目录签名（不是标准 .docx 格式）');
  }

  const entryCount = view.getUint16(eocdOffset + 10, true);
  let cdOffset = view.getUint32(eocdOffset + 16, true);
  const out = new Map<string, Uint8Array>();

  for (let idx = 0; idx < entryCount && cdOffset + 46 <= bytes.length; idx++) {
    if (view.getUint32(cdOffset, true) !== 0x02014b50) {
      throw new DocxImportError('CORRUPT_ARCHIVE', 'DOCX 归档中央目录损坏，无法安全解析');
    }
    const method = view.getUint16(cdOffset + 10, true);
    const compSize = view.getUint32(cdOffset + 20, true);
    const nameLen = view.getUint16(cdOffset + 28, true);
    const extraLen = view.getUint16(cdOffset + 30, true);
    const commentLen = view.getUint16(cdOffset + 32, true);
    const localHeaderOffset = view.getUint32(cdOffset + 42, true);
    const name = decoder.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));

    if (localHeaderOffset + 30 > bytes.length) {
      throw new DocxImportError('CORRUPT_ARCHIVE', `DOCX 条目偏移越界: ${name}`);
    }
    const localNameLen = view.getUint16(localHeaderOffset + 26, true);
    const localExtraLen = view.getUint16(localHeaderOffset + 28, true);
    const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
    if (dataStart + compSize > bytes.length) {
      throw new DocxImportError('CORRUPT_ARCHIVE', `DOCX 条目数据损坏或不完整: ${name}`);
    }
    const rawSlice = bytes.subarray(dataStart, dataStart + compSize);

    if (method === 0) {
      out.set(name, new Uint8Array(rawSlice));
    } else if (method === 8) {
      if (typeof DecompressionStream !== 'undefined') {
        try {
          const ds = new DecompressionStream('deflate-raw');
          const decompressed = await new Response(
            new Blob([new Uint8Array(rawSlice)]).stream().pipeThrough(ds)
          ).arrayBuffer();
          out.set(name, new Uint8Array(decompressed));
        } catch {
          try {
            out.set(name, inflateRawSync(new Uint8Array(rawSlice), true));
          } catch (fallbackErr: any) {
            throw new DocxImportError(
              'CORRUPT_ARCHIVE',
              `DOCX 压缩流解压失败 (${name}): ${fallbackErr?.message || String(fallbackErr)}`
            );
          }
        }
      } else {
        try {
          out.set(name, inflateRawSync(new Uint8Array(rawSlice), true));
        } catch (err: any) {
          throw new DocxImportError(
            'CORRUPT_ARCHIVE',
            `DOCX 压缩流解压失败 (${name}): ${err?.message || String(err)}`
          );
        }
      }
    } else {
      throw new DocxImportError(
        'DECOMPRESSION_UNSUPPORTED',
        `不支持的 ZIP 压缩算法 (method=${method})，请改用「服务端处理」导入`
      );
    }

    cdOffset += 46 + nameLen + extraLen + commentLen;
  }

  return out;
}

interface IParsedThemeFonts {
  majorLatin?: string;
  minorLatin?: string;
  majorEastAsia?: string;
  minorEastAsia?: string;
}

function parseThemeFontsFromXml(themeXml: string): IParsedThemeFonts {
  const extractSlot = (tag: 'majorFont' | 'minorFont') => {
    const block = themeXml.match(new RegExp(`<a:${tag}[\\s>][\\s\\S]*?<\\/a:${tag}>`))?.[0] || '';
    if (!block) return {};
    const latin = block.match(/<a:latin\b[^>]*\btypeface="([^"]*)"/)?.[1]?.trim() || undefined;
    const eaDirect = block.match(/<a:ea\b[^>]*\btypeface="([^"]*)"/)?.[1]?.trim() || undefined;
    const hans =
      block.match(/<a:font\b[^>]*\bscript="Hans"[^>]*\btypeface="([^"]+)"/)?.[1]?.trim() ||
      block.match(/<a:font\b[^>]*\btypeface="([^"]+)"[^>]*\bscript="Hans"/)?.[1]?.trim() ||
      undefined;
    return {
      latin: latin ? unescapeXml(latin) : undefined,
      eastAsia: eaDirect ? unescapeXml(eaDirect) : hans ? unescapeXml(hans) : undefined,
    };
  };
  const major = extractSlot('majorFont');
  const minor = extractSlot('minorFont');
  return {
    ...(major.latin ? { majorLatin: major.latin } : {}),
    ...(minor.latin ? { minorLatin: minor.latin } : {}),
    ...(major.eastAsia ? { majorEastAsia: major.eastAsia } : {}),
    ...(minor.eastAsia ? { minorEastAsia: minor.eastAsia } : {}),
  };
}

function resolveThemeFontToken(
  token: string | undefined,
  theme?: IParsedThemeFonts
): string | undefined {
  if (!token || !theme) return undefined;
  const lower = token.toLowerCase();
  if (lower === 'majoreastasia') return theme.majorEastAsia || theme.majorLatin;
  if (lower === 'minoreastasia') return theme.minorEastAsia || theme.minorLatin;
  if (lower.startsWith('major')) return theme.majorLatin;
  if (lower.startsWith('minor')) return theme.minorLatin;
  return undefined;
}

function mergeDocTextStyles(
  base: ITextStyle | undefined,
  override: ITextStyle | undefined
): ITextStyle | undefined {
  if (!base && !override) return undefined;
  if (!base) return override ? { ...override } : undefined;
  if (!override) return { ...base };
  const baseRF = (base as any).yudaoRFonts as
    | { ascii?: string; hAnsi?: string; eastAsia?: string; cs?: string; hint?: string }
    | undefined;
  const overRF = (override as any).yudaoRFonts as
    | { ascii?: string; hAnsi?: string; eastAsia?: string; cs?: string; hint?: string }
    | undefined;
  const mergedRF =
    baseRF || overRF
      ? {
          ...(baseRF ?? {}),
          ...(overRF ?? {}),
        }
      : undefined;
  const merged: ITextStyle = {
    ...base,
    ...override,
  };
  if (mergedRF) {
    (merged as any).yudaoRFonts = mergedRF;
    const latin = mergedRF.ascii || mergedRF.hAnsi || mergedRF.cs;
    const ea = override.eastAsiaFontFamily || base.eastAsiaFontFamily || mergedRF.eastAsia;
    if (ea) merged.eastAsiaFontFamily = ea;
    if (latin) merged.ff = latin;
    else if (ea) merged.ff = ea;
  }
  return merged;
}

function parseRunStyleFromXml(
  rXml: string,
  themeFonts?: IParsedThemeFonts
): ITextStyle | undefined {
  const rPrMatch = rXml.startsWith('<w:rPr')
    ? [rXml]
    : rXml.match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/);
  if (!rPrMatch) return undefined;
  const rPr = rPrMatch[0];
  const style: ITextStyle = {};
  let hasAny = false;

  if (/<w:b(?:\s|\/|>)/.test(rPr) && !/<w:b\s[^>]*w:val="(?:0|false)"/.test(rPr)) {
    style.bl = 1;
    hasAny = true;
  }
  if (/<w:i(?:\s|\/|>)/.test(rPr) && !/<w:i\s[^>]*w:val="(?:0|false)"/.test(rPr)) {
    style.it = 1;
    hasAny = true;
  }
  const uMatch = rPr.match(/<w:u\b([^>]*)\/?>/);
  if (uMatch && !/\bw:val="none"/.test(uMatch[1] || '')) {
    const uAttrs = uMatch[1] || '';
    const uRaw = (uAttrs.match(/\bw:val="([^"]+)"/)?.[1] || 'single').toLowerCase();
    const uCol = uAttrs.match(/\bw:color="([0-9a-fA-F]{6})"/)?.[1];
    let decType = TextDecoration.SINGLE;
    let customStyle: string | undefined;
    if (uRaw === 'double') {
      decType = TextDecoration.DOUBLE;
      customStyle = 'double';
    } else if (uRaw.includes('dash')) {
      decType = TextDecoration.DASH;
      customStyle = 'dashed';
    } else if (uRaw.includes('dot')) {
      decType = TextDecoration.DOTTED;
      customStyle = 'dotted';
    } else if (uRaw.includes('wave')) {
      decType = TextDecoration.WAVE;
      customStyle = 'wave';
    }
    style.ul = {
      s: 1,
      t: decType,
      ...(customStyle ? { style: customStyle } : {}),
      ...(uCol ? { c: 1, cl: { rgb: `#${uCol.toUpperCase()}` } } : {}),
    } as ITextStyle['ul'];
    hasAny = true;
  }
  if (/<w:strike(?:\s|\/|>)/.test(rPr) && !/<w:strike\s[^>]*w:val="(?:0|false)"/.test(rPr)) {
    style.st = { s: 1 };
    hasAny = true;
  }
  const vaMatch = rPr.match(/<w:vertAlign\s[^>]*w:val="([^"]+)"/);
  if (vaMatch) {
    if (vaMatch[1] === 'superscript') {
      style.va = 3;
      hasAny = true;
    } else if (vaMatch[1] === 'subscript') {
      style.va = 2;
      hasAny = true;
    }
  }
  const szMatch =
    rPr.match(/<w:sz\b[^>]*w:val="(\d+)"/) || rPr.match(/<w:szCs\b[^>]*w:val="(\d+)"/);
  if (szMatch) {
    style.fs = Math.max(6, Math.round((Number(szMatch[1]) / 2) * 100) / 100);
    hasAny = true;
  }
  const rFontsMatch = rPr.match(/<w:rFonts\b([^>]*)\/?>/);
  if (rFontsMatch) {
    const rfAttrs = rFontsMatch[1] || '';
    const rawAscii = rfAttrs.match(/\bw:ascii="([^"]+)"/)?.[1];
    const rawHAnsi = rfAttrs.match(/\bw:hAnsi="([^"]+)"/)?.[1];
    const rawEa = rfAttrs.match(/\bw:eastAsia="([^"]+)"/)?.[1];
    const rawCs = rfAttrs.match(/\bw:cs="([^"]+)"/)?.[1];
    const rawHint = rfAttrs.match(/\bw:hint="([^"]+)"/)?.[1];
    const ascii =
      (rawAscii ? unescapeXml(rawAscii) : undefined) ??
      resolveThemeFontToken(rfAttrs.match(/\bw:asciiTheme="([^"]+)"/)?.[1], themeFonts);
    const hAnsi =
      (rawHAnsi ? unescapeXml(rawHAnsi) : undefined) ??
      resolveThemeFontToken(rfAttrs.match(/\bw:hAnsiTheme="([^"]+)"/)?.[1], themeFonts);
    const eastAsia =
      (rawEa ? unescapeXml(rawEa) : undefined) ??
      resolveThemeFontToken(rfAttrs.match(/\bw:eastAsiaTheme="([^"]+)"/)?.[1], themeFonts);
    const cs =
      (rawCs ? unescapeXml(rawCs) : undefined) ??
      resolveThemeFontToken(rfAttrs.match(/\bw:csTheme="([^"]+)"/)?.[1], themeFonts);
    const hint = rawHint ? unescapeXml(rawHint) : undefined;
    const latin = ascii || hAnsi || cs;
    if (eastAsia) {
      style.eastAsiaFontFamily = eastAsia;
      hasAny = true;
    }
    if (latin) {
      style.ff = latin;
      hasAny = true;
    } else if (eastAsia) {
      style.ff = eastAsia;
      hasAny = true;
    }
    if (hint === 'default' || hint === 'eastAsia' || hint === 'cs') {
      style.fontHint = hint;
      hasAny = true;
    }
    const yudaoRFonts: Record<string, string> = {};
    if (ascii) yudaoRFonts.ascii = ascii;
    if (hAnsi) yudaoRFonts.hAnsi = hAnsi;
    if (eastAsia) yudaoRFonts.eastAsia = eastAsia;
    if (cs) yudaoRFonts.cs = cs;
    if (hint) yudaoRFonts.hint = hint;
    if (Object.keys(yudaoRFonts).length > 0) {
      (style as any).yudaoRFonts = yudaoRFonts;
    }
  }
  const colorMatch = rPr.match(/<w:color\s[^>]*w:val="([0-9a-fA-F]{6})"/);
  if (colorMatch) {
    style.cl = { rgb: `#${colorMatch[1]}` };
    hasAny = true;
  }
  const shdMatch = rPr.match(/<w:shd\s[^>]*w:fill="([0-9a-fA-F]{6})"/);
  if (shdMatch) {
    style.bg = { rgb: `#${shdMatch[1]}` };
    hasAny = true;
  }

  return hasAny ? style : undefined;
}

/**
 * Balanced inline tokenizer for `<w:p>` or `<w:sdtContent>` so nested `<w:sdt>` (e.g. inside `<w:group/>`) never truncates!
 */
function tokenizeParagraphInlineChunks(xml: string): string[] {
  const out: string[] = [];
  let pos = 0;
  const openRe =
    /<w:(bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|hyperlink|fldSimple|sdt|ins|del|r)(?=[\s/>])/g;
  while (pos < xml.length) {
    openRe.lastIndex = pos;
    const m = openRe.exec(xml);
    if (!m) break;
    const tag = m[1];
    const start = m.index;
    const gtIdx = xml.indexOf('>', start);
    if (gtIdx < 0) break;
    if (xml[gtIdx - 1] === '/') {
      out.push(xml.slice(start, gtIdx + 1));
      pos = gtIdx + 1;
      continue;
    }
    if (tag === 'sdt') {
      const sdtTagRe = /<\/?w:sdt(?=[\s/>])[^>]*>/g;
      sdtTagRe.lastIndex = gtIdx + 1;
      let depth = 1;
      let endPos = xml.length;
      let sm: RegExpExecArray | null;
      while ((sm = sdtTagRe.exec(xml)) !== null) {
        const sFull = sm[0];
        if (sFull.endsWith('/>')) continue;
        depth += sFull.startsWith('</') ? -1 : 1;
        if (depth === 0) {
          endPos = sm.index + sFull.length;
          break;
        }
      }
      out.push(xml.slice(start, endPos));
      pos = endPos;
      continue;
    }
    const closeToken = `</w:${tag}>`;
    const closeIdx = xml.indexOf(closeToken, gtIdx + 1);
    if (closeIdx < 0) {
      pos = gtIdx + 1;
      continue;
    }
    out.push(xml.slice(start, closeIdx + closeToken.length));
    pos = closeIdx + closeToken.length;
  }
  return out;
}

interface IParsedOoxmlCommentInfo {
  id: string;
  author: string;
  createdAt: string;
  initials: string;
  content: string;
  resolved: boolean;
  replies: IDocCommentReply[];
}

interface INumberingImportContext {
  numIdToInfo: Map<number, { listId: string; glyphType: DocListGlyphType; levels?: Record<number, DocListGlyphType> }>;
  docUnitId: string;
  commentsMap?: Map<string, IParsedOoxmlCommentInfo>;
  openedCommentIds?: Set<string>;
  themeFonts?: IParsedThemeFonts;
}

interface IDocImportWarningsCounter {
  floatingImages: number;
  dynamicFields?: number;
  pctCellMargins?: number;
}

function extractDrawingFromXmlChunk(
  chunk: string,
  relsMap: Map<string, string>,
  entries: Map<string, Uint8Array>,
  collectedDrawings: Record<string, any>,
  inlineBlocksQueue: Array<{ blockId: string }>,
  warningsCounter: IDocImportWarningsCounter,
  docUnitId: string
): { blockId: string; dataUri: string } | null {
  const isAnchor = /<wp:anchor[\s>]/.test(chunk);
  if (isAnchor) {
    warningsCounter.floatingImages++;
  }

  // Native Word OOXML Chart (`<c:chart r:id="..."/>` -> `word/charts/chartN.xml`)
  const chartRelMatch = chunk.match(/<c:chart\b[^>]*\br:id="([^"]+)"/);
  if (chartRelMatch) {
    const targetRel = relsMap.get(chartRelMatch[1]);
    const zipKey = targetRel
      ? targetRel.startsWith('word/')
        ? targetRel
        : `word/${targetRel.replace(/^\.\//, '')}`
      : '';
    const chartBytes = zipKey ? entries.get(zipKey) : undefined;
    if (chartBytes) {
      const chartXml = new TextDecoder().decode(chartBytes);
      const docPrName = chunk.match(/<wp:docPr\s[^>]*name="([^"]+)"/)?.[1];
      let blockId =
        docPrName && !/^Chart\s*\d*$/i.test(docPrName.trim())
          ? unescapeXml(docPrName)
          : `chart_${generateRandomId(6)}`;
      if (collectedDrawings[blockId]) {
        blockId = `${blockId}_${generateRandomId(4)}`;
      }
      const extMatch = chunk.match(/<wp:extent\s[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
      const wPt = extMatch ? Math.round((Number(extMatch[1]) / 12700) * 100) / 100 : 360;
      const hPt = extMatch ? Math.round((Number(extMatch[2]) / 12700) * 100) / 100 : 220;
      const parsedChart = parseOoxmlChartSpaceXml(chartXml, blockId, wPt, hPt);
      const rendered = renderDocChartToSvgDataUri(parsedChart);

      collectedDrawings[blockId] = {
        unitId: docUnitId,
        subUnitId: docUnitId,
        drawingId: blockId,
        drawingType: 0,
        imageSourceType: 'BASE64',
        source: rendered.dataUri,
        title: parsedChart.title || blockId,
        description: '',
        layoutType: PositionedObjectLayoutType.INLINE,
        behindDoc: BooleanNumber.FALSE,
        wrapText: WrapTextType.BOTH_SIDES,
        distT: 0,
        distB: 0,
        distL: 0,
        distR: 0,
        transform: {
          width: rendered.widthPt,
          height: rendered.heightPt,
          flipX: false,
          flipY: false,
          angle: 0,
          skewX: 0,
          skewY: 0,
          left: 0,
          top: 0,
        },
        docTransform: {
          size: { width: rendered.widthPt, height: rendered.heightPt },
          positionH: { relativeFrom: ObjectRelativeFromH.COLUMN, posOffset: 0 },
          positionV: { relativeFrom: ObjectRelativeFromV.PARAGRAPH, posOffset: 0 },
          angle: 0,
          wrapText: WrapTextType.BOTH_SIDES,
        },
        yudaoParsedChart: parsedChart,
      };
      inlineBlocksQueue.push({ blockId });
      return { blockId, dataUri: rendered.dataUri };
    }
  }

  const embedMatch = chunk.match(/r:embed="([^"]+)"/);
  if (!embedMatch) return null;
  const targetRel = relsMap.get(embedMatch[1]);
  const zipKey = targetRel
    ? targetRel.startsWith('word/')
      ? targetRel
      : `word/${targetRel.replace(/^\.\//, '')}`
    : '';
  const imgBytes = zipKey ? entries.get(zipKey) : undefined;
  if (!imgBytes) return null;

  const ext = (zipKey.split('.').pop() || 'png').toLowerCase();
  const mime =
    ext === 'jpg' || ext === 'jpeg'
      ? 'image/jpeg'
      : ext === 'svg'
        ? 'image/svg+xml'
        : `image/${ext}`;
  const docPrName = chunk.match(/<wp:docPr\s[^>]*name="([^"]+)"/)?.[1];
  let blockId =
    docPrName && !docPrName.startsWith('Picture_') && !docPrName.startsWith('Picture ')
      ? unescapeXml(docPrName)
      : `img_${generateRandomId(6)}`;
  if (collectedDrawings[blockId]) {
    blockId = `${blockId}_${generateRandomId(4)}`;
  }
  const extMatch = chunk.match(/<wp:extent\s[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
  const wPt = extMatch ? Math.round((Number(extMatch[1]) / 12700) * 100) / 100 : 140;
  const hPt = extMatch ? Math.round((Number(extMatch[2]) / 12700) * 100) / 100 : 90;
  const srcRectMatch = chunk.match(/<a:srcRect\b([^>]*)\/?>/);
  const rotMatch = chunk.match(/<a:xfrm\b[^>]*rot="(-?\d+)"/);
  const parsedTransform: IDocImageTransformSpec = {};
  if (srcRectMatch) {
    const sAttrs = srcRectMatch[1] || '';
    const l = Number(sAttrs.match(/\bl="(-?\d+)"/)?.[1] ?? 0) / 1000;
    const t = Number(sAttrs.match(/\bt="(-?\d+)"/)?.[1] ?? 0) / 1000;
    const r = Number(sAttrs.match(/\br="(-?\d+)"/)?.[1] ?? 0) / 1000;
    const b = Number(sAttrs.match(/\bb="(-?\d+)"/)?.[1] ?? 0) / 1000;
    parsedTransform.crop = { left: l, top: t, right: r, bottom: b };
  }
  const rotDeg = rotMatch ? Math.round((Number(rotMatch[1]) / 60000) * 100) / 100 : 0;
  if (rotMatch) {
    parsedTransform.rotationDeg = rotDeg;
  }

  const containerTag = chunk.match(/<wp:(?:inline|anchor)\b([^>]*)>/)?.[1] || '';
  const distTPt = Math.round((Number(containerTag.match(/\bdistT="(\d+)"/)?.[1] ?? 0) / 12700) * 100) / 100;
  const distBPt = Math.round((Number(containerTag.match(/\bdistB="(\d+)"/)?.[1] ?? 0) / 12700) * 100) / 100;
  const distLPt = Math.round((Number(containerTag.match(/\bdistL="(\d+)"/)?.[1] ?? 0) / 12700) * 100) / 100;
  const distRPt = Math.round((Number(containerTag.match(/\bdistR="(\d+)"/)?.[1] ?? 0) / 12700) * 100) / 100;
  if (distTPt) parsedTransform.distT = distTPt;
  if (distBPt) parsedTransform.distB = distBPt;
  if (distLPt) parsedTransform.distL = distLPt;
  if (distRPt) parsedTransform.distR = distRPt;

  let posOffsetHPt = 0;
  let posOffsetVPt = 0;
  let relFromHStr = 'column';
  let relFromVStr = 'paragraph';
  let alignHCode: AlignTypeH | undefined;
  let alignVCode: AlignTypeV | undefined;
  let behindDocBool = false;
  let wrapTextStr: 'bothSides' | 'left' | 'right' | 'largest' = 'bothSides';
  let layoutType: PositionedObjectLayoutType = PositionedObjectLayoutType.INLINE;

  if (isAnchor) {
    behindDocBool = /\bbehindDoc="(?:1|true)"/.test(containerTag);
    parsedTransform.behindDoc = behindDocBool;
    const posHMatch = chunk.match(/<wp:positionH\b([^>]*)>([\s\S]*?)<\/wp:positionH>/);
    if (posHMatch) {
      relFromHStr = posHMatch[1]?.match(/\brelativeFrom="([^"]+)"/)?.[1] || 'column';
      parsedTransform.relativeFromH = relFromHStr;
      const alignHRaw = posHMatch[2]?.match(/<wp:align>\s*([^<\s]+)\s*<\/wp:align>/)?.[1];
      const offsetHEmu = posHMatch[2]?.match(/<wp:posOffset>\s*(-?\d+)\s*<\/wp:posOffset>/)?.[1];
      if (alignHRaw && OOXML_ALIGN_H_TO_CODE[alignHRaw] !== undefined) {
        alignHCode = OOXML_ALIGN_H_TO_CODE[alignHRaw];
        parsedTransform.alignH = alignHRaw as IDocImageTransformSpec['alignH'];
      } else {
        posOffsetHPt = offsetHEmu ? Math.round((Number(offsetHEmu) / 12700) * 100) / 100 : 0;
        parsedTransform.posOffsetH = posOffsetHPt;
      }
    }
    const posVMatch = chunk.match(/<wp:positionV\b([^>]*)>([\s\S]*?)<\/wp:positionV>/);
    if (posVMatch) {
      relFromVStr = posVMatch[1]?.match(/\brelativeFrom="([^"]+)"/)?.[1] || 'paragraph';
      parsedTransform.relativeFromV = relFromVStr;
      const alignVRaw = posVMatch[2]?.match(/<wp:align>\s*([^<\s]+)\s*<\/wp:align>/)?.[1];
      const offsetVEmu = posVMatch[2]?.match(/<wp:posOffset>\s*(-?\d+)\s*<\/wp:posOffset>/)?.[1];
      if (alignVRaw && OOXML_ALIGN_V_TO_CODE[alignVRaw] !== undefined) {
        alignVCode = OOXML_ALIGN_V_TO_CODE[alignVRaw];
        parsedTransform.alignV = alignVRaw as IDocImageTransformSpec['alignV'];
      } else {
        posOffsetVPt = offsetVEmu ? Math.round((Number(offsetVEmu) / 12700) * 100) / 100 : 0;
        parsedTransform.posOffsetV = posOffsetVPt;
      }
    }
    const wrapTextAttr = chunk.match(/\bwrapText="([^"]+)"/)?.[1];
    if (
      wrapTextAttr === 'bothSides' ||
      wrapTextAttr === 'left' ||
      wrapTextAttr === 'right' ||
      wrapTextAttr === 'largest'
    ) {
      wrapTextStr = wrapTextAttr;
      parsedTransform.wrapText = wrapTextStr;
    }
    if (/<wp:wrapSquare[\s/>]/.test(chunk)) {
      parsedTransform.wrapType = 'square';
      layoutType = PositionedObjectLayoutType.WRAP_SQUARE;
    } else if (/<wp:wrapTopAndBottom[\s/>]/.test(chunk)) {
      parsedTransform.wrapType = 'topAndBottom';
      layoutType = PositionedObjectLayoutType.WRAP_TOP_AND_BOTTOM;
    } else if (/<wp:wrapTight[\s/>]/.test(chunk)) {
      parsedTransform.wrapType = 'tight';
      layoutType = PositionedObjectLayoutType.WRAP_TIGHT;
    } else if (/<wp:wrapThrough[\s/>]/.test(chunk)) {
      parsedTransform.wrapType = 'through';
      layoutType = PositionedObjectLayoutType.WRAP_THROUGH;
    } else if (/<wp:wrapPolygon[\s/>]/.test(chunk)) {
      parsedTransform.wrapType = 'polygon';
      layoutType = PositionedObjectLayoutType.WRAP_POLYGON;
    } else if (/<wp:wrapNone[\s/>]/.test(chunk)) {
      parsedTransform.wrapType = behindDocBool ? 'behindText' : 'inFrontOfText';
      layoutType = PositionedObjectLayoutType.WRAP_NONE;
    } else if (behindDocBool) {
      parsedTransform.wrapType = 'behindText';
      layoutType = PositionedObjectLayoutType.WRAP_NONE;
    } else {
      parsedTransform.wrapType = 'inFrontOfText';
      layoutType = PositionedObjectLayoutType.WRAP_NONE;
    }
  } else if (Object.keys(parsedTransform).length > 0) {
    parsedTransform.wrapType = 'inline';
  }

  const relHCode = OOXML_REL_H_TO_CODE[relFromHStr] ?? ObjectRelativeFromH.COLUMN;
  const relVCode = OOXML_REL_V_TO_CODE[relFromVStr] ?? ObjectRelativeFromV.PARAGRAPH;
  const wrapTextCode = OOXML_WRAP_TEXT_TO_CODE[wrapTextStr] ?? WrapTextType.BOTH_SIDES;
  const positionH =
    alignHCode !== undefined
      ? { relativeFrom: relHCode, align: alignHCode }
      : { relativeFrom: relHCode, posOffset: posOffsetHPt };
  const positionV =
    alignVCode !== undefined
      ? { relativeFrom: relVCode, align: alignVCode }
      : { relativeFrom: relVCode, posOffset: posOffsetVPt };
  const dataUri = `data:${mime};base64,${uint8ToBase64(imgBytes)}`;
  let parsedSmartArt: (IDocSmartArtSpec & { id: string }) | undefined;
  if (ext === 'svg') {
    try {
      const svgText = new TextDecoder().decode(imgBytes);
      const saMatch = svgText.match(/<!--\s*yudao-smartart:([^\s-]+)\s*-->/);
      if (saMatch?.[1]) {
        const rawSa = JSON.parse(decodeURIComponent(saMatch[1]));
        if (rawSa && typeof rawSa === 'object' && Array.isArray(rawSa.nodes)) {
          parsedSmartArt = { ...rawSa, id: blockId };
        }
      }
    } catch {
      // Ignore malformed SmartArt SVG metadata comment
    }
  }

  collectedDrawings[blockId] = {
    unitId: docUnitId,
    subUnitId: docUnitId,
    drawingId: blockId,
    drawingType: 0,
    imageSourceType: 'BASE64',
    source: dataUri,
    title: '',
    description: '',
    layoutType,
    behindDoc: behindDocBool ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    wrapText: wrapTextCode,
    distT: distTPt,
    distB: distBPt,
    distL: distLPt,
    distR: distRPt,
    transform: {
      width: wPt,
      height: hPt,
      flipX: false,
      flipY: false,
      angle: rotDeg,
      skewX: 0,
      skewY: 0,
      left: posOffsetHPt,
      top: posOffsetVPt,
    },
    docTransform: {
      size: { width: wPt, height: hPt },
      positionH,
      positionV,
      angle: rotDeg,
      wrapText: wrapTextCode,
    },
    ...(Object.keys(parsedTransform).length > 0 ? { yudaoTransform: parsedTransform } : {}),
    ...(parsedSmartArt ? { yudaoParsedSmartArt: parsedSmartArt } : {}),
  };
  inlineBlocksQueue.push({ blockId });
  return { blockId, dataUri };
}

function applyParagraphSpacingAndIndentFromPrXml(
  pPrXml: string,
  pStyle: Record<string, unknown>,
  includeIndentation = true
): void {
  if (!pPrXml) return;

  const spacingMatch = pPrXml.match(/<w:spacing\b([^>]*)\/?>/);
  if (spacingMatch) {
    const spAttrs = spacingMatch[1] || '';
    const beforeVal = spAttrs.match(/\bw:before="(-?\d+)"/)?.[1];
    if (beforeVal !== undefined) {
      pStyle.spaceAbove = {
        v: dxaToPt(Math.max(0, Number(beforeVal))),
        u: NumberUnitType.POINT,
      };
    }
    const beforeAutoVal = spAttrs.match(/\bw:beforeAutospacing="([^"]+)"/)?.[1];
    if (beforeAutoVal !== undefined) {
      const autoOn = /^(?:1|true|on)$/i.test(beforeAutoVal);
      pStyle.beforeAutoSpacing = autoOn ? BooleanNumber.TRUE : BooleanNumber.FALSE;
    }
    const afterVal = spAttrs.match(/\bw:after="(-?\d+)"/)?.[1];
    if (afterVal !== undefined) {
      pStyle.spaceBelow = {
        v: dxaToPt(Math.max(0, Number(afterVal))),
        u: NumberUnitType.POINT,
      };
    }
    const afterAutoVal = spAttrs.match(/\bw:afterAutospacing="([^"]+)"/)?.[1];
    if (afterAutoVal !== undefined) {
      const autoOn = /^(?:1|true|on)$/i.test(afterAutoVal);
      pStyle.afterAutoSpacing = autoOn ? BooleanNumber.TRUE : BooleanNumber.FALSE;
    }
    const lineVal = spAttrs.match(/\bw:line="(-?\d+)"/)?.[1];
    if (lineVal !== undefined) {
      const rawLine = Number(lineVal);
      const rawRule = (spAttrs.match(/\bw:lineRule="([^"]+)"/)?.[1] || '').toLowerCase();
      if (rawRule === 'exact' || rawLine < 0) {
        pStyle.lineSpacing = dxaToPt(Math.abs(rawLine));
        pStyle.spacingRule = SpacingRule.EXACT;
      } else if (rawRule === 'atleast') {
        pStyle.lineSpacing = dxaToPt(Math.abs(rawLine));
        pStyle.spacingRule = SpacingRule.AT_LEAST;
      } else if (rawLine > 0) {
        pStyle.lineSpacing = Math.round((rawLine / 240) * 10000) / 10000;
        pStyle.spacingRule = SpacingRule.AUTO;
      }
    }
  }

  const ctxSpMatch = pPrXml.match(/<w:contextualSpacing\b([^>]*)\/?>/);
  if (ctxSpMatch) {
    const off = /\bw:val="(?:0|false|off)"/i.test(ctxSpMatch[1] || '');
    pStyle.contextualSpacing = off ? BooleanNumber.FALSE : BooleanNumber.TRUE;
  }

  const snapMatch = pPrXml.match(/<w:snapToGrid\b([^>]*)\/?>/);
  if (snapMatch) {
    const off = /\bw:val="(?:0|false|off)"/i.test(snapMatch[1] || '');
    pStyle.snapToGrid = off ? BooleanNumber.FALSE : BooleanNumber.TRUE;
  }

  if (includeIndentation) {
    const indMatch = pPrXml.match(/<w:ind\b([^>]*)\/?>/);
    if (indMatch) {
      const indAttrs = indMatch[1] || '';
      const leftRaw =
        indAttrs.match(/\bw:left="(-?\d+)"/)?.[1] ??
        indAttrs.match(/\bw:start="(-?\d+)"/)?.[1];
      const rightRaw =
        indAttrs.match(/\bw:right="(-?\d+)"/)?.[1] ??
        indAttrs.match(/\bw:end="(-?\d+)"/)?.[1];
      const hangingRaw = indAttrs.match(/\bw:hanging="(\d+)"/)?.[1];
      const firstCharsRaw = indAttrs.match(/\bw:firstLineChars="(\d+)"/)?.[1];
      const firstLineRaw = indAttrs.match(/\bw:firstLine="(\d+)"/)?.[1];
      if (leftRaw !== undefined) {
        pStyle.indentStart = {
          v: dxaToPt(Math.max(0, Number(leftRaw))),
          u: NumberUnitType.POINT,
        };
      }
      if (rightRaw !== undefined) {
        pStyle.indentEnd = {
          v: dxaToPt(Math.max(0, Number(rightRaw))),
          u: NumberUnitType.POINT,
        };
      }
      if (hangingRaw !== undefined && Number(hangingRaw) > 0) {
        pStyle.hanging = {
          v: dxaToPt(Number(hangingRaw)),
          u: NumberUnitType.POINT,
        };
      } else if (firstCharsRaw !== undefined && Number(firstCharsRaw) > 0) {
        pStyle.indentFirstLine = {
          v: Math.round((Number(firstCharsRaw) / 100) * 100) / 100,
          u: NumberUnitType.CHARACTER,
        };
      } else if (firstLineRaw !== undefined) {
        pStyle.indentFirstLine = {
          v: dxaToPt(Number(firstLineRaw)),
          u: NumberUnitType.POINT,
        };
      }
    }
  }
}

function parseStyleParagraphPropsFromPrXml(pPrXml: string): Record<string, unknown> | undefined {
  if (!pPrXml) return undefined;
  const pStyle: Record<string, unknown> = {};
  const jcMatch = pPrXml.match(/<w:jc\s[^>]*w:val="([^"]+)"/);
  if (jcMatch) {
    if (jcMatch[1] === 'center') pStyle.horizontalAlign = 2;
    else if (jcMatch[1] === 'right') pStyle.horizontalAlign = 3;
    else if (jcMatch[1] === 'both' || jcMatch[1] === 'distribute') pStyle.horizontalAlign = 4;
  }
  const outLvl = pPrXml.match(/<w:outlineLvl\s[^>]*w:val="([0-5])"/)?.[1];
  if (outLvl !== undefined) {
    pStyle.namedStyleType = Number(outLvl) + 1;
  }
  if (/<w:keepLines(?:\s|\/|>)/.test(pPrXml) && !/<w:keepLines\s[^>]*w:val="(?:0|false)"/.test(pPrXml)) {
    pStyle.keepLines = 1;
  }
  if (/<w:keepNext(?:\s|\/|>)/.test(pPrXml) && !/<w:keepNext\s[^>]*w:val="(?:0|false)"/.test(pPrXml)) {
    pStyle.keepNext = 1;
  }
  if (/<w:pageBreakBefore(?:\s|\/|>)/.test(pPrXml) && !/<w:pageBreakBefore\s[^>]*w:val="(?:0|false)"/.test(pPrXml)) {
    pStyle.pageBreakBefore = 1;
  }
  if (/<w:widowControl(?:\s|\/|>)/.test(pPrXml)) {
    const wcOff = /<w:widowControl\s[^>]*w:val="(?:0|false)"/.test(pPrXml);
    pStyle.widowControl = wcOff ? 0 : 1;
  }
  applyParagraphSpacingAndIndentFromPrXml(pPrXml, pStyle, true);
  return Object.keys(pStyle).length > 0 ? pStyle : undefined;
}

function parseStylesXmlIntoDoc(
  stylesXml: string,
  themeFonts: IParsedThemeFonts | undefined,
  docData: IDocumentData
): void {
  const docDefaultsXml = stylesXml.match(/<w:docDefaults[\s>][\s\S]*?<\/w:docDefaults>/)?.[0] || '';
  const rPrDefXml = docDefaultsXml.match(/<w:rPrDefault[\s>][\s\S]*?<\/w:rPrDefault>/)?.[0] || '';
  const pPrDefXml = docDefaultsXml.match(/<w:pPrDefault[\s>][\s\S]*?<\/w:pPrDefault>/)?.[0] || '';
  const docDefaultTextStyle = rPrDefXml ? parseRunStyleFromXml(rPrDefXml, themeFonts) : undefined;
  const docDefaultParaPPr = pPrDefXml.match(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/)?.[0] || '';
  const docDefaultParaStyle = parseStyleParagraphPropsFromPrXml(docDefaultParaPPr);

  interface IRawStyleItem {
    styleId: string;
    name: string;
    type: DocStyleType;
    wType: string;
    isDefault: boolean;
    customStyle?: boolean;
    basedOn?: string;
    link?: string;
    paragraphStyle?: Record<string, unknown>;
    textStyle?: ITextStyle;
  }
  const rawStyles = new Map<string, IRawStyleItem>();
  let defaultParaStyleId: string | undefined;

  for (const sm of stylesXml.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const attrs = sm[1] || '';
    const inner = sm[2] || '';
    const styleId = unescapeXml(attrs.match(/\bw:styleId="([^"]+)"/)?.[1] || '');
    if (!styleId) continue;
    const wType = (attrs.match(/\bw:type="([^"]+)"/)?.[1] || 'paragraph').toLowerCase();
    const type =
      wType === 'character'
        ? DocStyleType.character
        : wType === 'table'
          ? DocStyleType.table
          : wType === 'numbering'
            ? DocStyleType.numbering
            : DocStyleType.paragraph;
    const isDefault = /\bw:default="(?:1|true|on)"/i.test(attrs);
    const customStyle = /\bw:customStyle="(?:1|true|on)"/i.test(attrs);
    const name = unescapeXml(inner.match(/<w:name\b[^>]*\bw:val="([^"]+)"/)?.[1] || styleId);
    const basedOnRaw = inner.match(/<w:basedOn\b[^>]*\bw:val="([^"]+)"/)?.[1];
    const basedOn = basedOnRaw ? unescapeXml(basedOnRaw) : undefined;
    const linkRaw = inner.match(/<w:link\b[^>]*\bw:val="([^"]+)"/)?.[1];
    const link = linkRaw ? unescapeXml(linkRaw) : undefined;

    const strippedTblStylePr = inner.replace(/<w:tblStylePr[\s>][\s\S]*?<\/w:tblStylePr>/g, '');
    const stylePPrXml = strippedTblStylePr.match(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/)?.[0] || '';
    const withoutPPr = stylePPrXml ? strippedTblStylePr.replace(stylePPrXml, '') : strippedTblStylePr;
    const styleRPrXml = withoutPPr.match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/)?.[0] || '';

    const paragraphStyle = parseStyleParagraphPropsFromPrXml(stylePPrXml);
    const textStyle = styleRPrXml ? parseRunStyleFromXml(styleRPrXml, themeFonts) : undefined;

    if (wType === 'paragraph' && isDefault && !defaultParaStyleId) {
      defaultParaStyleId = styleId;
    }
    rawStyles.set(styleId, {
      styleId,
      name,
      type,
      wType,
      isDefault,
      ...(customStyle ? { customStyle: true } : {}),
      ...(basedOn ? { basedOn } : {}),
      ...(link ? { link } : {}),
      ...(paragraphStyle ? { paragraphStyle } : {}),
      ...(textStyle ? { textStyle } : {}),
    });
  }

  if (!defaultParaStyleId) {
    if (rawStyles.has('Normal')) {
      defaultParaStyleId = 'Normal';
    } else {
      for (const [sId, st] of rawStyles.entries()) {
        if (st.wType === 'paragraph' && st.name.toLowerCase() === 'normal') {
          defaultParaStyleId = sId;
          break;
        }
      }
    }
  }

  const resolvedCache = new Map<
    string,
    { paragraphStyle?: Record<string, unknown>; textStyle?: ITextStyle }
  >();
  const resolveStyleChain = (
    sId: string,
    visited = new Set<string>()
  ): { paragraphStyle?: Record<string, unknown>; textStyle?: ITextStyle } => {
    if (resolvedCache.has(sId)) return resolvedCache.get(sId)!;
    const item = rawStyles.get(sId);
    if (!item || visited.has(sId)) return {};
    visited.add(sId);
    const parent =
      item.basedOn && item.basedOn !== sId ? resolveStyleChain(item.basedOn, visited) : {};
    const mergedP =
      parent.paragraphStyle || item.paragraphStyle
        ? { ...(parent.paragraphStyle ?? {}), ...(item.paragraphStyle ?? {}) }
        : undefined;
    const mergedT = mergeDocTextStyles(parent.textStyle, item.textStyle);
    const out = {
      ...(mergedP ? { paragraphStyle: mergedP } : {}),
      ...(mergedT ? { textStyle: mergedT } : {}),
    };
    resolvedCache.set(sId, out);
    return out;
  };

  const docStylesOut: NonNullable<IDocumentData['styles']> = {};
  for (const [sId, item] of rawStyles.entries()) {
    if (item.wType === 'table' && !item.paragraphStyle && !item.textStyle) continue;
    const resolved = resolveStyleChain(sId);
    docStylesOut[sId] = {
      name: item.name,
      type: item.type,
      ...(item.customStyle ? { customStyle: true } : {}),
      ...(item.basedOn ? { basedOn: item.basedOn } : {}),
      ...(item.link ? { link: item.link } : {}),
      ...(resolved.paragraphStyle ? { paragraphStyle: resolved.paragraphStyle as any } : {}),
      ...(resolved.textStyle ? { textStyle: resolved.textStyle } : {}),
    };
  }
  if (Object.keys(docStylesOut).length > 0) {
    docData.styles = docStylesOut;
  }

  const normalResolved = defaultParaStyleId ? resolveStyleChain(defaultParaStyleId) : {};
  const effectiveDocTextStyle = mergeDocTextStyles(docDefaultTextStyle, normalResolved.textStyle);
  if (effectiveDocTextStyle && docData.documentStyle) {
    docData.documentStyle.textStyle = effectiveDocTextStyle;
  }
  const effectiveDocParaStyle =
    docDefaultParaStyle || normalResolved.paragraphStyle
      ? { ...(docDefaultParaStyle ?? {}), ...(normalResolved.paragraphStyle ?? {}) }
      : undefined;
  if (effectiveDocParaStyle && Object.keys(effectiveDocParaStyle).length > 0 && docData.documentStyle) {
    docData.documentStyle.defaultParagraphStyle = effectiveDocParaStyle as any;
  }
  if (defaultParaStyleId && docData.documentStyle) {
    docData.documentStyle.defaultParagraphStyleId = defaultParaStyleId;
  }
}

function parseParagraphXmlToBuilder(
  pXml: string,
  relsMap: Map<string, string>,
  entries: Map<string, Uint8Array>,
  collectedDrawings: Record<string, any>,
  inlineBlocksQueue: Array<{ blockId: string }>,
  warningsCounter: IDocImportWarningsCounter,
  numCtx?: INumberingImportContext
): IDocBuilderParagraphInput {
  const docUnitId = numCtx?.docUnitId || 'doc-imported';
  const themeFonts = numCtx?.themeFonts;
  const pStyle: Record<string, unknown> = {};
  let parsedBullet: IDocBuilderParagraphInput['bullet'];

  const pPrXml = pXml.match(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/)?.[0] || '';
  const pBdrXml = pPrXml.match(/<w:pBdr[\s>][\s\S]*?<\/w:pBdr>/)?.[0] || '';

  const jcMatch = (pPrXml || pXml).match(/<w:jc\s[^>]*w:val="([^"]+)"/);
  if (jcMatch) {
    if (jcMatch[1] === 'center') pStyle.horizontalAlign = 2;
    else if (jcMatch[1] === 'right') pStyle.horizontalAlign = 3;
    else if (jcMatch[1] === 'both' || jcMatch[1] === 'distribute') pStyle.horizontalAlign = 4;
  }

  // Heading level & styleId (`<w:pStyle w:val="Heading1..6"/>` or `<w:outlineLvl w:val="0..5"/>`)
  const rawPStyleVal = pPrXml.match(/<w:pStyle\s[^>]*w:val="([^"]+)"/)?.[1] || '';
  const pStyleVal = rawPStyleVal ? unescapeXml(rawPStyleVal) : '';
  const hMatch = pStyleVal.match(/^(?:Heading|heading\s*)([1-6])$/i);
  if (hMatch) {
    pStyle.namedStyleType = Number(hMatch[1]);
  } else {
    const outLvl = pPrXml.match(/<w:outlineLvl\s[^>]*w:val="([0-5])"/)?.[1];
    if (outLvl !== undefined) {
      pStyle.namedStyleType = Number(outLvl) + 1;
    }
  }

  // RTL paragraph (`<w:bidi/>`)
  if (/<w:bidi(?:\s|\/|>)/.test(pPrXml) && !/<w:bidi\s[^>]*w:val="(?:0|false)"/.test(pPrXml)) {
    pStyle.yudaoTextDirection = 'rtl';
    pStyle.textDirection = 2;
  }

  // Multi-level list (`<w:numPr><w:ilvl w:val="..."/><w:numId w:val="..."/></w:numPr>`)
  const numPrXml = pPrXml.match(/<w:numPr[\s>][\s\S]*?<\/w:numPr>/)?.[0] || '';
  if (numPrXml) {
    const numIdVal = Number(numPrXml.match(/<w:numId\s[^>]*w:val="(\d+)"/)?.[1] ?? 0);
    const ilvlVal = Math.max(0, Math.min(8, Number(numPrXml.match(/<w:ilvl\s[^>]*w:val="(\d+)"/)?.[1] ?? 0)));
    if (numIdVal > 0) {
      const mapped = numCtx?.numIdToInfo.get(numIdVal);
      const glyph = mapped?.levels?.[ilvlVal] ?? mapped?.glyphType ?? (numIdVal === 2 ? 'decimal' : 'bullet');
      const isOrdered =
        glyph === 'decimal' ||
        glyph === 'lowerLetter' ||
        glyph === 'upperRoman' ||
        glyph === 'chineseCounting';
      const listId = mapped?.listId ?? (isOrdered ? `ORDER_LIST_${numIdVal}` : `BULLET_LIST_${numIdVal}`);
      parsedBullet = {
        listId,
        listType: isOrdered ? 'ORDER_LIST' : 'BULLET_LIST',
        nestingLevel: ilvlVal,
        textStyle: {},
      };
    }
  }

  // Parse paragraph pagination (`<w:keepLines/>`, `<w:keepNext/>`, `<w:widowControl/>`, `<w:pageBreakBefore/>`)
  const parsedPag: IDocParagraphPaginationSpec = {};
  if (/<w:keepLines(?:\s|\/|>)/.test(pPrXml) && !/<w:keepLines\s[^>]*w:val="(?:0|false)"/.test(pPrXml)) {
    parsedPag.keepLines = true;
    pStyle.keepLines = 1;
  }
  if (/<w:keepNext(?:\s|\/|>)/.test(pPrXml) && !/<w:keepNext\s[^>]*w:val="(?:0|false)"/.test(pPrXml)) {
    parsedPag.keepNext = true;
    pStyle.keepNext = 1;
  }
  if (/<w:pageBreakBefore(?:\s|\/|>)/.test(pPrXml) && !/<w:pageBreakBefore\s[^>]*w:val="(?:0|false)"/.test(pPrXml)) {
    parsedPag.pageBreakBefore = true;
    pStyle.pageBreakBefore = 1;
  }
  if (/<w:widowControl(?:\s|\/|>)/.test(pPrXml)) {
    const wcOff = /<w:widowControl\s[^>]*w:val="(?:0|false)"/.test(pPrXml);
    parsedPag.widowControl = !wcOff;
    pStyle.widowControl = wcOff ? 0 : 1;
  }
  if (Object.keys(parsedPag).length > 0) {
    pStyle.yudaoPagination = parsedPag;
  }

  // Parse `<w:spacing>`, `<w:contextualSpacing/>`, `<w:snapToGrid/>` (indentation applied after quote check)
  applyParagraphSpacingAndIndentFromPrXml(pPrXml, pStyle, false);

  // Parse `<w:tabs><w:tab w:val="..." w:leader="..." w:pos="..."/></w:tabs>`
  const tabsXml = pPrXml.match(/<w:tabs[\s>][\s\S]*?<\/w:tabs>/)?.[0] || '';
  if (tabsXml) {
    const parsedTabs: IDocTabStop[] = [];
    for (const tm of tabsXml.matchAll(/<w:tab\b([^>]*)\/?>/g)) {
      const attrs = tm[1] || '';
      const rawVal = (attrs.match(/w:val="([^"]+)"/)?.[1] || 'left').toLowerCase();
      const alignment: DocTabStopAlignment =
        rawVal === 'center' ||
        rawVal === 'right' ||
        rawVal === 'decimal' ||
        rawVal === 'bar'
          ? rawVal
          : 'left';
      const rawLeader = (attrs.match(/w:leader="([^"]+)"/)?.[1] || 'none').toLowerCase();
      const leader: DocTabStopLeader =
        rawLeader === 'dot' || rawLeader === 'hyphen' || rawLeader === 'underscore'
          ? rawLeader
          : 'none';
      const posTwips = Number(attrs.match(/w:pos="(-?\d+)"/)?.[1] ?? 0);
      parsedTabs.push({
        positionPt: Math.max(0, Math.round((posTwips / 20) * 100) / 100),
        alignment,
        leader,
      });
    }
    if (parsedTabs.length > 0) {
      pStyle.yudaoTabStops = parsedTabs;
    }
  }

  // Parse paragraph-level `<w:sectPr><w:type w:val="..."/></w:sectPr>` & orientation
  const paraSectXml = pPrXml.match(/<w:sectPr[\s>][\s\S]*?<\/w:sectPr>/)?.[0] || '';
  if (paraSectXml) {
    const paraSectType = paraSectXml.match(/<w:type\s[^>]*w:val="([^"]+)"/)?.[1];
    if (
      paraSectType === 'nextPage' ||
      paraSectType === 'continuous' ||
      paraSectType === 'evenPage' ||
      paraSectType === 'oddPage'
    ) {
      pStyle.yudaoSectionBreakType = paraSectType as DocSectionBreakKind;
    } else {
      pStyle.yudaoSectionBreakType = 'nextPage' as DocSectionBreakKind;
    }
    const sectPgSz = paraSectXml.match(/<w:pgSz\b([^>]*)\/?>/);
    if (sectPgSz) {
      const sAttrs = sectPgSz[1] || '';
      const orientAttr = sAttrs.match(/\bw:orient="([^"]+)"/)?.[1];
      const sw = Number(sAttrs.match(/\bw:w="(\d+)"/)?.[1] ?? 0);
      const sh = Number(sAttrs.match(/\bw:h="(\d+)"/)?.[1] ?? 0);
      if (orientAttr === 'landscape' || (sw > 0 && sh > 0 && sw > sh)) {
        pStyle.yudaoSectionOrientation = 'landscape';
      } else if (orientAttr === 'portrait' || (sw > 0 && sh > 0 && sw <= sh)) {
        pStyle.yudaoSectionOrientation = 'portrait';
      }
    }
  }

  let revSeq = 1;
  let lastExtractedDataUri = '';

  const parseInlineSegments = (srcXml: string): IDocBuilderParagraphInput['segments'] => {
    const outSegs: IDocBuilderParagraphInput['segments'] = [];
    const chunks = tokenizeParagraphInlineChunks(srcXml);
    let fieldDepth = 0;
    let fldInstrParts: string[] = [];
    let fldResultParts: string[] = [];
    let fldBeginStyle: ITextStyle | undefined;
    let fldResultStyle: ITextStyle | undefined;
    let fldHasSeparate = false;

    const finalizeComplexField = () => {
      const instrRaw = fldInstrParts.join('').trim();
      const resultText = fldResultParts.join('');
      const effStyle = fldResultStyle ?? fldBeginStyle;
      if (!instrRaw) {
        if (resultText) {
          outSegs.push(effStyle ? { text: resultText, style: effStyle } : resultText);
        }
        return;
      }
      const upperFirstTok = (instrRaw.split(/\s+/)[0] || '').toUpperCase();
      const isDynamicPageField =
        upperFirstTok === 'PAGE' ||
        upperFirstTok === 'NUMPAGES' ||
        upperFirstTok === 'SECTIONPAGES';
      const supportedStaticComplex = new Set([
        'DATE',
        'TIME',
        'AUTHOR',
        'FILENAME',
        'TITLE',
        'COMPANY',
        'DOCPROPERTY',
        'XE',
        'TA',
        'CITATION',
      ]);
      const isPassthroughComplex =
        upperFirstTok === 'TOC' ||
        upperFirstTok === 'INDEX' ||
        upperFirstTok === 'TOA' ||
        upperFirstTok === 'BIBLIOGRAPHY' ||
        upperFirstTok === 'HYPERLINK';
      const isFormulaComplex = instrRaw.trim().startsWith('=');
      if (
        isDynamicPageField ||
        (!supportedStaticComplex.has(upperFirstTok) &&
          !isPassthroughComplex &&
          !isFormulaComplex)
      ) {
        warningsCounter.dynamicFields = (warningsCounter.dynamicFields ?? 0) + 1;
      }
      if (isPassthroughComplex) {
        if (resultText) {
          outSegs.push(effStyle ? { text: resultText, style: effStyle } : resultText);
        }
        return;
      }
      const parsedInstr = parseFieldInstrString(instrRaw);
      const fallbackVal =
        upperFirstTok === 'XE' || upperFirstTok === 'TA'
          ? '\u200B'
          : resultText || (isDynamicPageField ? '1' : `{${upperFirstTok}}`);
      outSegs.push({
        docField: {
          fieldType: parsedInstr.fieldType,
          instructionArgs: parsedInstr.instructionArgs,
          instrText: instrRaw,
          value: fallbackVal,
          sourceKind: 'complex',
          preserveStyle: true,
          ...(effStyle ? { style: effStyle } : {}),
        },
      });
    };

    for (const chunk of chunks) {
      if (
        chunk.startsWith('<w:r') &&
        (fieldDepth > 0 || /<w:fldChar\b/.test(chunk))
      ) {
        const runStyle = parseRunStyleFromXml(chunk, themeFonts);
        const tokenRe =
          /<w:fldChar\b([^>]*)\/?>|<w:instrText(?=[\s>])[^>]*>([\s\S]*?)<\/w:instrText>|<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>|<w:tab(?:\s|\/|>)|<w:br\s[^>]*w:type="page"/g;
        let tm: RegExpExecArray | null;
        while ((tm = tokenRe.exec(chunk)) !== null) {
          const fullTok = tm[0];
          if (fullTok.startsWith('<w:fldChar')) {
            const fcType = (tm[1]?.match(/\bw:fldCharType="([^"]+)"/)?.[1] || '').toLowerCase();
            if (fcType === 'begin') {
              fieldDepth++;
              if (fieldDepth === 1) {
                fldInstrParts = [];
                fldResultParts = [];
                fldBeginStyle = runStyle;
                fldResultStyle = undefined;
                fldHasSeparate = false;
              }
            } else if (fcType === 'separate') {
              if (fieldDepth === 1) {
                fldHasSeparate = true;
              }
            } else if (fcType === 'end') {
              if (fieldDepth > 0) {
                fieldDepth--;
                if (fieldDepth === 0) {
                  finalizeComplexField();
                }
              }
            }
          } else if (fullTok.startsWith('<w:instrText')) {
            if (fieldDepth === 1 && !fldHasSeparate) {
              fldInstrParts.push(unescapeXml(tm[2] || ''));
            }
          } else if (fullTok.startsWith('<w:t')) {
            const txt = unescapeXml(tm[3] || '');
            if (fieldDepth > 0) {
              if (fldHasSeparate) {
                const curComplexUpper = fldInstrParts.join('').trim().toUpperCase();
                const isBlockPassthroughInstr =
                  curComplexUpper.startsWith('TOC') ||
                  curComplexUpper.startsWith('INDEX') ||
                  curComplexUpper.startsWith('TOA') ||
                  curComplexUpper.startsWith('BIBLIOGRAPHY');
                if (isBlockPassthroughInstr) {
                  if (txt) outSegs.push(runStyle ? { text: txt, style: runStyle } : txt);
                } else if (txt) {
                  fldResultParts.push(txt);
                  if (!fldResultStyle && runStyle) {
                    fldResultStyle = runStyle;
                  }
                }
              }
            } else if (txt) {
              outSegs.push(runStyle ? { text: txt, style: runStyle } : txt);
            }
          } else if (fullTok.startsWith('<w:tab')) {
            const curTabUpper = fldInstrParts.join('').trim().toUpperCase();
            if (
              fieldDepth === 0 ||
              (fldHasSeparate &&
                (curTabUpper.startsWith('TOC') ||
                  curTabUpper.startsWith('INDEX') ||
                  curTabUpper.startsWith('TOA') ||
                  curTabUpper.startsWith('BIBLIOGRAPHY')))
            ) {
              outSegs.push({ tab: true });
            }
          } else if (fullTok.startsWith('<w:br')) {
            if (fieldDepth === 0) {
              outSegs.push({ pageBreak: true });
            }
          }
        }
        continue;
      }

      const outerComplexUpper = fldInstrParts.join('').trim().toUpperCase();
      if (
        fieldDepth > 0 &&
        !outerComplexUpper.startsWith('TOC') &&
        !outerComplexUpper.startsWith('INDEX') &&
        !outerComplexUpper.startsWith('TOA') &&
        !outerComplexUpper.startsWith('BIBLIOGRAPHY')
      ) {
        if (fldHasSeparate) {
          const innerTexts = Array.from(
            chunk.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)
          ).map((m) => unescapeXml(m[1]));
          if (innerTexts.length > 0) {
            fldResultParts.push(innerTexts.join(''));
          }
        }
        continue;
      }

      if (chunk.startsWith('<w:bookmarkStart')) {
        const bmId = chunk.match(/w:id="([^"]*)"/)?.[1] || '';
        const bmName = unescapeXml(chunk.match(/w:name="([^"]*)"/)?.[1] || '');
        if (bmId && bmName) {
          outSegs.push({ bookmarkStart: { wId: bmId, name: bmName } });
        }
        continue;
      }
      if (chunk.startsWith('<w:bookmarkEnd')) {
        const bmId = chunk.match(/w:id="([^"]*)"/)?.[1] || '';
        if (bmId) {
          outSegs.push({ bookmarkEnd: { wId: bmId } });
        }
        continue;
      }
      if (chunk.startsWith('<w:commentRangeStart')) {
        const cId = chunk.match(/w:id="([^"]*)"/)?.[1] || '';
        if (cId) {
          numCtx?.openedCommentIds?.add(cId);
          const info = numCtx?.commentsMap?.get(cId);
          outSegs.push({
            commentStart: {
              wId: cId,
              id: info?.id || `cmt_${cId}`,
              author: info?.author || '审阅者',
              createdAt: info?.createdAt || new Date().toISOString(),
              initials: info?.initials,
              content: info?.content || '',
              resolved: info?.resolved ?? false,
              replies: info?.replies ?? [],
            },
          });
        }
        continue;
      }
      if (chunk.startsWith('<w:commentRangeEnd')) {
        const cId = chunk.match(/w:id="([^"]*)"/)?.[1] || '';
        if (cId) {
          outSegs.push({ commentEnd: { wId: cId } });
        }
        continue;
      }
      if (chunk.startsWith('<w:hyperlink')) {
        const openTagMatch = chunk.match(/^<w:hyperlink\b([^>]*)>/);
        const openAttrs = openTagMatch?.[1] || '';
        const closeHyperIdx = chunk.lastIndexOf('</w:hyperlink>');
        const innerHyperXml =
          openTagMatch && closeHyperIdx > openTagMatch[0].length
            ? chunk.slice(openTagMatch[0].length, closeHyperIdx)
            : '';
        const rId = openAttrs.match(/r:id="([^"]+)"/)?.[1];
        const anchorAttr = unescapeXml(openAttrs.match(/w:anchor="([^"]+)"/)?.[1] || '');
        const tooltipAttr = unescapeXml(openAttrs.match(/w:tooltip="([^"]+)"/)?.[1] || '');
        const relTarget = rId ? relsMap.get(rId) : undefined;
        let resolvedUrl = '';
        if (relTarget) {
          resolvedUrl = unescapeXml(relTarget);
          if (anchorAttr && !resolvedUrl.includes('#')) {
            resolvedUrl += `#${anchorAttr}`;
          }
        } else if (anchorAttr) {
          resolvedUrl = `#${anchorAttr}`;
        }
        const innerSegs = innerHyperXml ? parseInlineSegments(innerHyperXml) : [];
        const hasDrawingToken = innerSegs.some(
          (s) => s === DataStreamTreeTokenType.CUSTOM_BLOCK
        );
        if (resolvedUrl && innerSegs.length > 0 && !hasDrawingToken) {
          outSegs.push({
            hyperlink: {
              url: resolvedUrl,
              ...(tooltipAttr ? { tooltip: tooltipAttr } : {}),
            },
            innerSegments: innerSegs,
          });
        } else {
          outSegs.push(...innerSegs);
        }
        continue;
      }
      if (chunk.startsWith('<w:fldSimple')) {
        const instrRaw = unescapeXml(chunk.match(/w:instr="([^"]*)"/)?.[1] || 'PAGE').trim();
        const upperFirst = (instrRaw.split(/\s+/)[0] || '').toUpperCase();
        if (
          upperFirst === 'PAGE' ||
          upperFirst === 'NUMPAGES' ||
          upperFirst === 'SECTIONPAGES'
        ) {
          warningsCounter.dynamicFields = (warningsCounter.dynamicFields ?? 0) + 1;
        }
        const parsedInstr = parseFieldInstrString(instrRaw);
        const fldTexts = Array.from(chunk.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
          unescapeXml(m[1])
        );
        const firstFldRun = chunk.match(/<w:r[\s>][\s\S]*?<\/w:r>/)?.[0];
        const fldStyle = firstFldRun ? parseRunStyleFromXml(firstFldRun, themeFonts) : undefined;
        outSegs.push({
          docField: {
            fieldType: parsedInstr.fieldType,
            instructionArgs: parsedInstr.instructionArgs,
            instrText: instrRaw,
            value: fldTexts.join('') || '1',
            sourceKind: 'simple',
            ...(fldStyle ? { preserveStyle: true, style: fldStyle } : {}),
          },
        });
        continue;
      }
      if (chunk.startsWith('<w:sdt')) {
        const sdtPrXml = chunk.match(/<w:sdtPr[\s>][\s\S]*?<\/w:sdtPr>/)?.[0] || '';
        const cStartMatch = chunk.match(/<w:sdtContent(?=[\s>])[^>]*>/);
        const cEndIdx = chunk.lastIndexOf('</w:sdtContent>');
        const sdtContentXml =
          cStartMatch && cEndIdx > (cStartMatch.index ?? 0)
            ? chunk.slice((cStartMatch.index ?? 0) + cStartMatch[0].length, cEndIdx)
            : '';

        const sdtPrStyle = parseRunStyleFromXml(sdtPrXml, themeFonts);
        const aliasMatch = sdtPrXml.match(/<w:alias[^>]*w:val="([^"]*)"/);
        const tagMatch = sdtPrXml.match(/<w:tag[^>]*w:val="([^"]*)"/);
        const lockMatch = sdtPrXml.match(/<w:lock[^>]*w:val="([^"]*)"/);
        const xpathMatch = sdtPrXml.match(/<w:dataBinding[^>]*w:xpath="([^"]*)"/);
        const dateFmtMatch = sdtPrXml.match(/<w:dateFormat[^>]*w:val="([^"]*)"/);
        const isRepeatingSec = /<w15:repeatingSection[\s/>]/.test(sdtPrXml);
        const isPictureSdt = /<w:picture[\s/>]/.test(sdtPrXml);
        const isGroupSdt = /<w:group[\s/>]/.test(sdtPrXml);
        const secTitleMatch = sdtPrXml.match(/<w15:sectionTitle[^>]*w:val="([^"]*)"/);
        const listItemMatches = Array.from(
          sdtPrXml.matchAll(/<w:listItem[^>]*w:displayText="([^"]*)"[^>]*w:value="([^"]*)"/g)
        );

        const prevDataUri = lastExtractedDataUri;
        lastExtractedDataUri = '';
        const contentSegs = sdtContentXml ? parseInlineSegments(sdtContentXml) : [];
        const picDataUri = lastExtractedDataUri;
        lastExtractedDataUri = prevDataUri;

        const textMatches = Array.from(
          sdtContentXml.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)
        ).map((m) => unescapeXml(m[1]));
        const valText = textMatches.join('');
        const hasCheckbox =
          valText.startsWith('\u2611') ||
          valText.startsWith('\u2612') ||
          valText.startsWith('\u2610') ||
          /<w14:checkbox/.test(sdtPrXml);

        const styledChildRuns = contentSegs.filter(
          (s): s is { text: string; style?: ITextStyle } => typeof s === 'object' && 'text' in s
        );
        const hasMultiStyledRuns = styledChildRuns.length > 1;
        const firstRunStyle = styledChildRuns[0]?.style;

        const kind = isRepeatingSec
          ? 'repeatingSection'
          : isPictureSdt
            ? 'picture'
            : isGroupSdt
              ? 'group'
              : hasCheckbox
                ? 'checkbox'
                : listItemMatches.length > 0
                  ? 'dropDownList'
                  : dateFmtMatch
                    ? 'date'
                    : hasMultiStyledRuns
                      ? 'richText'
                      : 'text';

        const sdtSpec = {
          alias: unescapeXml(aliasMatch?.[1] || secTitleMatch?.[1] || tagMatch?.[1] || '控件'),
          tag: unescapeXml(tagMatch?.[1] || 'sdt_field'),
          bindingPath: xpathMatch ? unescapeXml(xpathMatch[1]) : undefined,
          kind: kind as any,
          lock: (lockMatch?.[1] as any) || (isGroupSdt ? 'contentLocked' : 'sdtLocked'),
          dateFormat: dateFmtMatch ? unescapeXml(dateFmtMatch[1]) : undefined,
          anchorTextStyle:
            sdtPrStyle || firstRunStyle
              ? { ...(sdtPrStyle ?? {}), ...(firstRunStyle ?? {}) }
              : undefined,
          ...(isRepeatingSec ? { templateText: valText } : {}),
          listItems:
            listItemMatches.length > 0
              ? listItemMatches.map((m) => ({
                  displayText: unescapeXml(m[1]),
                  value: unescapeXml(m[2]),
                }))
              : undefined,
        };

        if (isGroupSdt && contentSegs.length > 0) {
          outSegs.push({
            sdt: sdtSpec,
            value: valText,
            innerSegments: contentSegs,
          });
        } else if (isPictureSdt && contentSegs.includes(DataStreamTreeTokenType.CUSTOM_BLOCK)) {
          outSegs.push({
            sdt: sdtSpec,
            value: picDataUri || valText,
            innerSegments: contentSegs,
          });
        } else if (kind === 'richText' && contentSegs.length > 0) {
          outSegs.push({
            sdt: sdtSpec,
            value: valText,
            innerSegments: contentSegs,
          });
        } else {
          outSegs.push({
            sdt: sdtSpec,
            value:
              valText.startsWith('\u2611') || valText.startsWith('\u2612')
                ? valText.includes(' ')
                  ? valText
                  : true
                : valText.startsWith('\u2610')
                  ? valText.includes(' ')
                    ? ''
                    : false
                  : valText,
          });
        }
        continue;
      }
      if (chunk.startsWith('<w:ins')) {
        const openTag = chunk.match(/^<w:ins\b[^>]*>/)?.[0] || '';
        const idAttr = openTag.match(/w:id="([^"]*)"/)?.[1] || String(revSeq++);
        const authorAttr = unescapeXml(openTag.match(/w:author="([^"]*)"/)?.[1] || '审阅人');
        const dateAttr = unescapeXml(openTag.match(/w:date="([^"]*)"/)?.[1] || new Date().toISOString());
        const insTexts = Array.from(chunk.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
          unescapeXml(m[1])
        );
        const insPlain = insTexts.join('');
        if (insPlain) {
          outSegs.push({
            text: insPlain,
            style: DOC_TRACK_INSERT_STYLE,
            trackRevision: {
              id: `rev_ins_${idAttr}_${generateRandomId(4)}`,
              type: 'insert',
              author: authorAttr,
              createdAt: dateAttr,
              status: 'pending',
            },
          });
        }
        continue;
      }
      if (chunk.startsWith('<w:del')) {
        const openTag = chunk.match(/^<w:del\b[^>]*>/)?.[0] || '';
        const idAttr = openTag.match(/w:id="([^"]*)"/)?.[1] || String(revSeq++);
        const authorAttr = unescapeXml(openTag.match(/w:author="([^"]*)"/)?.[1] || '审阅人');
        const dateAttr = unescapeXml(openTag.match(/w:date="([^"]*)"/)?.[1] || new Date().toISOString());
        const delTexts = Array.from(
          chunk.matchAll(/<w:(?:delText|t)(?=[\s>])[^>]*>([\s\S]*?)<\/w:(?:delText|t)>/g)
        ).map((m) => unescapeXml(m[1]));
        const delPlain = delTexts.join('');
        if (delPlain) {
          outSegs.push({
            text: delPlain,
            style: DOC_TRACK_DELETE_STYLE,
            trackRevision: {
              id: `rev_del_${idAttr}_${generateRandomId(4)}`,
              type: 'delete',
              author: authorAttr,
              createdAt: dateAttr,
              status: 'pending',
            },
          });
        }
        continue;
      }

      if (/<w:br\s[^>]*w:type="page"/.test(chunk)) {
        outSegs.push({ pageBreak: true });
      }
      if (/<w:tab(?:\s|\/|>)/.test(chunk)) {
        outSegs.push({ tab: true });
      }
      for (const fnMatch of chunk.matchAll(/<w:footnoteReference\b[^>]*w:id="([^"]+)"[^>]*\/?>/g)) {
        const fnId = fnMatch[1];
        if (Number(fnId) > 0 || (fnId !== '0' && fnId !== '-1')) {
          outSegs.push({
            noteRef: {
              noteId: `footnote_${fnId}`,
              noteType: 'footnote',
              label: `${fnId}`,
            },
          });
        }
      }
      for (const enMatch of chunk.matchAll(/<w:endnoteReference\b[^>]*w:id="([^"]+)"[^>]*\/?>/g)) {
        const enId = enMatch[1];
        if (Number(enId) > 0 || (enId !== '0' && enId !== '-1')) {
          outSegs.push({
            noteRef: {
              noteId: `endnote_${enId}`,
              noteType: 'endnote',
              label: `${enId}`,
            },
          });
        }
      }
      if (/<w:drawing[\s>]/.test(chunk)) {
        const extracted = extractDrawingFromXmlChunk(
          chunk,
          relsMap,
          entries,
          collectedDrawings,
          inlineBlocksQueue,
          warningsCounter,
          docUnitId
        );
        if (extracted) {
          lastExtractedDataUri = extracted.dataUri;
          outSegs.push(DataStreamTreeTokenType.CUSTOM_BLOCK);
        }
      }

      for (const crMatch of chunk.matchAll(/<w:commentReference\b[^>]*w:id="([^"]+)"[^>]*\/?>/g)) {
        const crId = crMatch[1];
        if (crId && !numCtx?.openedCommentIds?.has(crId)) {
          numCtx?.openedCommentIds?.add(crId);
          const info = numCtx?.commentsMap?.get(crId);
          outSegs.push({
            commentStart: {
              wId: crId,
              id: info?.id || `cmt_${crId}`,
              author: info?.author || '审阅者',
              createdAt: info?.createdAt || new Date().toISOString(),
              initials: info?.initials,
              content: info?.content || '',
              resolved: info?.resolved ?? false,
              replies: info?.replies ?? [],
            },
          });
          outSegs.push({ commentEnd: { wId: crId } });
        }
      }

      const textMatches = Array.from(chunk.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
        unescapeXml(m[1])
      );
      const plain = textMatches.join('');
      if (plain) {
        const style = parseRunStyleFromXml(chunk, themeFonts);
        outSegs.push(style ? { text: plain, style } : plain);
      }
    }

    if (fieldDepth > 0) {
      fieldDepth = 0;
      finalizeComplexField();
    }
    return outSegs;
  };

  // Strip `<w:pPr>...</w:pPr>` before inline tokenization so `<w:pPr><w:rPr>` is never mistaken for a run
  const pBodyOnly = pPrXml ? pXml.replace(pPrXml, '') : pXml;
  const segments = parseInlineSegments(pBodyOnly);

  const plainJoined = segments
    .map((s) => (typeof s === 'string' ? s : 'text' in s ? s.text : ''))
    .join('')
    .trim();

  let detectedCallout: IDocCalloutBlock | undefined;
  let detectedQuote: IDocQuoteBlock | undefined;

  if (pBdrXml && plainJoined) {
    const leftSzMatch = pBdrXml.match(/<w:left\b[^>]*w:sz="(\d+)"[^>]*w:color="([0-9a-fA-F]{6})"/);
    const hasTopBdr = /<w:top\b/.test(pBdrXml);
    const shdFillMatch = pPrXml.match(/<w:shd\b[^>]*w:fill="([0-9a-fA-F]{6})"/);
    const indLeftMatch = pPrXml.match(/<w:ind\b[^>]*w:left="(\d+)"/);

    if (!hasTopBdr && leftSzMatch && Number(leftSzMatch[1]) >= 16 && indLeftMatch) {
      const lineHex = `#${leftSzMatch[2].toUpperCase()}`;
      const dashParts = plainJoined.split(/\s+—\s+/);
      detectedQuote = {
        id: `quote_${generateRandomId(6)}`,
        text: dashParts[0] || plainJoined,
        ...(dashParts.length > 1 ? { citation: dashParts.slice(1).join(' — ') } : {}),
        lineColor: lineHex,
        textColor: '#4E5565',
      };
      pStyle.indentStart = { v: Math.round(Number(indLeftMatch[1]) / 20) };
    } else if (hasTopBdr && leftSzMatch && Number(leftSzMatch[1]) >= 18 && shdFillMatch) {
      const borderHex = `#${leftSzMatch[2].toUpperCase()}`;
      const bgHex = `#${shdFillMatch[1].toUpperCase()}`;
      const badgeMatch = plainJoined.match(/^(\[[^\]]+\])\s*([\s\S]*)$/);
      const badge = badgeMatch?.[1];
      const bodyStr = badgeMatch ? badgeMatch[2] : plainJoined;
      const preset: DocCalloutPreset =
        badge === '[注意]'
          ? 'warning'
          : badge === '[重要]'
            ? 'danger'
            : badge === '[合规]'
              ? 'success'
              : badge === '[说明]'
                ? 'neutral'
                : 'info';
      detectedCallout = {
        id: `callout_${generateRandomId(6)}`,
        preset,
        ...(badge ? { title: badge } : {}),
        text: bodyStr || plainJoined,
        backgroundColor: bgHex,
        borderColor: borderHex,
        textColor: '#1B1C1F',
      };
    }
  }

  if (!detectedQuote) {
    applyParagraphSpacingAndIndentFromPrXml(pPrXml, pStyle, true);
  }

  // Parse general paragraph borders & shading (`<w:pBdr>` / `<w:shd>`) when not a Callout or Quote
  if (!detectedCallout && !detectedQuote) {
    const shdFillOnly = pPrXml.match(/<w:shd\b[^>]*w:fill="([0-9a-fA-F]{6})"/);
    if (pBdrXml || shdFillOnly) {
      const bsSpec: IDocParagraphBorderShadingSpec = {};
      const parseEdge = (tag: string): { line: string; spacePt?: number } | null => {
        const m = pBdrXml.match(new RegExp(`<w:${tag}\\b([^>]*)\\/?>`));
        if (!m) return null;
        const attrs = m[1] || '';
        const val = (attrs.match(/w:val="([^"]+)"/)?.[1] || 'single').toLowerCase();
        if (val === 'none' || val === 'nil') return null;
        const sz = Number(attrs.match(/w:sz="(\d+)"/)?.[1] ?? 8);
        const space = attrs.match(/w:space="(\d+)"/)?.[1];
        const col = (attrs.match(/w:color="([0-9a-fA-F]{6})"/)?.[1] || '2C53F1').toUpperCase();
        const styleTok = val === 'double' ? 'double' : val.includes('dash') || val.includes('dot') ? 'dashed' : 'solid';
        const pt = Math.max(0.5, Math.round((sz / 8) * 100) / 100);
        return {
          line: `${pt}pt ${styleTok} #${col}`,
          ...(space ? { spacePt: Number(space) } : {}),
        };
      };
      const topE = parseEdge('top');
      const botE = parseEdge('bottom');
      const leftE = parseEdge('left');
      const rightE = parseEdge('right');
      if (topE) bsSpec.topBorder = topE.line;
      if (botE) bsSpec.bottomBorder = botE.line;
      if (leftE) bsSpec.leftBorder = leftE.line;
      if (rightE) bsSpec.rightBorder = rightE.line;
      const pad = topE?.spacePt ?? botE?.spacePt ?? leftE?.spacePt ?? rightE?.spacePt;
      if (pad !== undefined) bsSpec.paddingPt = pad;
      if (shdFillOnly) bsSpec.shadingFill = `#${shdFillOnly[1].toUpperCase()}`;

      if (Object.keys(bsSpec).length > 0) {
        pStyle.yudaoBorderShading = bsSpec;
        if (!plainJoined && botE && !topE && !leftE && !rightE) {
          pStyle.yudaoHorizontalDivider = botE.line.includes('double')
            ? 'double'
            : botE.line.includes('dashed')
              ? 'dashed'
              : 'single';
        }
      }
    }
  }

  return {
    kind: 'paragraph',
    segments: segments.length > 0 ? segments : [''],
    ...(pStyleVal ? { styleId: pStyleVal } : {}),
    ...(Object.keys(pStyle).length > 0 ? { paragraphStyle: pStyle } : {}),
    ...(parsedBullet ? { bullet: parsedBullet } : {}),
    ...(detectedCallout ? { callout: detectedCallout } : {}),
    ...(detectedQuote ? { quote: detectedQuote } : {}),
  };
}

/**
 * Extracts top-level `<w:p>`, `<w:tbl>`, and block-level `<w:sdt>` elements in document order without flattening table cells!
 */
function tokenizeBodyTopLevelBlocks(bodyXml: string): Array<{ tag: 'p' | 'tbl' | 'sdt'; xml: string }> {
  const blocks: Array<{ tag: 'p' | 'tbl' | 'sdt'; xml: string }> = [];
  const tagRe = /<\/?w:(p|tbl|sdt)(?=[\s/>])[^>]*>/g;
  let depthP = 0;
  let depthTbl = 0;
  let depthSdt = 0;
  let currentTag: 'p' | 'tbl' | 'sdt' | null = null;
  let startIdx = -1;
  let m: RegExpExecArray | null;

  while ((m = tagRe.exec(bodyXml)) !== null) {
    const full = m[0];
    const name = m[1] as 'p' | 'tbl' | 'sdt';
    const isClose = full.startsWith('</');
    const isSelfClose = full.endsWith('/>');

    if (!currentTag) {
      if (!isClose) {
        if (isSelfClose) {
          blocks.push({ tag: name, xml: full });
        } else {
          currentTag = name;
          startIdx = m.index;
          if (name === 'p') depthP = 1;
          else if (name === 'tbl') depthTbl = 1;
          else depthSdt = 1;
        }
      }
      continue;
    }

    if (isSelfClose) continue;
    if (name === 'p') {
      depthP += isClose ? -1 : 1;
    } else if (name === 'tbl') {
      depthTbl += isClose ? -1 : 1;
    } else {
      depthSdt += isClose ? -1 : 1;
    }

    if (currentTag === 'p' && depthP === 0) {
      blocks.push({ tag: 'p', xml: bodyXml.slice(startIdx, m.index + full.length) });
      currentTag = null;
    } else if (currentTag === 'tbl' && depthTbl === 0) {
      blocks.push({ tag: 'tbl', xml: bodyXml.slice(startIdx, m.index + full.length) });
      currentTag = null;
    } else if (currentTag === 'sdt' && depthSdt === 0) {
      blocks.push({ tag: 'sdt', xml: bodyXml.slice(startIdx, m.index + full.length) });
      currentTag = null;
    }
  }

  return blocks;
}

function tokenizeNestedTagBlocks(xml: string, tagName: 'tr' | 'tc'): string[] {
  const out: string[] = [];
  const tagRe = new RegExp(`<\\/?w:${tagName}(?=[\\s/>])[^>]*>`, 'g');
  let depth = 0;
  let startIdx = -1;
  let m: RegExpExecArray | null;
  while ((m = tagRe.exec(xml)) !== null) {
    const full = m[0];
    const isClose = full.startsWith('</');
    const isSelfClose = full.endsWith('/>');
    if (depth === 0) {
      if (!isClose) {
        if (isSelfClose) {
          out.push(full);
        } else {
          depth = 1;
          startIdx = m.index;
        }
      }
      continue;
    }
    if (isSelfClose) continue;
    depth += isClose ? -1 : 1;
    if (depth === 0 && startIdx >= 0) {
      out.push(xml.slice(startIdx, m.index + full.length));
      startIdx = -1;
    }
  }
  return out;
}

function unwrapCellParagraphBlocks(xml: string): string[] {
  const out: string[] = [];
  for (const blk of tokenizeBodyTopLevelBlocks(xml)) {
    if (blk.tag === 'p') {
      out.push(blk.xml);
    } else if (blk.tag === 'sdt') {
      const cStart = blk.xml.match(/<w:sdtContent(?=[\s>])[^>]*>/);
      const cEnd = blk.xml.lastIndexOf('</w:sdtContent>');
      const inner =
        cStart && cEnd > (cStart.index ?? 0)
          ? blk.xml.slice((cStart.index ?? 0) + cStart[0].length, cEnd)
          : '';
      if (inner) {
        out.push(...unwrapCellParagraphBlocks(inner));
      }
    }
  }
  return out;
}

function scanUnsupportedDocxFeatures(
  xml: string,
  floatingImages: number,
  dynamicFields = 0,
  pctCellMargins = 0
): IDocImportWarning[] {
  const warnings: IDocImportWarning[] = [];
  const check = (
    re: RegExp,
    code: IDocImportWarning['code'],
    label: string
  ) => {
    const matches = xml.match(re);
    if (matches && matches.length > 0) {
      warnings.push({
        code,
        count: matches.length,
        message: `检测到 ${matches.length} 处${label}，浏览器导入不保留该元素（如需高保真建议改用服务端导入）`,
      });
    }
  };

  check(/<v:shape[\s/>]|<wps:wsp[\s/>]/g, 'UNSUPPORTED_SHAPE', '矢量形状 (Shape)');
  check(/<w:txbxContent[\s/>]/g, 'UNSUPPORTED_TEXTBOX', '浮动文本框 (TextBox)');
  check(/<dgm:relIds[\s/>]/g, 'UNSUPPORTED_SMARTART', 'SmartArt 图形');
  check(/<o:OLEObject[\s/>]/g, 'UNSUPPORTED_EMBED', 'OLE 嵌入对象');

  const sectMatches = xml.match(/<w:sectPr[\s/>]/g);
  if (sectMatches && sectMatches.length > 1) {
    warnings.push({
      code: 'MULTI_SECTION_FLATTENED',
      count: sectMatches.length,
      message: `文档包含 ${sectMatches.length} 个分节符，已合并为单节纸张设置`,
    });
  }
  if (floatingImages > 0) {
    warnings.push({
      code: 'FLOATING_IMAGE_INLINE',
      count: floatingImages,
      message: `${floatingImages} 张浮动锚定图片已自动降级为行内嵌入图片`,
    });
  }
  if (dynamicFields > 0) {
    warnings.push({
      code: 'UNSUPPORTED_FIELD',
      count: dynamicFields,
      message:
        '检测到动态页码/文档域（如 PAGE / NUMPAGES），浏览器画布预览将显示缓存静态文本，导出 DOCX 时保留动态域指令',
    });
  }
  if (pctCellMargins > 0) {
    warnings.push({
      code: 'PCT_CELL_MARGIN_APPROXIMATED',
      count: pctCellMargins,
      message:
        '检测到百分比类型的表格单元格边距（w:type="pct"），已按 dxa 近似换算为固定磅值',
    });
  }

  return warnings;
}

function resolveDocxParseArgs(
  titleOrOptions?: string | IDocxParseOptions,
  explicitOptions?: IDocxParseOptions
): {
  title: string;
  options?: IDocxParseOptions;
} {
  if (typeof titleOrOptions === 'string') {
    return {
      title: titleOrOptions || explicitOptions?.title || 'Imported Word Document',
      options: explicitOptions,
    };
  }
  if (titleOrOptions && typeof titleOrOptions === 'object') {
    return {
      title: titleOrOptions.title || 'Imported Word Document',
      options: titleOrOptions,
    };
  }
  return {
    title: explicitOptions?.title || 'Imported Word Document',
    options: explicitOptions,
  };
}

/**
 * Pure-frontend `.docx` parser returning both Univer `IDocumentData` and an explicit loss/warning manifest.
 * Throws `DocxImportError` instead of silently returning placeholder documents when archive/compression/decryption fails!
 */
export async function parseDocxBytesWithReport(
  rawBytes: Uint8Array,
  titleOrOptions?: string | IDocxParseOptions,
  explicitOptions?: IDocxParseOptions
): Promise<IDocxImportReport> {
  const { title, options: parseOptions } = resolveDocxParseArgs(titleOrOptions, explicitOptions);
  const bytes = isEncryptedDocxBytes(rawBytes)
    ? decryptDocxBytes(rawBytes, parseOptions?.password ?? '')
    : rawBytes;
  const entries = await extractAllDocxZipEntries(bytes);
  const decoder = new TextDecoder();
  const docXmlBytes = entries.get('word/document.xml');
  if (!docXmlBytes) {
    throw new DocxImportError(
      'MISSING_DOCUMENT_XML',
      '无效的 DOCX 文件：压缩包内缺少 word/document.xml 主文档部件'
    );
  }
  const xml = decoder.decode(docXmlBytes);

  // Parse word/_rels/document.xml.rels
  const relsMap = new Map<string, string>();
  const relsBytes = entries.get('word/_rels/document.xml.rels');
  if (relsBytes) {
    const relsXml = decoder.decode(relsBytes);
    for (const m of relsXml.matchAll(/<Relationship\s[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g)) {
      relsMap.set(m[1], m[2]);
    }
  }

  const docUnitId = `doc_${generateRandomId(6)}`;

  // Parse `word/numbering.xml` for multi-level list definitions (`<w:abstractNum>` + `<w:num>`)
  const numIdToInfo = new Map<
    number,
    { listId: string; glyphType: DocListGlyphType; levels?: Record<number, DocListGlyphType> }
  >();
  const xmlListDefinitions: Record<
    string,
    { glyphType: DocListGlyphType; levels?: Record<number, DocListGlyphType> }
  > = {};
  const numberingBytes = entries.get('word/numbering.xml');
  if (numberingBytes) {
    const numXml = decoder.decode(numberingBytes);
    const abstractMap = new Map<
      number,
      { listId?: string; glyphType: DocListGlyphType; levels: Record<number, DocListGlyphType> }
    >();
    const mapOoxmlFmtToGlyph = (fmt: string, lvlText: string): DocListGlyphType => {
      if (lvlText.includes('\u2610') || lvlText.includes('\u2611') || lvlText.includes('\u2612')) {
        return 'checkbox';
      }
      if (fmt === 'decimal' || fmt === 'decimalZero') return 'decimal';
      if (fmt === 'lowerLetter' || fmt === 'upperLetter') return 'lowerLetter';
      if (fmt === 'upperRoman' || fmt === 'lowerRoman') return 'upperRoman';
      if (
        fmt === 'chineseCounting' ||
        fmt === 'japaneseCounting' ||
        fmt === 'ideographTraditional' ||
        fmt === 'chineseCountingThousand'
      ) {
        return 'chineseCounting';
      }
      return 'bullet';
    };
    for (const am of numXml.matchAll(/<w:abstractNum\b([^>]*)>([\s\S]*?)<\/w:abstractNum>/g)) {
      const aAttrs = am[1] || '';
      const aInner = am[2] || '';
      const absId = Number(aAttrs.match(/w:abstractNumId="(\d+)"/)?.[1] ?? -1);
      if (absId < 0) continue;
      const customListId = aAttrs.match(/w:yudaoListId="([^"]+)"/)?.[1];
      const levels: Record<number, DocListGlyphType> = {};
      for (const lm of aInner.matchAll(/<w:lvl\b([^>]*)>([\s\S]*?)<\/w:lvl>/g)) {
        const ilvl = Number((lm[1] || '').match(/w:ilvl="(\d+)"/)?.[1] ?? 0);
        const lInner = lm[2] || '';
        const fmt = lInner.match(/<w:numFmt\s[^>]*w:val="([^"]+)"/)?.[1] || 'bullet';
        const lvlTxt = unescapeXml(lInner.match(/<w:lvlText\s[^>]*w:val="([^"]*)"/)?.[1] || '');
        levels[ilvl] = mapOoxmlFmtToGlyph(fmt, lvlTxt);
      }
      const g0 = levels[0] ?? 'bullet';
      abstractMap.set(absId, {
        listId: customListId ? unescapeXml(customListId) : undefined,
        glyphType: g0,
        levels,
      });
    }
    for (const nm of numXml.matchAll(/<w:num\b([^>]*)>([\s\S]*?)<\/w:num>/g)) {
      const numId = Number((nm[1] || '').match(/w:numId="(\d+)"/)?.[1] ?? 0);
      const absId = Number((nm[2] || '').match(/<w:abstractNumId\s[^>]*w:val="(\d+)"/)?.[1] ?? -1);
      if (numId <= 0) continue;
      const abs = abstractMap.get(absId);
      const gType = abs?.glyphType ?? (numId === 2 ? 'decimal' : 'bullet');
      const isOrd =
        gType === 'decimal' ||
        gType === 'lowerLetter' ||
        gType === 'upperRoman' ||
        gType === 'chineseCounting';
      const listId = abs?.listId || (isOrd ? `ORDER_LIST_${numId}` : `BULLET_LIST_${numId}`);
      numIdToInfo.set(numId, { listId, glyphType: gType, levels: abs?.levels });
      xmlListDefinitions[listId] = { glyphType: gType, levels: abs?.levels };
    }
  }
  // Parse `word/comments.xml` for OOXML document comments (`<w:comment w:id="..." w:author="..." w:date="..." w:initials="...">`)
  const commentsMap = new Map<string, IParsedOoxmlCommentInfo>();
  const commentsBytes = entries.get('word/comments.xml');
  if (commentsBytes) {
    const commentsXml = decoder.decode(commentsBytes);
    for (const cm of commentsXml.matchAll(/<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g)) {
      const cAttrs = cm[1] || '';
      const cInner = cm[2] || '';
      const wId = cAttrs.match(/w:id="([^"]+)"/)?.[1];
      if (!wId) continue;
      const author = unescapeXml(cAttrs.match(/w:author="([^"]*)"/)?.[1] || '审阅者');
      const createdAt = unescapeXml(cAttrs.match(/w:date="([^"]*)"/)?.[1] || new Date().toISOString());
      const initials = unescapeXml(
        cAttrs.match(/w:initials="([^"]*)"/)?.[1] || computeAuthorInitials(author)
      );
      const resolved = /w15:done="(?:1|true)"/i.test(cAttrs);
      const mainLines: string[] = [];
      const replies: IDocCommentReply[] = [];
      for (const pm of cInner.matchAll(/<w:p\b([^>]*)>([\s\S]*?)<\/w:p>/g)) {
        const pAttrs = pm[1] || '';
        const pInner = pm[2] || '';
        const pText = Array.from(pInner.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g))
          .map((tm) => unescapeXml(tm[1]))
          .join('');
        const repAuthorMatch = pAttrs.match(/w:yudaoReplyAuthor="([^"]*)"/);
        if (repAuthorMatch) {
          const repAuthor = unescapeXml(repAuthorMatch[1]);
          const repDate = unescapeXml(
            pAttrs.match(/w:yudaoReplyDate="([^"]*)"/)?.[1] || createdAt
          );
          const repInitials = unescapeXml(
            pAttrs.match(/w:yudaoReplyInitials="([^"]*)"/)?.[1] || computeAuthorInitials(repAuthor)
          );
          const repId = unescapeXml(
            pAttrs.match(/w:yudaoReplyId="([^"]*)"/)?.[1] || `cmtr_${generateRandomId(6)}`
          );
          replies.push({
            id: repId,
            author: repAuthor,
            createdAt: repDate,
            initials: repInitials,
            content: pText,
          });
        } else {
          mainLines.push(pText);
        }
      }
      commentsMap.set(wId, {
        id: `cmt_${wId}`,
        author,
        createdAt,
        initials,
        content: mainLines.join('\n').trim(),
        resolved,
        replies,
      });
    }
  }
  const themeBytes = entries.get('word/theme/theme1.xml');
  const themeFonts = themeBytes ? parseThemeFontsFromXml(decoder.decode(themeBytes)) : undefined;
  const numCtx: INumberingImportContext = {
    numIdToInfo,
    docUnitId,
    commentsMap,
    openedCommentIds: new Set<string>(),
    themeFonts,
  };

  const bodyInnerMatch = xml.match(/<w:body[\s>]([\s\S]*?)<\/w:body>/);
  const bodyXml = bodyInnerMatch ? bodyInnerMatch[1] : xml;

  const collectedDrawings: Record<string, any> = {};
  const inlineBlocksQueue: Array<{ blockId: string }> = [];
  const warningsCounter: IDocImportWarningsCounter = {
    floatingImages: 0,
    dynamicFields: 0,
    pctCellMargins: 0,
  };
  const xmlTableDirections: Record<string, DocTextDirection> = {};
  const xmlTableBorderPresets: Record<string, DocTableBorderPreset> = {};
  const xmlTableCellProperties: Record<string, IDocTableCellProperties> = {};
  const xmlMiniSheets: Record<string, IDocMiniSheet> = {};
  const xmlTableAutoFitWindow = new Set<string>();
  let detectedTocSpan = null as {
    startTopParaIdx: number;
    endTopParaIdx: number;
    maxLevel: number;
    showPageNumbers: boolean;
  } | null;
  let detectedTermIndexSpan = null as {
    startTopParaIdx: number;
    endTopParaIdx: number;
    columns: 1 | 2;
    groupByInitial: boolean;
    instrText: string;
  } | null;
  let detectedToaSpan = null as {
    startTopParaIdx: number;
    endTopParaIdx: number;
    category: string | 'all';
    includePassim: boolean;
    leader: 'dot' | 'hyphen' | 'none';
    instrText: string;
  } | null;

  // ECMA-376 §17.4.42 / Word Normal Table default cell margins: top/bottom = 0, start/end = 108 dxa (5.4 pt)
  const OOXML_DEFAULT_CELL_MARGIN_PT: IDocBuilderCellMarginPt = {
    top: 0,
    bottom: 0,
    start: 5.4,
    end: 5.4,
  };

  type PartialCellMarginPt = Partial<IDocBuilderCellMarginPt>;

  const parseOoxmlBorderTag = (
    containerXml: string,
    edgeTag: string
  ): IDocCellBorderEdgeSpec | undefined => {
    if (!containerXml) return undefined;
    const em = containerXml.match(new RegExp(`<w:${edgeTag}\\b([^>]*)\\/?>`));
    if (!em) return undefined;
    const eAttrs = em[1] || '';
    const rawVal = (eAttrs.match(/w:val="([^"]+)"/)?.[1] || 'single').toLowerCase();
    if (rawVal === 'none' || rawVal === 'nil') {
      return { style: 'none', widthPt: 0 };
    }
    const szEighths = Number(eAttrs.match(/w:sz="(\d+)"/)?.[1] ?? 4);
    const widthPt = Math.max(0.25, Math.round((szEighths / 8) * 100) / 100);
    const rawColor = (eAttrs.match(/w:color="([0-9a-fA-F]{6})"/)?.[1] || 'CBD5E1').toUpperCase();
    const style: IDocCellBorderEdgeSpec['style'] =
      rawVal === 'double'
        ? 'double'
        : rawVal.includes('dash')
          ? 'dashed'
          : rawVal.includes('dot')
            ? 'dotted'
            : 'single';
    return { style, widthPt, color: `#${rawColor}` };
  };

  const parseOoxmlCellMarginXml = (
    containerXml: string,
    warnOut?: IDocImportWarningsCounter
  ): PartialCellMarginPt | undefined => {
    if (!containerXml) return undefined;
    const marBlock =
      containerXml.match(/<w:(?:tcMar|tblCellMar)[\s>][\s\S]*?<\/w:(?:tcMar|tblCellMar)>/)?.[0] ||
      '';
    if (!marBlock) return undefined;

    const readSidePt = (tagCandidates: string[]): number | undefined => {
      for (const tag of tagCandidates) {
        const m = marBlock.match(new RegExp(`<w:${tag}\\b([^>]*)\\/?>`));
        if (!m) continue;
        const attrs = m[1] || '';
        const rawType = (attrs.match(/\bw:type="([^"]+)"/)?.[1] || '').toLowerCase();
        const rawW = attrs.match(/\bw:w="(-?\d+(?:\.\d+)?)"/)?.[1];
        if (rawType === 'nil') {
          return 0;
        }
        if (rawType === 'auto' && (rawW === undefined || Number(rawW) === 0)) {
          return undefined;
        }
        if (rawType === 'pct') {
          if (warnOut) {
            warnOut.pctCellMargins = (warnOut.pctCellMargins ?? 0) + 1;
          }
          const numPct = rawW !== undefined ? Number(rawW) : 0;
          return Number.isFinite(numPct)
            ? Math.max(0, Math.round((numPct / 20) * 1000) / 1000)
            : 0;
        }
        if (rawW === undefined) {
          return undefined;
        }
        const numDxa = Number(rawW);
        if (!Number.isFinite(numDxa)) return undefined;
        return Math.max(0, Math.round((numDxa / 20) * 1000) / 1000);
      }
      return undefined;
    };

    const top = readSidePt(['top']);
    const bottom = readSidePt(['bottom']);
    const start = readSidePt(['start', 'left']);
    const end = readSidePt(['end', 'right']);
    if (top === undefined && bottom === undefined && start === undefined && end === undefined) {
      return undefined;
    }
    return {
      ...(top !== undefined ? { top } : {}),
      ...(bottom !== undefined ? { bottom } : {}),
      ...(start !== undefined ? { start } : {}),
      ...(end !== undefined ? { end } : {}),
    };
  };

  const hasAnyMarginSide = (m?: PartialCellMarginPt): boolean =>
    Boolean(
      m &&
        (m.top !== undefined ||
          m.bottom !== undefined ||
          m.start !== undefined ||
          m.end !== undefined)
    );

  const resolveCascadedMarginPt = (
    tcMar?: PartialCellMarginPt,
    trMar?: PartialCellMarginPt,
    tblMar?: PartialCellMarginPt,
    styleMar?: PartialCellMarginPt
  ): IDocBuilderCellMarginPt => ({
    top:
      tcMar?.top ??
      trMar?.top ??
      tblMar?.top ??
      styleMar?.top ??
      OOXML_DEFAULT_CELL_MARGIN_PT.top,
    bottom:
      tcMar?.bottom ??
      trMar?.bottom ??
      tblMar?.bottom ??
      styleMar?.bottom ??
      OOXML_DEFAULT_CELL_MARGIN_PT.bottom,
    start:
      tcMar?.start ??
      trMar?.start ??
      tblMar?.start ??
      styleMar?.start ??
      OOXML_DEFAULT_CELL_MARGIN_PT.start,
    end:
      tcMar?.end ??
      trMar?.end ??
      tblMar?.end ??
      styleMar?.end ??
      OOXML_DEFAULT_CELL_MARGIN_PT.end,
  });

  // Pre-parse `word/styles.xml` `<w:style w:type="table">` for 4-level table margin & border inheritance
  interface IRawTableStyleDef {
    basedOn?: string;
    cellMargin?: PartialCellMarginPt;
    pctCount: number;
    borders?: Partial<
      Record<'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV', IDocCellBorderEdgeSpec>
    >;
  }
  const stylesBytes = entries.get('word/styles.xml');
  const stylesXmlText = stylesBytes ? decoder.decode(stylesBytes) : '';
  const rawTableStyles = new Map<string, IRawTableStyleDef>();
  let defaultTableStyleId = '';
  if (stylesXmlText) {
    for (const sm of stylesXmlText.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
      const sAttrs = sm[1] || '';
      const sType = (sAttrs.match(/\bw:type="([^"]+)"/)?.[1] || '').toLowerCase();
      if (sType !== 'table') continue;
      const sId = unescapeXml(sAttrs.match(/\bw:styleId="([^"]+)"/)?.[1] || '');
      if (!sId) continue;
      if (/\bw:default="(?:1|true|on)"/i.test(sAttrs) || (!defaultTableStyleId && sId === 'TableNormal')) {
        defaultTableStyleId = sId;
      }
      // Strip conditional `<w:tblStylePr>` overrides so only the style's base `<w:tblPr>` is inherited
      const baseInner = (sm[2] || '').replace(/<w:tblStylePr[\s>][\s\S]*?<\/w:tblStylePr>/g, '');
      const basedOn = unescapeXml(
        baseInner.match(/<w:basedOn\b[^>]*\bw:val="([^"]+)"/)?.[1] || ''
      ) || undefined;
      const sTblPr = baseInner.match(/<w:tblPr[\s>][\s\S]*?<\/w:tblPr>/)?.[0] || '';
      const styleWarnCounter: IDocImportWarningsCounter = { floatingImages: 0, pctCellMargins: 0 };
      const cellMargin = parseOoxmlCellMarginXml(sTblPr, styleWarnCounter);
      const sBordersXml =
        sTblPr.match(/<w:tblBorders[\s>][\s\S]*?<\/w:tblBorders>/)?.[0] || '';
      let borders: IRawTableStyleDef['borders'];
      if (sBordersXml) {
        borders = {
          top: parseOoxmlBorderTag(sBordersXml, 'top'),
          bottom: parseOoxmlBorderTag(sBordersXml, 'bottom'),
          left: parseOoxmlBorderTag(sBordersXml, 'left'),
          right: parseOoxmlBorderTag(sBordersXml, 'right'),
          insideH: parseOoxmlBorderTag(sBordersXml, 'insideH'),
          insideV: parseOoxmlBorderTag(sBordersXml, 'insideV'),
        };
      }
      rawTableStyles.set(sId, {
        basedOn,
        cellMargin,
        pctCount: styleWarnCounter.pctCellMargins ?? 0,
        borders,
      });
    }
  }

  const countedStylePctIds = new Set<string>();
  const resolveTableStyleCascade = (
    styleId: string
  ): {
    cellMargin?: PartialCellMarginPt;
    borders?: Partial<
      Record<'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV', IDocCellBorderEdgeSpec>
    >;
  } | undefined => {
    if (!styleId || !rawTableStyles.has(styleId)) return undefined;
    const chain: Array<{ id: string; def: IRawTableStyleDef }> = [];
    const visited = new Set<string>();
    let cur: string | undefined = styleId;
    while (cur && !visited.has(cur)) {
      visited.add(cur);
      const d = rawTableStyles.get(cur);
      if (!d) break;
      chain.push({ id: cur, def: d });
      cur = d.basedOn;
    }
    if (chain.length === 0) return undefined;
    const mergedMargin: PartialCellMarginPt = {};
    const mergedBorders: NonNullable<IRawTableStyleDef['borders']> = {};
    // Walk from root ancestor -> leaf child so child overrides parent per side
    for (let i = chain.length - 1; i >= 0; i--) {
      const { id, def } = chain[i];
      if (def.pctCount > 0 && !countedStylePctIds.has(id)) {
        countedStylePctIds.add(id);
        warningsCounter.pctCellMargins = (warningsCounter.pctCellMargins ?? 0) + def.pctCount;
      }
      if (def.cellMargin) {
        if (def.cellMargin.top !== undefined) mergedMargin.top = def.cellMargin.top;
        if (def.cellMargin.bottom !== undefined) mergedMargin.bottom = def.cellMargin.bottom;
        if (def.cellMargin.start !== undefined) mergedMargin.start = def.cellMargin.start;
        if (def.cellMargin.end !== undefined) mergedMargin.end = def.cellMargin.end;
      }
      if (def.borders) {
        for (const edge of ['top', 'bottom', 'left', 'right', 'insideH', 'insideV'] as const) {
          if (def.borders[edge]) mergedBorders[edge] = def.borders[edge];
        }
      }
    }
    return {
      cellMargin: hasAnyMarginSide(mergedMargin) ? mergedMargin : undefined,
      borders: Object.keys(mergedBorders).length > 0 ? mergedBorders : undefined,
    };
  };

  const toCoreTableBorder = (edge: IDocCellBorderEdgeSpec): ITableCellBorder => {
    if (edge.style === 'none' || edge.widthPt === 0) {
      return {
        color: { rgb: '#ffffff' },
        width: { v: 0, u: NumberUnitType.POINT },
        dashStyle: DashStyleType.DASH_STYLE_UNSPECIFIED,
      };
    }
    const dashStyle =
      edge.style === 'dotted'
        ? DashStyleType.DOT
        : edge.style === 'dashed'
          ? DashStyleType.DASH
          : DashStyleType.SOLID;
    return {
      color: { rgb: (edge.color || '#CBD5E1').toUpperCase() },
      width: { v: edge.widthPt ?? 0.5, u: NumberUnitType.POINT },
      dashStyle,
    };
  };

  const parseTblBordersPreset = (tblPrXml: string): DocTableBorderPreset | undefined => {
    const bXml = tblPrXml.match(/<w:tblBorders[\s>][\s\S]*?<\/w:tblBorders>/)?.[0];
    if (!bXml) return undefined;
    const isOn = (tag: string) => {
      const m = bXml.match(new RegExp(`<w:${tag}\\b([^>]*)\\/?>`));
      if (!m) return false;
      const v = (m[1].match(/w:val="([^"]+)"/)?.[1] || '').toLowerCase();
      return v !== '' && v !== 'none' && v !== 'nil';
    };
    const hasDash = /w:val="(?:dashed|dashSmallGap|dotted)"/.test(bXml);
    if (hasDash) return 'dash';
    const ext = isOn('top') || isOn('bottom') || isOn('left') || isOn('right');
    const inn = isOn('insideH') || isOn('insideV');
    if (!ext && !inn) return 'empty';
    if (ext && !inn) return 'external';
    if (!ext && inn) return 'internal';
    return 'all';
  };

  const parseTableXmlToBuilder = (
    tblXml: string,
    storyRelsMap: Map<string, string>,
    storyInlineQueue: Array<{ blockId: string }>
  ): IDocBuilderTableInput | null => {
    const tableId = `tbl_${generateRandomId(6)}`;
    const firstTrMatch = tblXml.match(/<w:tr(?=[\s>])/);
    const tblHeadXml =
      firstTrMatch && typeof firstTrMatch.index === 'number'
        ? tblXml.slice(0, firstTrMatch.index)
        : tblXml;
    const tblPrXml = tblHeadXml.match(/<w:tblPr[\s>][\s\S]*?<\/w:tblPr>/)?.[0] || '';
    const tblGridXml = tblHeadXml.match(/<w:tblGrid[\s>][\s\S]*?<\/w:tblGrid>/)?.[0] || '';

    const rawTblStyleId = unescapeXml(
      tblPrXml.match(/<w:tblStyle\b[^>]*\bw:val="([^"]+)"/)?.[1] || ''
    );
    const effectiveTblStyleId = rawTblStyleId || defaultTableStyleId;
    const inheritedTblStyle = effectiveTblStyleId
      ? resolveTableStyleCascade(effectiveTblStyleId)
      : undefined;
    const tblCellMar = parseOoxmlCellMarginXml(tblPrXml, warningsCounter);
    const tableCellMarginPt =
      hasAnyMarginSide(tblCellMar) || hasAnyMarginSide(inheritedTblStyle?.cellMargin)
        ? resolveCascadedMarginPt(undefined, undefined, tblCellMar, inheritedTblStyle?.cellMargin)
        : undefined;

    if (
      /<w:bidiVisual(?:\s|\/|>)/.test(tblPrXml) &&
      !/<w:bidiVisual\s[^>]*w:val="(?:0|false)"/.test(tblPrXml)
    ) {
      xmlTableDirections[tableId] = 'rtl';
    }
    const tblCaptionVal = unescapeXml(
      tblPrXml.match(/<w:tblCaption\b[^>]*\bw:val="([^"]*)"/)?.[1] || ''
    );
    const tblDescVal = unescapeXml(
      tblPrXml.match(/<w:tblDescription\b[^>]*\bw:val="([^"]*)"/)?.[1] || ''
    );
    if (tblCaptionVal.startsWith('YUDAO_MINI_SHEET:') && tblDescVal) {
      try {
        const parsedMs = JSON.parse(tblDescVal) as IDocMiniSheet;
        if (parsedMs && typeof parsedMs === 'object') {
          const msId = parsedMs.id || tblCaptionVal.slice('YUDAO_MINI_SHEET:'.length).trim();
          xmlMiniSheets[msId] = evaluateDocMiniSheet({
            ...parsedMs,
            id: msId,
            tableId,
          });
        }
      } catch {
        // Ignore malformed tblDescription JSON
      }
    }
    const detectedPreset = parseTblBordersPreset(tblPrXml);
    if (detectedPreset) {
      xmlTableBorderPresets[tableId] = detectedPreset;
    }
    const tblBordersBlockXml = tblPrXml.match(/<w:tblBorders[\s>][\s\S]*?<\/w:tblBorders>/)?.[0] || '';
    const defaultGridEdge: IDocCellBorderEdgeSpec = {
      style: 'single',
      widthPt: 0.5,
      color: '#CBD5E1',
    };
    const noneGridEdge: IDocCellBorderEdgeSpec = { style: 'none', widthPt: 0 };
    const styleBorders = inheritedTblStyle?.borders;
    const tblLevelBorders = tblBordersBlockXml
      ? {
          top: parseOoxmlBorderTag(tblBordersBlockXml, 'top') ?? styleBorders?.top ?? noneGridEdge,
          bottom:
            parseOoxmlBorderTag(tblBordersBlockXml, 'bottom') ??
            styleBorders?.bottom ??
            noneGridEdge,
          left:
            parseOoxmlBorderTag(tblBordersBlockXml, 'left') ?? styleBorders?.left ?? noneGridEdge,
          right:
            parseOoxmlBorderTag(tblBordersBlockXml, 'right') ??
            styleBorders?.right ??
            noneGridEdge,
          insideH:
            parseOoxmlBorderTag(tblBordersBlockXml, 'insideH') ??
            styleBorders?.insideH ??
            noneGridEdge,
          insideV:
            parseOoxmlBorderTag(tblBordersBlockXml, 'insideV') ??
            styleBorders?.insideV ??
            noneGridEdge,
        }
      : styleBorders
        ? {
            top: styleBorders.top ?? noneGridEdge,
            bottom: styleBorders.bottom ?? noneGridEdge,
            left: styleBorders.left ?? noneGridEdge,
            right: styleBorders.right ?? noneGridEdge,
            insideH: styleBorders.insideH ?? noneGridEdge,
            insideV: styleBorders.insideV ?? noneGridEdge,
          }
        : {
            top: defaultGridEdge,
            bottom: defaultGridEdge,
            left: defaultGridEdge,
            right: defaultGridEdge,
            insideH: defaultGridEdge,
            insideV: defaultGridEdge,
          };
    const tableBorderDefaults: ITableBorderDefaults = {
      top: toCoreTableBorder(tblLevelBorders.top),
      left: toCoreTableBorder(tblLevelBorders.left),
      bottom: toCoreTableBorder(tblLevelBorders.bottom),
      right: toCoreTableBorder(tblLevelBorders.right),
      insideHorizontal: toCoreTableBorder(tblLevelBorders.insideH),
      insideVertical: toCoreTableBorder(tblLevelBorders.insideV),
    };

    let yudaoTblWidthType: 'dxa' | 'pct' | 'auto' | 'nil' | undefined;
    let yudaoTblWidthDxa: number | undefined;
    let yudaoTblWidthPct: number | undefined;
    let tableSize:
      | { type: TableSizeType; width: { v: number; u: NumberUnitType } }
      | undefined;
    const tblWMatch = tblPrXml.match(/<w:tblW\b([^>]*)\/?>/);
    if (tblWMatch) {
      const tblWAttrs = tblWMatch[1] || '';
      const rawWVal = Number(tblWAttrs.match(/\bw:w="(-?\d+)"/)?.[1] ?? 0);
      const rawWType = (
        tblWAttrs.match(/\bw:type="([^"]+)"/)?.[1] || (rawWVal > 0 ? 'dxa' : 'auto')
      ).toLowerCase();
      if (rawWType === 'pct') {
        yudaoTblWidthType = 'pct';
        yudaoTblWidthPct = rawWVal > 0 ? rawWVal : 5000;
        xmlTableAutoFitWindow.add(tableId);
        tableSize = {
          type: TableSizeType.UNSPECIFIED,
          width: { v: 0, u: NumberUnitType.POINT },
        };
      } else if (rawWType === 'nil') {
        yudaoTblWidthType = 'nil';
        tableSize = {
          type: TableSizeType.SPECIFIED,
          width: { v: 0, u: NumberUnitType.POINT },
        };
      } else if (rawWType === 'auto') {
        yudaoTblWidthType = 'auto';
        tableSize = {
          type: TableSizeType.UNSPECIFIED,
          width: { v: 0, u: NumberUnitType.POINT },
        };
      } else {
        yudaoTblWidthType = 'dxa';
        yudaoTblWidthDxa = Math.max(20, Math.round(rawWVal));
        tableSize = {
          type: TableSizeType.SPECIFIED,
          width: { v: Math.max(1, dxaToPt(rawWVal)), u: NumberUnitType.POINT },
        };
      }
    }

    let tableLayout: TableLayoutType | undefined;
    const tblLayoutMatch = tblPrXml.match(/<w:tblLayout\b[^>]*\bw:type="(fixed|autofit)"/i);
    if (tblLayoutMatch) {
      tableLayout =
        tblLayoutMatch[1].toLowerCase() === 'fixed'
          ? TableLayoutType.FIXED
          : TableLayoutType.AUTO_FIT;
    }

    let colWidthsPt = Array.from(tblGridXml.matchAll(/<w:gridCol\b[^>]*\bw:w="(\d+)"/g)).map((m) =>
      Math.max(1, dxaToPt(Number(m[1])))
    );

    const trMatches = tokenizeNestedTagBlocks(tblXml, 'tr');
    const trHeadFullList = trMatches.map((trXml) => {
      const firstTc = trXml.match(/<w:tc(?=[\s>])/);
      return firstTc && typeof firstTc.index === 'number' ? trXml.slice(0, firstTc.index) : trXml;
    });
    const trHeadList = trHeadFullList.map(
      (head) => head.match(/<w:trPr[\s>][\s\S]*?<\/w:trPr>/)?.[0] || ''
    );

    let headerRowCount = 0;
    while (
      headerRowCount < trHeadList.length &&
      /<w:tblHeader(?:\s|\/|>)/.test(trHeadList[headerRowCount]) &&
      !/<w:tblHeader\s[^>]*w:val="(?:0|false|off)"/i.test(trHeadList[headerRowCount])
    ) {
      headerRowCount++;
    }
    const repeatHeaderRow = headerRowCount > 0;
    const rows: Array<Array<IDocBuilderTableCellInput>> = [];
    const rowMeta: NonNullable<IDocBuilderTableInput['rowMeta']> = [];
    const activeVMerges = new Map<number, { startRow: number; colSpan: number }>();

    trMatches.forEach((trXml, trIdx) => {
      const trPrXml = trHeadList[trIdx] || '';
      const tblPrExXml =
        (trHeadFullList[trIdx] || '').match(/<w:tblPrEx[\s>][\s\S]*?<\/w:tblPrEx>/)?.[0] || '';
      const trCellMar = parseOoxmlCellMarginXml(tblPrExXml, warningsCounter);
      const resolvedRowCellMarginPt = hasAnyMarginSide(trCellMar)
        ? resolveCascadedMarginPt(undefined, trCellMar, tblCellMar, inheritedTblStyle?.cellMargin)
        : undefined;
      let rowCantSplit: BooleanNumber | undefined;
      const cantSplitMatch = trPrXml.match(/<w:cantSplit\b([^>]*)\/?>/);
      if (cantSplitMatch) {
        const csOff = /\bw:val="(?:0|false|off)"/i.test(cantSplitMatch[1] || '');
        rowCantSplit = csOff ? BooleanNumber.FALSE : BooleanNumber.TRUE;
      }

      let rowTrHeight: { val: { v: number; u: NumberUnitType }; hRule: TableRowHeightRule };
      const trHeightMatch = trPrXml.match(/<w:trHeight\b([^>]*)\/?>/);
      if (trHeightMatch) {
        const hAttrs = trHeightMatch[1] || '';
        const hDxa = Number(hAttrs.match(/\bw:val="(\d+)"/)?.[1] ?? 0);
        const rawHRule = (hAttrs.match(/\bw:hRule="([^"]+)"/)?.[1] || '').toLowerCase();
        if (rawHRule === 'auto') {
          rowTrHeight = {
            val: { v: 0, u: NumberUnitType.POINT },
            hRule: TableRowHeightRule.AUTO,
          };
        } else if (rawHRule === 'exact') {
          rowTrHeight = {
            val: { v: dxaToPt(hDxa), u: NumberUnitType.POINT },
            hRule: TableRowHeightRule.EXACT,
          };
        } else {
          rowTrHeight = {
            val: { v: dxaToPt(hDxa), u: NumberUnitType.POINT },
            hRule: TableRowHeightRule.AT_LEAST,
          };
        }
      } else {
        rowTrHeight = {
          val: { v: 0, u: NumberUnitType.POINT },
          hRule: TableRowHeightRule.AUTO,
        };
      }

      const tcMatches = tokenizeNestedTagBlocks(trXml, 'tc');
      const rowIdx = rows.length;
      const rowCells: IDocBuilderTableCellInput[] = [];
      let gridCol = 0;

      for (const tcXml of tcMatches) {
        const firstTcBodyMatch = tcXml.match(/<w:(?:p|tbl|sdt)(?=[\s/>])/);
        const tcHeadXml =
          firstTcBodyMatch && typeof firstTcBodyMatch.index === 'number'
            ? tcXml.slice(0, firstTcBodyMatch.index)
            : tcXml;
        const tcPrXml = tcHeadXml.match(/<w:tcPr[\s>][\s\S]*?<\/w:tcPr>/)?.[0] || '';
        const spanMatch = tcPrXml.match(/<w:gridSpan\s[^>]*w:val="(\d+)"/);
        const colSpan = spanMatch ? Math.max(1, Number(spanMatch[1])) : 1;
        const vMergeTag = tcPrXml.match(/<w:vMerge\b([^>]*)\/?>/);
        const isVMergeRestart = Boolean(vMergeTag && /w:val="restart"/.test(vMergeTag[1] || ''));
        const isVMergeContinue = Boolean(vMergeTag && !isVMergeRestart);

        let tcWidthType: 'dxa' | 'pct' | 'auto' | 'nil' | undefined;
        let cellSize:
          | { type: TableSizeType; width: { v: number; u: NumberUnitType } }
          | undefined;
        let yudaoTcWidthPct: number | undefined;
        const tcWMatch = tcPrXml.match(/<w:tcW\b([^>]*)\/?>/);
        if (tcWMatch) {
          const tcWAttrs = tcWMatch[1] || '';
          const rawTcWVal = Number(tcWAttrs.match(/\bw:w="(-?\d+)"/)?.[1] ?? 0);
          const rawTcWType = (
            tcWAttrs.match(/\bw:type="([^"]+)"/)?.[1] || (rawTcWVal > 0 ? 'dxa' : 'auto')
          ).toLowerCase();
          if (rawTcWType === 'pct') {
            tcWidthType = 'pct';
            yudaoTcWidthPct = rawTcWVal > 0 ? rawTcWVal : undefined;
            cellSize = {
              type: TableSizeType.UNSPECIFIED,
              width: { v: 0, u: NumberUnitType.POINT },
            };
          } else if (rawTcWType === 'nil') {
            tcWidthType = 'nil';
            cellSize = {
              type: TableSizeType.SPECIFIED,
              width: { v: 0, u: NumberUnitType.POINT },
            };
          } else if (rawTcWType === 'auto') {
            tcWidthType = 'auto';
            cellSize = {
              type: TableSizeType.UNSPECIFIED,
              width: { v: 0, u: NumberUnitType.POINT },
            };
          } else {
            tcWidthType = 'dxa';
            cellSize = {
              type: TableSizeType.SPECIFIED,
              width: { v: Math.max(1, dxaToPt(rawTcWVal)), u: NumberUnitType.POINT },
            };
          }
        }

        const shdMatch = tcPrXml.match(/<w:shd\s[^>]*w:fill="([0-9a-fA-F]{6})"/);
        const vAlignMatch = tcPrXml.match(/<w:vAlign\s[^>]*w:val="([^"]+)"/)?.[1];
        const tcMar = parseOoxmlCellMarginXml(tcPrXml, warningsCounter);
        const resolvedCellMarginPt = resolveCascadedMarginPt(
          tcMar,
          trCellMar,
          tblCellMar,
          inheritedTblStyle?.cellMargin
        );
        const resolvedVAlign =
          vAlignMatch === 'top'
            ? VerticalAlignmentType.TOP
            : vAlignMatch === 'center'
              ? VerticalAlignmentType.CENTER
              : vAlignMatch === 'bottom'
                ? VerticalAlignmentType.BOTTOM
                : vAlignMatch === 'both'
                  ? VerticalAlignmentType.BOTH
                  : undefined;
        const tcBordersXml = tcPrXml.match(/<w:tcBorders[\s>][\s\S]*?<\/w:tcBorders>/)?.[0] || '';
        const parseTcBorderEdge = (
          edgeTag: 'top' | 'bottom' | 'left' | 'right' | 'tl2br' | 'tr2bl'
        ): IDocCellBorderEdgeSpec | undefined => {
          const em = tcBordersXml.match(new RegExp(`<w:${edgeTag}\\b([^>]*)\\/?>`));
          if (!em) return undefined;
          const eAttrs = em[1] || '';
          const rawVal = (eAttrs.match(/w:val="([^"]+)"/)?.[1] || 'single').toLowerCase();
          if (rawVal === 'none' || rawVal === 'nil') {
            return { style: 'none', widthPt: 0 };
          }
          const szEighths = Number(eAttrs.match(/w:sz="(\d+)"/)?.[1] ?? 4);
          const widthPt = Math.max(0.25, Math.round((szEighths / 8) * 100) / 100);
          const rawColor = (
            eAttrs.match(/w:color="([0-9a-fA-F]{6})"/)?.[1] || 'CBD5E1'
          ).toUpperCase();
          const style: IDocCellBorderEdgeSpec['style'] =
            rawVal === 'double'
              ? 'double'
              : rawVal.includes('dash')
                ? 'dashed'
                : rawVal.includes('dot')
                  ? 'dotted'
                  : 'single';
          return { style, widthPt, color: `#${rawColor}` };
        };
        const parsedCellBorders: IDocTableCellBorders = {};
        const effectiveColCount = Math.max(colWidthsPt.length, tcMatches.length, gridCol + colSpan);
        const inhTop = trIdx === 0 ? tblLevelBorders.top : tblLevelBorders.insideH;
        const inhBot =
          trIdx === trMatches.length - 1 ? tblLevelBorders.bottom : tblLevelBorders.insideH;
        const inhLeft = gridCol === 0 ? tblLevelBorders.left : tblLevelBorders.insideV;
        const inhRight =
          gridCol + colSpan >= effectiveColCount ? tblLevelBorders.right : tblLevelBorders.insideV;
        const bTop = tcBordersXml ? parseTcBorderEdge('top') : undefined;
        const bBot = tcBordersXml ? parseTcBorderEdge('bottom') : undefined;
        const bLeft = tcBordersXml ? parseTcBorderEdge('left') : undefined;
        const bRight = tcBordersXml ? parseTcBorderEdge('right') : undefined;
        const rawDiagDown = tcBordersXml ? parseTcBorderEdge('tl2br') : undefined;
        const rawDiagUp = tcBordersXml ? parseTcBorderEdge('tr2bl') : undefined;
        const bDiagDown = rawDiagDown && rawDiagDown.style !== 'none' ? rawDiagDown : undefined;
        const bDiagUp = rawDiagUp && rawDiagUp.style !== 'none' ? rawDiagUp : undefined;
        parsedCellBorders.top = bTop ?? inhTop;
        parsedCellBorders.bottom = bBot ?? inhBot;
        parsedCellBorders.left = bLeft ?? inhLeft;
        parsedCellBorders.right = bRight ?? inhRight;
        if (bDiagDown) parsedCellBorders.diagonalDown = bDiagDown;
        if (bDiagUp) parsedCellBorders.diagonalUp = bDiagUp;
        const hasExplicitCellBorders = Boolean(
          bTop || bBot || bLeft || bRight || bDiagDown || bDiagUp
        );
        const hasTl2Br = Boolean(bDiagDown);
        const hasTr2Bl = Boolean(bDiagUp);
        const cellProps: IDocTableCellProperties = {};
        if (hasTl2Br && hasTr2Bl) cellProps.slashType = 'both';
        else if (hasTl2Br) cellProps.slashType = 'back';
        else if (hasTr2Bl) cellProps.slashType = 'forward';
        if (bDiagDown) cellProps.diagonalDown = bDiagDown;
        if (bDiagUp) cellProps.diagonalUp = bDiagUp;
        if (vAlignMatch === 'top' || vAlignMatch === 'center' || vAlignMatch === 'bottom') {
          cellProps.verticalAlign = vAlignMatch;
        }
        if (shdMatch) {
          cellProps.backgroundColor = `#${shdMatch[1].toUpperCase()}`;
        }
        if (hasExplicitCellBorders) {
          cellProps.borders = {
            ...(bTop ? { top: bTop } : {}),
            ...(bBot ? { bottom: bBot } : {}),
            ...(bLeft ? { left: bLeft } : {}),
            ...(bRight ? { right: bRight } : {}),
            ...(bDiagDown ? { diagonalDown: bDiagDown } : {}),
            ...(bDiagUp ? { diagonalUp: bDiagUp } : {}),
          };
        }
        if (Object.keys(cellProps).length > 0) {
          xmlTableCellProperties[`${tableId}:${rowIdx}:${gridCol}`] = cellProps;
        }

        if (isVMergeContinue && activeVMerges.has(gridCol)) {
          const masterInfo = activeVMerges.get(gridCol)!;
          const masterCell = rows[masterInfo.startRow]?.[gridCol];
          if (masterCell) {
            masterCell.rowSpan = (masterCell.rowSpan ?? 1) + 1;
          }
          rowCells.push({
            text: '',
            colSpan,
            rowSpan: 0,
            borders: parsedCellBorders,
            ...(hasExplicitCellBorders ? { explicitBorders: cellProps.borders } : {}),
            marginPt: resolvedCellMarginPt,
            ...(resolvedVAlign !== undefined ? { vAlign: resolvedVAlign } : {}),
            ...(tcWidthType ? { tcWidthType } : {}),
            ...(cellSize ? { cellSize } : {}),
            ...(yudaoTcWidthPct !== undefined ? { yudaoTcWidthPct } : {}),
          });
          for (let k = 1; k < colSpan; k++) {
            rowCells.push({
              text: '',
              colSpan: 0,
              rowSpan: 0,
              marginPt: resolvedCellMarginPt,
            });
          }
        } else {
          if (isVMergeRestart) {
            activeVMerges.set(gridCol, { startRow: rowIdx, colSpan });
          } else {
            activeVMerges.delete(gridCol);
          }
          const tcBodyOnly = tcPrXml ? tcXml.replace(tcPrXml, '') : tcXml;
          const tcInnerMatch = tcBodyOnly.match(/^<w:tc(?=[\s>])[^>]*>([\s\S]*)<\/w:tc>$/);
          const tcInnerXml = tcInnerMatch ? tcInnerMatch[1] : tcBodyOnly;
          const tcPXmlList = unwrapCellParagraphBlocks(tcInnerXml);
          const tcParas =
            tcPXmlList.length > 0
              ? tcPXmlList.map((pXmlItem) =>
                  parseParagraphXmlToBuilder(
                    pXmlItem,
                    storyRelsMap,
                    entries,
                    collectedDrawings,
                    storyInlineQueue,
                    warningsCounter,
                    numCtx
                  )
                )
              : undefined;
          const cellTexts = Array.from(
            tcXml.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)
          ).map((m) => unescapeXml(m[1]));
          const firstRunMatch = tcXml.match(/<w:r[\s>][\s\S]*?<\/w:r>/);

          rowCells.push({
            text: cellTexts.join('\n'),
            style: firstRunMatch
              ? parseRunStyleFromXml(firstRunMatch[0], themeFonts)
              : undefined,
            colSpan,
            rowSpan: 1,
            backgroundRgb: shdMatch ? `#${shdMatch[1]}` : undefined,
            borders: parsedCellBorders,
            ...(hasExplicitCellBorders ? { explicitBorders: cellProps.borders } : {}),
            marginPt: resolvedCellMarginPt,
            ...(resolvedVAlign !== undefined ? { vAlign: resolvedVAlign } : {}),
            ...(tcWidthType ? { tcWidthType } : {}),
            ...(cellSize ? { cellSize } : {}),
            ...(yudaoTcWidthPct !== undefined ? { yudaoTcWidthPct } : {}),
            ...(tcParas ? { paragraphs: tcParas } : {}),
          });
          for (let k = 1; k < colSpan; k++) {
            rowCells.push({
              text: '',
              colSpan: 0,
              rowSpan: 1,
              marginPt: resolvedCellMarginPt,
            });
          }
        }

        gridCol += colSpan;
      }

      if (rowCells.length > 0) {
        rows.push(rowCells);
        rowMeta.push({
          ...(rowCantSplit !== undefined ? { cantSplit: rowCantSplit } : {}),
          ...(resolvedRowCellMarginPt ? { cellMarginPt: resolvedRowCellMarginPt } : {}),
          trHeight: rowTrHeight,
        });
      }
    });

    if (colWidthsPt.length === 0 && rows[0]?.length) {
      const derivedCols: number[] = [];
      let cCursor = 0;
      while (cCursor < rows[0].length) {
        const cell = rows[0][cCursor];
        const span = Math.max(1, cell.colSpan ?? 1);
        const wPt = cell.cellSize?.width?.v;
        if (typeof wPt === 'number' && wPt > 0) {
          const each = Math.max(1, Math.round((wPt / span) * 100) / 100);
          for (let k = 0; k < span; k++) derivedCols.push(each);
        } else {
          derivedCols.length = 0;
          break;
        }
        cCursor += span;
      }
      if (derivedCols.length > 0) {
        colWidthsPt = derivedCols;
      }
    }

    if (rows.length === 0) return null;
    return {
      kind: 'table',
      tableId,
      fromDocxImport: true,
      ...(rawTblStyleId ? { styleId: rawTblStyleId } : {}),
      columnWidthsPt: colWidthsPt.length > 0 ? colWidthsPt : undefined,
      repeatHeaderRow,
      headerRowCount,
      rows,
      rowMeta,
      ...(tableCellMarginPt ? { tableCellMarginPt } : {}),
      tableBorderDefaults,
      ...(tableSize ? { tableSize } : {}),
      ...(tableLayout !== undefined ? { tableLayout } : {}),
      ...(yudaoTblWidthType ? { yudaoTblWidthType } : {}),
      ...(yudaoTblWidthDxa !== undefined ? { yudaoTblWidthDxa } : {}),
      ...(yudaoTblWidthPct !== undefined ? { yudaoTblWidthPct } : {}),
    };
  };

  const parseStoryBlocksFromXml = (
    storyXml: string,
    storyRelsMap: Map<string, string>,
    storyInlineQueue: Array<{ blockId: string }>,
    allowTocDetection: boolean
  ): DocBuilderBlockInput[] => {
    const storyBlocks: DocBuilderBlockInput[] = [];
    let topLevelParaCounter = 0;

    const appendBlocksFromXml = (containerXml: string) => {
      const items = tokenizeBodyTopLevelBlocks(containerXml);
      for (const item of items) {
        if (item.tag === 'p') {
          storyBlocks.push(
            parseParagraphXmlToBuilder(
              item.xml,
              storyRelsMap,
              entries,
              collectedDrawings,
              storyInlineQueue,
              warningsCounter,
              numCtx
            )
          );
          topLevelParaCounter++;
        } else if (item.tag === 'sdt') {
          const isTocSdt =
            allowTocDetection &&
            (/<w:docPartGallery\s[^>]*w:val="Table of Contents"/i.test(item.xml) ||
              /\bTOC\s+\\o\b/.test(item.xml));
          const isTermIndexSdt =
            allowTocDetection &&
            (/<w:docPartGallery\s[^>]*w:val="Index"/i.test(item.xml) ||
              /\bINDEX\s+\\c\b/i.test(item.xml));
          const isToaSdt =
            allowTocDetection &&
            (/<w:docPartGallery\s[^>]*w:val="Table of Authorities"/i.test(item.xml) ||
              /\bTOA\b[\s\S]*?(?:\\h|\\c|\\p)\b/i.test(item.xml));
          const cStart = item.xml.match(/<w:sdtContent(?=[\s>])[^>]*>/);
          const cEnd = item.xml.lastIndexOf('</w:sdtContent>');
          const innerContent =
            cStart && cEnd > (cStart.index ?? 0)
              ? item.xml.slice((cStart.index ?? 0) + cStart[0].length, cEnd)
              : item.xml;
          if (isTocSdt) {
            const innerBlocks = tokenizeBodyTopLevelBlocks(innerContent);
            const instrMatch = item.xml.match(/TOC\s+\\o\s+(?:&quot;|")1-(\d+)(?:&quot;|")/);
            const maxLvl = instrMatch ? Math.max(1, Math.min(6, Number(instrMatch[1]))) : 3;
            const hidePg = /\s\\n\b/.test(item.xml);
            const startIdx = topLevelParaCounter;
            for (const ib of innerBlocks) {
              if (ib.tag !== 'p') continue;
              if (/<w:fldChar\b/.test(ib.xml) && !/<w:t(?=[\s>])/.test(ib.xml)) {
                continue;
              }
              storyBlocks.push(
                parseParagraphXmlToBuilder(
                  ib.xml,
                  storyRelsMap,
                  entries,
                  collectedDrawings,
                  storyInlineQueue,
                  warningsCounter,
                  numCtx
                )
              );
              topLevelParaCounter++;
            }
            if (topLevelParaCounter > startIdx) {
              detectedTocSpan = {
                startTopParaIdx: startIdx,
                endTopParaIdx: topLevelParaCounter - 1,
                maxLevel: maxLvl,
                showPageNumbers: !hidePg,
              };
            }
          } else if (isTermIndexSdt) {
            const innerBlocks = tokenizeBodyTopLevelBlocks(innerContent);
            const colMatch = item.xml.match(/INDEX[\s\S]*?\\c\s+(?:&quot;|")?(\d+)/i);
            const cols: 1 | 2 = colMatch && Number(colMatch[1]) === 2 ? 2 : 1;
            const hasGroupSwitch = /\\h\b/i.test(item.xml);
            const startIdx = topLevelParaCounter;
            for (const ib of innerBlocks) {
              if (ib.tag !== 'p') continue;
              if (/<w:fldChar\b/.test(ib.xml) && !/<w:t(?=[\s>])/.test(ib.xml)) {
                continue;
              }
              storyBlocks.push(
                parseParagraphXmlToBuilder(
                  ib.xml,
                  storyRelsMap,
                  entries,
                  collectedDrawings,
                  storyInlineQueue,
                  warningsCounter,
                  numCtx
                )
              );
              topLevelParaCounter++;
            }
            if (topLevelParaCounter > startIdx) {
              detectedTermIndexSpan = {
                startTopParaIdx: startIdx,
                endTopParaIdx: topLevelParaCounter - 1,
                columns: cols,
                groupByInitial: hasGroupSwitch,
                instrText: `INDEX \\c "${cols}"${hasGroupSwitch ? ' \\h "A"' : ''}`,
              };
            }
          } else if (isToaSdt) {
            const innerBlocks = tokenizeBodyTopLevelBlocks(innerContent);
            const rawToaInstrMatch = item.xml.match(/<w:instrText[^>]*>([\s\S]*?)<\/w:instrText>/i);
            const unescapedInstr = unescapeXml(rawToaInstrMatch?.[1] || 'TOA \\h \\c "0" \\p').trim();
            const parsedToa = parseToaFieldInstrText(unescapedInstr);
            const startIdx = topLevelParaCounter;
            for (const ib of innerBlocks) {
              if (ib.tag !== 'p') continue;
              if (/<w:fldChar\b/.test(ib.xml) && !/<w:t(?=[\s>])/.test(ib.xml)) {
                continue;
              }
              storyBlocks.push(
                parseParagraphXmlToBuilder(
                  ib.xml,
                  storyRelsMap,
                  entries,
                  collectedDrawings,
                  storyInlineQueue,
                  warningsCounter,
                  numCtx
                )
              );
              topLevelParaCounter++;
            }
            if (topLevelParaCounter > startIdx) {
              detectedToaSpan = {
                startTopParaIdx: startIdx,
                endTopParaIdx: topLevelParaCounter - 1,
                category: parsedToa.category,
                includePassim: parsedToa.includePassim,
                leader: parsedToa.leader,
                instrText: /^TOA\b/i.test(unescapedInstr)
                  ? unescapedInstr
                  : buildToaFieldInstrText({
                      category: parsedToa.category,
                      includePassim: parsedToa.includePassim,
                      leader: parsedToa.leader,
                    }),
              };
            }
          } else {
            appendBlocksFromXml(innerContent);
          }
        } else if (item.tag === 'tbl') {
          const builtTbl = parseTableXmlToBuilder(item.xml, storyRelsMap, storyInlineQueue);
          if (builtTbl) {
            storyBlocks.push(builtTbl);
          }
        }
      }
    };

    appendBlocksFromXml(storyXml);
    return storyBlocks;
  };

  const builderBlocks = parseStoryBlocksFromXml(bodyXml, relsMap, inlineBlocksQueue, true);

  // Page size & margins from `<w:sectPr>`
  const trailingSectMatch = bodyXml.match(
    /<w:sectPr(?=[\s>])(?![\s\S]*<w:sectPr)([\s\S]*?)<\/w:sectPr>/
  );
  const sectPrXml = trailingSectMatch ? trailingSectMatch[0] : xml;
  const pgSzTag = sectPrXml.match(/<w:pgSz\b([^>]*)\/?>/) ?? xml.match(/<w:pgSz\b([^>]*)\/?>/);
  const pgSzAttrs = pgSzTag?.[1] || '';
  const pgSzW = pgSzAttrs.match(/\bw:w="(\d+)"/)?.[1];
  const pgSzH = pgSzAttrs.match(/\bw:h="(\d+)"/)?.[1];
  const pageWidthPt = pgSzW ? dxaToPt(Number(pgSzW)) : 595.28;
  const pageHeightPt = pgSzH ? dxaToPt(Number(pgSzH)) : 841.89;

  const docData = buildStructuredDocData({
    id: docUnitId,
    title,
    blocks: builderBlocks.length > 0 ? builderBlocks : [{ segments: [''] }],
    pageWidthPt,
    pageHeightPt,
  });

  if (themeFonts && docData.documentStyle) {
    if (themeFonts.majorLatin || themeFonts.minorLatin) {
      docData.documentStyle.latinFontScheme = {
        ...(themeFonts.majorLatin ? { major: themeFonts.majorLatin } : {}),
        ...(themeFonts.minorLatin ? { minor: themeFonts.minorLatin } : {}),
      };
    }
    if (themeFonts.majorEastAsia || themeFonts.minorEastAsia) {
      docData.documentStyle.eastAsiaFontScheme = {
        major: { ...(themeFonts.majorEastAsia ? { fontFamily: themeFonts.majorEastAsia } : {}) },
        minor: { ...(themeFonts.minorEastAsia ? { fontFamily: themeFonts.minorEastAsia } : {}) },
      };
    }
  }

  if (stylesXmlText) {
    parseStylesXmlIntoDoc(stylesXmlText, themeFonts, docData);
  }

  for (const autoTblId of xmlTableAutoFitWindow) {
    if (docData.tableSource?.[autoTblId]) {
      (docData.tableSource[autoTblId] as any).yudaoAutoFitMode = 'window';
    }
  }

  const pgMarTag = sectPrXml.match(/<w:pgMar\b([^>]*)\/?>/) ?? xml.match(/<w:pgMar\b([^>]*)\/?>/);
  if (pgMarTag && docData.documentStyle) {
    const pmAttrs = pgMarTag[1] || '';
    const pmTop = pmAttrs.match(/\bw:top="(-?\d+)"/)?.[1];
    const pmRight = pmAttrs.match(/\bw:right="(-?\d+)"/)?.[1];
    const pmBottom = pmAttrs.match(/\bw:bottom="(-?\d+)"/)?.[1];
    const pmLeft = pmAttrs.match(/\bw:left="(-?\d+)"/)?.[1];
    const pmHeader = pmAttrs.match(/\bw:header="(-?\d+)"/)?.[1];
    const pmFooter = pmAttrs.match(/\bw:footer="(-?\d+)"/)?.[1];
    if (pmTop !== undefined) docData.documentStyle.marginTop = dxaToPt(Math.max(0, Number(pmTop)));
    if (pmRight !== undefined) {
      docData.documentStyle.marginRight = dxaToPt(Math.max(0, Number(pmRight)));
    }
    if (pmBottom !== undefined) {
      docData.documentStyle.marginBottom = dxaToPt(Math.max(0, Number(pmBottom)));
    }
    if (pmLeft !== undefined) docData.documentStyle.marginLeft = dxaToPt(Math.max(0, Number(pmLeft)));
    if (pmHeader !== undefined) {
      docData.documentStyle.marginHeader = dxaToPt(Math.max(0, Number(pmHeader)));
    }
    if (pmFooter !== undefined) {
      docData.documentStyle.marginFooter = dxaToPt(Math.max(0, Number(pmFooter)));
    }
  }

  if (docData.documentStyle) {
    (docData.documentStyle as any).documentFlavor = 1;
  }
  const docGridTag =
    sectPrXml.match(/<w:docGrid\b([^>]*)\/?>/) ?? xml.match(/<w:docGrid\b([^>]*)\/?>/);
  if (docGridTag && docData.documentStyle) {
    const dgAttrs = docGridTag[1] || '';
    const dgTypeRaw = dgAttrs.match(/\bw:type="([^"]+)"/)?.[1];
    const dgLinePitchRaw = dgAttrs.match(/\bw:linePitch="(-?\d+)"/)?.[1];
    const dgCharSpaceRaw = dgAttrs.match(/\bw:charSpace="(-?\d+)"/)?.[1];
    const savedGrid: { type?: string; linePitch?: number; charSpace?: number } = {};
    if (dgTypeRaw) {
      savedGrid.type = dgTypeRaw;
      const lowerDg = dgTypeRaw.toLowerCase();
      (docData.documentStyle as any).gridType =
        lowerDg === 'lines'
          ? GridType.LINES
          : lowerDg === 'linesandchars'
            ? GridType.LINES_AND_CHARS
            : lowerDg === 'snaptochars'
              ? GridType.SNAP_TO_CHARS
              : GridType.DEFAULT;
    }
    if (dgLinePitchRaw !== undefined) {
      savedGrid.linePitch = Number(dgLinePitchRaw);
      (docData.documentStyle as any).linePitch = dxaToPt(Math.max(0, Number(dgLinePitchRaw)));
    }
    if (dgCharSpaceRaw !== undefined) {
      savedGrid.charSpace = Number(dgCharSpaceRaw);
      (docData.documentStyle as any).charSpace = Number(dgCharSpaceRaw);
    }
    if (Object.keys(savedGrid).length > 0) {
      (docData.documentStyle as any).yudaoDocGrid = savedGrid;
    }
  }

  // Multi-column section (`<w:cols w:num="..." w:equalWidth="0" w:sep="1"><w:col w:w="..." w:space="..."/></w:cols>`)
  const colsTagMatch = xml.match(/<w:cols\b([^>]*)(?:\/>|>([\s\S]*?)<\/w:cols>)/);
  if (colsTagMatch && docData.body) {
    const attrs = colsTagMatch[1] || '';
    const innerCols = colsTagMatch[2] || '';
    const numAttr = attrs.match(/w:num="(\d+)"/);
    const colTags = Array.from(innerCols.matchAll(/<w:col\b([^>]*)\/?>/g));
    const numCols = numAttr ? Number(numAttr[1]) : colTags.length;
    if (numCols > 1) {
      const spaceAttr = attrs.match(/w:space="(\d+)"/);
      const firstChildSpace = colTags[0]?.[1]?.match(/w:space="(\d+)"/)?.[1];
      const gapPt = spaceAttr
        ? Math.max(6, Math.round(Number(spaceAttr[1]) / 20))
        : firstChildSpace
          ? Math.max(6, Math.round(Number(firstChildSpace) / 20))
          : 36;
      const isUnequal = /w:equalWidth="(?:0|false)"/.test(attrs) && colTags.length >= 2;
      const hasSep = /w:sep="(?:1|true)"/.test(attrs);

      let widthRatios: number[];
      if (isUnequal) {
        const rawW = colTags
          .slice(0, numCols)
          .map((m) => Math.max(200, Number((m[1] || '').match(/w:w="(\d+)"/)?.[1] ?? 1000)));
        const sumW = rawW.reduce((a, b) => a + b, 0) || numCols;
        widthRatios = rawW.map((w) => Math.round((w / sumW) * 10000) / 10000);
      } else {
        widthRatios = Array.from(
          { length: numCols },
          () => Math.round((1 / numCols) * 10000) / 10000
        );
      }

      docData.body.columnGroups = [
        {
          columnGroupId: `col_grp_${generateRandomId(6)}`,
          startIndex: 0,
          endIndex: Math.max(0, docData.body.dataStream.length - 1),
          columns: widthRatios.map((ratio, idx) => ({
            columnId: `col_${idx + 1}`,
            widthRatio: ratio,
          })),
          gap: { v: gapPt, u: NumberUnitType.POINT },
        },
      ];
      const totalAvailW = Math.max(144, pageWidthPt - 128 - gapPt * (numCols - 1));
      const colProps = widthRatios.map((ratio, idx) => ({
        width: Math.max(48, Math.round(totalAvailW * ratio)),
        paddingEnd: idx < numCols - 1 ? gapPt : 0,
      }));
      (docData.documentStyle as any).columnProperties = colProps;
      if (hasSep) {
        (docData.documentStyle as any).columnSeparatorType = 1;
      }
      if (docData.body.sectionBreaks?.length) {
        docData.body.sectionBreaks[docData.body.sectionBreaks.length - 1].columnProperties = colProps;
      }

      const curMetaCols = readDocTemplateMetadataFromSnapshot(docData);
      writeDocTemplateMetadataToSnapshot(docData, {
        ...curMetaCols,
        columnGroupConfig: {
          columnCount: Math.max(2, Math.min(5, numCols)) as 2 | 3 | 4 | 5,
          gapPt,
          widthRatios,
          equalWidth: !isUnequal,
          separatorLine: hasSep,
        },
      });
    }
  }

  // Attach inline image customBlocks & drawings (`blockType: 0`)
  if (inlineBlocksQueue.length > 0 && docData.body) {
    const stream = docData.body.dataStream;
    const customBlocks: NonNullable<IDocumentBody['customBlocks']> = [];
    let qIdx = 0;
    for (let i = 0; i < stream.length && qIdx < inlineBlocksQueue.length; i++) {
      if (stream[i] === DataStreamTreeTokenType.CUSTOM_BLOCK) {
        customBlocks.push({
          startIndex: i,
          blockId: inlineBlocksQueue[qIdx++].blockId,
          blockType: 0,
        });
      }
    }
    docData.body.customBlocks = customBlocks;
    docData.drawings = collectedDrawings;
    docData.drawingsOrder = Object.keys(collectedDrawings);
  }

  // Restore top-level TOC `<w:sdt>` `customRange` (`yudaoBlockKind: 'toc'`) when present
  let xmlTocConfig: any;
  if (detectedTocSpan && docData.body?.paragraphs?.length) {
    const tblRanges = docData.body.tables ?? [];
    const topParas = [...docData.body.paragraphs]
      .filter((p) => !tblRanges.some((tb) => p.startIndex >= tb.startIndex && p.startIndex < tb.endIndex))
      .sort((a, b) => a.startIndex - b.startIndex);
    const firstP = topParas[detectedTocSpan.startTopParaIdx];
    const prevP =
      detectedTocSpan.startTopParaIdx > 0
        ? topParas[detectedTocSpan.startTopParaIdx - 1]
        : undefined;
    const lastP = topParas[Math.min(detectedTocSpan.endTopParaIdx, topParas.length - 1)];
    if (firstP && lastP) {
      const tocStart = prevP ? prevP.startIndex + 1 : 0;
      const tocEnd = Math.max(tocStart, lastP.startIndex - 1);
      const firstLine = docData.body.dataStream
        .slice(tocStart, firstP.startIndex)
        .replace(/[\r\n\u0000-\u001F]/g, '')
        .trim();
      const tocId = `toc_${generateRandomId(6)}`;
      xmlTocConfig = {
        id: tocId,
        title: firstLine || '目录',
        maxLevel: detectedTocSpan.maxLevel,
        showPageNumbers: detectedTocSpan.showPageNumbers,
        rightAlignPageNumbers: true,
        startIndex: tocStart,
        endIndex: tocEnd,
      };
      if (!docData.body.customRanges) docData.body.customRanges = [];
      docData.body.customRanges.push({
        rangeId: tocId,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: tocStart,
        endIndex: tocEnd,
        properties: {
          yudaoBlockKind: 'toc',
          toc: xmlTocConfig,
        },
      });
      docData.body.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
    }
  }

  let xmlToaConfig: IDocTableOfAuthoritiesBlockConfig | undefined;
  if (detectedToaSpan && docData.body?.paragraphs?.length) {
    const tblRanges = docData.body.tables ?? [];
    const topParas = [...docData.body.paragraphs]
      .filter((p) => !tblRanges.some((tb) => p.startIndex >= tb.startIndex && p.startIndex < tb.endIndex))
      .sort((a, b) => a.startIndex - b.startIndex);
    const firstP = topParas[detectedToaSpan.startTopParaIdx];
    const prevP =
      detectedToaSpan.startTopParaIdx > 0
        ? topParas[detectedToaSpan.startTopParaIdx - 1]
        : undefined;
    const lastP = topParas[Math.min(detectedToaSpan.endTopParaIdx, topParas.length - 1)];
    if (firstP && lastP) {
      const toaStart = prevP ? prevP.startIndex + 1 : 0;
      const toaEnd = Math.max(toaStart, lastP.startIndex - 1);
      const rawBlockText = docData.body.dataStream.slice(toaStart, toaEnd + 1);
      const lines = rawBlockText
        .split(DataStreamTreeTokenType.PARAGRAPH)
        .map((ln) => ln.replace(/[\r\n\u0000-\u001F]/g, ''));
      const toaId = `toa_${generateRandomId(6)}`;
      const title = (lines[0] || '').trim() || '引证目录';
      xmlToaConfig = {
        id: toaId,
        category: detectedToaSpan.category,
        includePassim: detectedToaSpan.includePassim,
        leader: detectedToaSpan.leader,
        title,
        instrText: detectedToaSpan.instrText,
        startIndex: toaStart,
        endIndex: toaEnd,
      };
      if (!docData.body.customRanges) docData.body.customRanges = [];
      docData.body.customRanges.push({
        rangeId: toaId,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: toaStart,
        endIndex: toaEnd,
        properties: {
          fieldType: 'TOA',
          instruction: detectedToaSpan.instrText,
          fieldInstr: detectedToaSpan.instrText,
          yudaoBlockKind: 'tableOfAuthorities',
          title,
          toaConfig: xmlToaConfig,
        },
      });
      docData.body.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
    }
  }

  let xmlTermIndexConfig: IDocTermIndexBlock | undefined;
  if (detectedTermIndexSpan && docData.body?.paragraphs?.length) {
    const tblRanges = docData.body.tables ?? [];
    const topParas = [...docData.body.paragraphs]
      .filter((p) => !tblRanges.some((tb) => p.startIndex >= tb.startIndex && p.startIndex < tb.endIndex))
      .sort((a, b) => a.startIndex - b.startIndex);
    const firstP = topParas[detectedTermIndexSpan.startTopParaIdx];
    const prevP =
      detectedTermIndexSpan.startTopParaIdx > 0
        ? topParas[detectedTermIndexSpan.startTopParaIdx - 1]
        : undefined;
    const lastP = topParas[Math.min(detectedTermIndexSpan.endTopParaIdx, topParas.length - 1)];
    if (firstP && lastP) {
      const idxStart = prevP ? prevP.startIndex + 1 : 0;
      const idxEnd = Math.max(idxStart, lastP.startIndex - 1);
      const rawBlockText = docData.body.dataStream.slice(idxStart, idxEnd + 1);
      const lines = rawBlockText
        .split(DataStreamTreeTokenType.PARAGRAPH)
        .map((ln) => ln.replace(/[\r\n\u0000-\u001F]/g, ''));
      const idxId = `idx_${generateRandomId(6)}`;
      xmlTermIndexConfig = {
        id: idxId,
        title: (lines[0] || '').trim() || '术语索引',
        columns: detectedTermIndexSpan.columns,
        groupByInitial: detectedTermIndexSpan.groupByInitial,
        instrText: detectedTermIndexSpan.instrText,
        lines,
        startIndex: idxStart,
        endIndex: idxEnd,
      };
      if (!docData.body.customRanges) docData.body.customRanges = [];
      docData.body.customRanges.push({
        rangeId: idxId,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: idxStart,
        endIndex: idxEnd,
        properties: {
          yudaoBlockKind: 'termIndex',
          fieldInstr: detectedTermIndexSpan.instrText,
          termIndex: xmlTermIndexConfig,
        },
      });
      docData.body.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
    }
  }

  // Parse Footnotes (`word/footnotes.xml`) & Endnotes (`word/endnotes.xml`)
  const parsedNotes: Record<string, IDocumentNote> = {};
  const parseNotePartXml = (partName: string, tagName: 'footnote' | 'endnote') => {
    const partBytes = entries.get(partName);
    if (!partBytes) return;
    const partXml = decoder.decode(partBytes);
    const noteRe = new RegExp(`<w:${tagName}\\b([^>]*)>([\\s\\S]*?)<\\/w:${tagName}>`, 'g');
    let nm: RegExpExecArray | null;
    while ((nm = noteRe.exec(partXml)) !== null) {
      const attrs = nm[1] || '';
      const inner = nm[2] || '';
      const typeAttr = attrs.match(/w:type="([^"]+)"/)?.[1];
      if (typeAttr && ['separator', 'continuationSeparator', 'continuationNotice'].includes(typeAttr)) {
        continue;
      }
      const wId = attrs.match(/w:id="([^"]+)"/)?.[1];
      if (!wId || Number(wId) <= 0) continue;
      const pBlocks = tokenizeBodyTopLevelBlocks(inner).filter((b) => b.tag === 'p');
      const paras: IDocBuilderParagraphInput[] =
        pBlocks.length > 0
          ? pBlocks.map((pb) => {
              const runs = Array.from(pb.xml.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
                unescapeXml(m[1])
              );
              return { segments: [runs.join('')] };
            })
          : [
              {
                segments: [
                  Array.from(inner.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g))
                    .map((m) => unescapeXml(m[1]))
                    .join(''),
                ],
              },
            ];
      const builtNoteDoc = buildStructuredDocData({
        title: `${tagName}_${wId}`,
        paragraphs: paras,
      });
      if (builtNoteDoc.body) {
        const noteKey = `${tagName}_${wId}`;
        parsedNotes[noteKey] = {
          noteId: noteKey,
          type: tagName,
          body: builtNoteDoc.body,
        };
      }
    }
  };
  parseNotePartXml('word/footnotes.xml', 'footnote');
  parseNotePartXml('word/endnotes.xml', 'endnote');
  if (Object.keys(parsedNotes).length > 0) {
    docData.notes = parsedNotes;
  }

  // Parse Multi-Header & Multi-Footer parts (`default`, `first`, `even` + `titlePg` + `settings.xml`)
  const parseHfBodyFromZip = (
    rId: string,
    fallbackZipName: string
  ): { body: IDocumentBody; tableSource?: Record<string, ITable> } | null => {
    const target = relsMap.get(rId);
    const key = target
      ? target.startsWith('word/')
        ? target
        : `word/${target.replace(/^\.\//, '')}`
      : fallbackZipName;
    const hfBytes = entries.get(key);
    if (!hfBytes) return null;
    const hfXml = decoder.decode(hfBytes);
    const hfInnerMatch = hfXml.match(/<w:(?:hdr|ftr)[\s>]([\s\S]*?)<\/w:(?:hdr|ftr)>/);
    const hfBodyXml = hfInnerMatch ? hfInnerMatch[1] : hfXml;
    const hfFileName = key.split('/').pop() || 'header1.xml';
    const hfRelsBytes = entries.get(`word/_rels/${hfFileName}.rels`);
    const hfRelsMap = new Map<string, string>(relsMap);
    if (hfRelsBytes) {
      const hfRelsXml = decoder.decode(hfRelsBytes);
      for (const rm of hfRelsXml.matchAll(/<Relationship\s[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g)) {
        hfRelsMap.set(rm[1], rm[2]);
      }
    }
    const hfQueue: Array<{ blockId: string }> = [];
    const hfBlocks = parseStoryBlocksFromXml(hfBodyXml, hfRelsMap, hfQueue, false);
    const hfDoc = buildStructuredDocData({
      id: docUnitId,
      title: key,
      blocks:
        hfBlocks.length > 0
          ? hfBlocks
          : [
              {
                segments: [
                  Array.from(hfBodyXml.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g))
                    .map((m) => unescapeXml(m[1]))
                    .join(''),
                ],
              },
            ],
      pageWidthPt,
      pageHeightPt,
    });
    if (hfDoc.tableSource && Object.keys(hfDoc.tableSource).length > 0) {
      for (const autoTblId of xmlTableAutoFitWindow) {
        if (hfDoc.tableSource[autoTblId]) {
          (hfDoc.tableSource[autoTblId] as any).yudaoAutoFitMode = 'window';
        }
      }
      docData.tableSource = {
        ...(docData.tableSource ?? {}),
        ...hfDoc.tableSource,
      };
    }
    if (hfDoc.body && hfQueue.length > 0) {
      const hfStream = hfDoc.body.dataStream;
      const hfCustomBlocks: NonNullable<IDocumentBody['customBlocks']> = [];
      let hq = 0;
      for (let i = 0; i < hfStream.length && hq < hfQueue.length; i++) {
        if (hfStream[i] === DataStreamTreeTokenType.CUSTOM_BLOCK) {
          const blkId = hfQueue[hq++].blockId;
          hfCustomBlocks.push({
            startIndex: i,
            blockId: blkId,
            blockType: 0,
          });
          const drw = collectedDrawings[blkId];
          if (drw) {
            drw.isMultiTransform = BooleanNumber.TRUE;
            drw.transforms =
              Array.isArray(drw.transforms) && drw.transforms.length > 0
                ? drw.transforms
                : drw.transform
                  ? [Tools.deepClone(drw.transform)]
                  : [];
          }
        }
      }
      hfDoc.body.customBlocks = hfCustomBlocks;
      docData.drawings = collectedDrawings;
      docData.drawingsOrder = Object.keys(collectedDrawings);
    }
    if (!hfDoc.body) return null;
    return {
      body: hfDoc.body,
      ...(hfDoc.tableSource && Object.keys(hfDoc.tableSource).length > 0
        ? { tableSource: hfDoc.tableSource }
        : {}),
    };
  };

  const parsedHeaders: NonNullable<IDocumentData['headers']> = {};
  for (const hm of xml.matchAll(/<w:headerReference\b([^>]*)\/?>/g)) {
    const attrs = hm[1] || '';
    const rId = attrs.match(/r:id="([^"]+)"/)?.[1];
    if (!rId) continue;
    if (relsMap.get(rId)?.endsWith('header_wm.xml')) continue;
    const rawType = (attrs.match(/w:type="([^"]+)"/)?.[1] || 'default').toLowerCase();
    const headerRes = parseHfBodyFromZip(rId, 'word/header1.xml');
    if (!headerRes) continue;
    if (rawType === 'first') {
      parsedHeaders.firstPageHeader = {
        headerId: 'firstPageHeader',
        body: headerRes.body,
        ...(headerRes.tableSource ? ({ tableSource: headerRes.tableSource } as any) : {}),
      };
      docData.documentStyle.firstPageHeaderId = 'firstPageHeader';
    } else if (rawType === 'even') {
      parsedHeaders.evenPageHeader = {
        headerId: 'evenPageHeader',
        body: headerRes.body,
        ...(headerRes.tableSource ? ({ tableSource: headerRes.tableSource } as any) : {}),
      };
      docData.documentStyle.evenPageHeaderId = 'evenPageHeader';
    } else {
      parsedHeaders.defaultHeader = {
        headerId: 'defaultHeader',
        body: headerRes.body,
        ...(headerRes.tableSource ? ({ tableSource: headerRes.tableSource } as any) : {}),
      };
      docData.documentStyle.defaultHeaderId = 'defaultHeader';
    }
  }
  if (Object.keys(parsedHeaders).length > 0) {
    docData.headers = parsedHeaders;
  }

  const parsedFooters: NonNullable<IDocumentData['footers']> = {};
  for (const fm of xml.matchAll(/<w:footerReference\b([^>]*)\/?>/g)) {
    const attrs = fm[1] || '';
    const rId = attrs.match(/r:id="([^"]+)"/)?.[1];
    if (!rId) continue;
    const rawType = (attrs.match(/w:type="([^"]+)"/)?.[1] || 'default').toLowerCase();
    const footerRes = parseHfBodyFromZip(rId, 'word/footer1.xml');
    if (!footerRes) continue;
    if (rawType === 'first') {
      parsedFooters.firstPageFooter = {
        footerId: 'firstPageFooter',
        body: footerRes.body,
        ...(footerRes.tableSource ? ({ tableSource: footerRes.tableSource } as any) : {}),
      };
      docData.documentStyle.firstPageFooterId = 'firstPageFooter';
    } else if (rawType === 'even') {
      parsedFooters.evenPageFooter = {
        footerId: 'evenPageFooter',
        body: footerRes.body,
        ...(footerRes.tableSource ? ({ tableSource: footerRes.tableSource } as any) : {}),
      };
      docData.documentStyle.evenPageFooterId = 'evenPageFooter';
    } else {
      parsedFooters.defaultFooter = {
        footerId: 'defaultFooter',
        body: footerRes.body,
        ...(footerRes.tableSource ? ({ tableSource: footerRes.tableSource } as any) : {}),
      };
      docData.documentStyle.defaultFooterId = 'defaultFooter';
    }
  }
  if (Object.keys(parsedFooters).length > 0) {
    docData.footers = parsedFooters;
  }

  const titlePgTag =
    sectPrXml.match(/<w:titlePg\b([^>]*)\/?>/) ?? xml.match(/<w:titlePg\b([^>]*)\/?>/);
  const hasActiveTitlePg = Boolean(
    titlePgTag && !/\bw:val="(?:0|false|off)"/i.test(titlePgTag[1] || '')
  );
  if (hasActiveTitlePg) {
    docData.documentStyle.useFirstPageHeaderFooter = BooleanNumber.TRUE;
  } else if (
    titlePgTag ||
    docData.documentStyle.firstPageHeaderId ||
    docData.documentStyle.firstPageFooterId
  ) {
    docData.documentStyle.useFirstPageHeaderFooter = BooleanNumber.FALSE;
  }

  const settingsBytes = entries.get('word/settings.xml');
  const settingsXml = settingsBytes ? decoder.decode(settingsBytes) : '';
  const evenOddTag =
    settingsXml.match(/<w:evenAndOddHeaders\b([^>]*)\/?>/) ??
    xml.match(/<w:evenAndOddHeaders\b([^>]*)\/?>/);
  const hasActiveEvenOdd = Boolean(
    evenOddTag && !/\bw:val="(?:0|false|off)"/i.test(evenOddTag[1] || '')
  );
  if (
    hasActiveEvenOdd ||
    (!evenOddTag &&
      (docData.documentStyle.evenPageHeaderId || docData.documentStyle.evenPageFooterId))
  ) {
    docData.documentStyle.evenAndOddHeaders = BooleanNumber.TRUE;
  }

  if (docData.body?.sectionBreaks?.length && docData.documentStyle) {
    const ds = docData.documentStyle;
    for (const sb of docData.body.sectionBreaks) {
      if (ds.useFirstPageHeaderFooter !== undefined) {
        sb.useFirstPageHeaderFooter = ds.useFirstPageHeaderFooter;
      }
      if (ds.evenAndOddHeaders !== undefined) {
        sb.evenAndOddHeaders = ds.evenAndOddHeaders;
      }
      if (ds.defaultHeaderId !== undefined) sb.defaultHeaderId = ds.defaultHeaderId;
      if (ds.defaultFooterId !== undefined) sb.defaultFooterId = ds.defaultFooterId;
      if (ds.firstPageHeaderId !== undefined) sb.firstPageHeaderId = ds.firstPageHeaderId;
      if (ds.firstPageFooterId !== undefined) sb.firstPageFooterId = ds.firstPageFooterId;
      if (ds.evenPageHeaderId !== undefined) sb.evenPageHeaderId = ds.evenPageHeaderId;
      if (ds.evenPageFooterId !== undefined) sb.evenPageFooterId = ds.evenPageFooterId;
      if (ds.marginTop !== undefined) sb.marginTop = ds.marginTop;
      if (ds.marginBottom !== undefined) sb.marginBottom = ds.marginBottom;
      if (ds.marginLeft !== undefined) sb.marginLeft = ds.marginLeft;
      if (ds.marginRight !== undefined) sb.marginRight = ds.marginRight;
      if (ds.marginHeader !== undefined) sb.marginHeader = ds.marginHeader;
      if (ds.marginFooter !== undefined) sb.marginFooter = ds.marginFooter;
      if ((ds as any).gridType !== undefined) sb.gridType = (ds as any).gridType;
      if ((ds as any).linePitch !== undefined) sb.linePitch = (ds as any).linePitch;
      if ((ds as any).charSpace !== undefined) sb.charSpace = (ds as any).charSpace;
    }
  }

  // Parse `<w:pgBorders>`, `<w:lnNumType/>`, `<w:pgMar w:gutter="..."/>`, `<w:autoHyphenation/>`, `<w:gutterAtTop/>` from OOXML
  const parsedPrintCfg: IDocPrintConfig = {};
  const headerWmBytes = entries.get('word/header_wm.xml');
  if (headerWmBytes) {
    const headerWmXml = decoder.decode(headerWmBytes);
    if (/\bbehindDoc="(?:0|false)"/.test(headerWmXml)) {
      parsedPrintCfg.watermarkLayer = 'front';
    } else if (/\bbehindDoc="(?:1|true)"/.test(headerWmXml)) {
      parsedPrintCfg.watermarkLayer = 'behind';
    }
  }
  const gutterAttrMatch = xml.match(/<w:pgMar\b[^>]*w:gutter="(\d+)"/);
  if (gutterAttrMatch && Number(gutterAttrMatch[1]) > 0) {
    parsedPrintCfg.gutterPt = Math.round((Number(gutterAttrMatch[1]) / 20) * 100) / 100;
    parsedPrintCfg.gutterPosition = /<w:gutterAtTop(?:\s|\/|>)/.test(settingsXml) ? 'top' : 'left';
  }
  if (/<w:autoHyphenation(?:\s|\/|>)/.test(settingsXml) && !/<w:autoHyphenation\s[^>]*w:val="(?:0|false)"/.test(settingsXml)) {
    parsedPrintCfg.autoHyphenation = true;
  }
  let parsedLineNumbering: IDocLineNumberingConfig | undefined;
  const lnNumMatch =
    sectPrXml.match(/<w:lnNumType\b([^>]*)\/?>/) ?? xml.match(/<w:lnNumType\b([^>]*)\/?>/);
  if (lnNumMatch) {
    const lnAttrs = lnNumMatch[1] || '';
    parsedPrintCfg.showLineNumbers = true;
    const cBy = Math.max(1, Number(lnAttrs.match(/w:countBy="(\d+)"/)?.[1] ?? 1));
    const lSt = Math.max(1, Number(lnAttrs.match(/w:start="(\d+)"/)?.[1] ?? 1));
    const lRst = lnAttrs.match(/w:restart="([^"]+)"/)?.[1];
    const lDist = lnAttrs.match(/w:distance="(\d+)"/)?.[1];
    const restartVal =
      lRst === 'newPage' || lRst === 'newSection' || lRst === 'continuous'
        ? lRst
        : 'newPage';
    parsedPrintCfg.lineNumberCountBy = cBy;
    parsedPrintCfg.lineNumberStart = lSt;
    parsedPrintCfg.lineNumberRestart = restartVal;
    parsedLineNumbering = {
      enabled: true,
      countBy: cBy,
      start: lSt,
      restart: restartVal,
      distanceDxa: lDist !== undefined ? Math.max(0, Number(lDist)) : 360,
    };
  }
  let parsedPageBorderAndGutter: IDocPageBorderAndGutterConfig | undefined;
  const pgBordersMatch = xml.match(/<w:pgBorders\b([^>]*)>([\s\S]*?)<\/w:pgBorders>/);
  if (pgBordersMatch) {
    const pgBordersAttrs = pgBordersMatch[1] || '';
    const pgBordersInner = pgBordersMatch[2] || '';
    const displayAttrVal = (pgBordersAttrs.match(/w:display="([^"]+)"/)?.[1] || '').toLowerCase();
    const borderScope: 'allPages' | 'firstPageOnly' =
      displayAttrVal === 'firstpage' ? 'firstPageOnly' : 'allPages';
    const topEdge =
      pgBordersInner.match(/<w:top\b([^>]*)\/?>/) ??
      pgBordersInner.match(/<w:left\b([^>]*)\/?>/) ??
      pgBordersInner.match(/<w:bottom\b([^>]*)\/?>/) ??
      pgBordersInner.match(/<w:right\b([^>]*)\/?>/);
    if (topEdge) {
      const bAttrs = topEdge[1] || '';
      const rawVal = (bAttrs.match(/w:val="([^"]+)"/)?.[1] || 'single').toLowerCase();
      if (rawVal !== 'none' && rawVal !== 'nil') {
        const sz = Number(bAttrs.match(/w:sz="(\d+)"/)?.[1] ?? 8);
        const sp = Number(bAttrs.match(/w:space="(\d+)"/)?.[1] ?? 24);
        const col = (bAttrs.match(/w:color="([0-9a-fA-F]{6})"/)?.[1] || '2C53F1').toUpperCase();
        const borderStyle: 'single' | 'double' | 'dashed' =
          rawVal === 'double'
            ? 'double'
            : rawVal.includes('dash') || rawVal === 'dotted'
              ? 'dashed'
              : 'single';
        const widthPt = Math.max(0.5, Math.round((sz / 8) * 100) / 100);
        parsedPrintCfg.pageBorder = {
          color: `#${col}`,
          widthPt,
          marginPt: sp,
          style: borderStyle,
          scope: borderScope,
        };
        parsedPageBorderAndGutter = {
          borderStyle,
          borderColor: `#${col}`,
          borderWidthPt: widthPt,
          borderMarginPt: sp,
          scope: borderScope,
          gutterPt: parsedPrintCfg.gutterPt ?? 0,
          gutterPosition: parsedPrintCfg.gutterPosition ?? 'left',
        };
      }
    }
  }
  if (!parsedPageBorderAndGutter && parsedPrintCfg.gutterPt !== undefined) {
    parsedPageBorderAndGutter = {
      borderStyle: 'none',
      borderColor: '#2C53F1',
      borderWidthPt: 1,
      scope: 'allPages',
      gutterPt: parsedPrintCfg.gutterPt,
      gutterPosition: parsedPrintCfg.gutterPosition ?? 'left',
    };
  }

  // Parse `<w:footnotePr>` / `<w:endnotePr>` from `word/settings.xml`
  const parseOoxmlNotePr = (tagName: 'footnotePr' | 'endnotePr'): IDocNoteSettings | undefined => {
    const block = settingsXml.match(new RegExp(`<w:${tagName}[\\s>][\\s\\S]*?<\\/w:${tagName}>`))?.[0];
    if (!block) return undefined;
    const fmtRaw = block.match(/<w:numFmt\s[^>]*w:val="([^"]+)"/)?.[1] || 'decimal';
    const startVal = Number(block.match(/<w:numStart\s[^>]*w:val="(\d+)"/)?.[1] ?? 1);
    const rstRaw = block.match(/<w:numRestart\s[^>]*w:val="([^"]+)"/)?.[1] || 'continuous';
    const numberFormat: DocNoteNumberFormat =
      fmtRaw === 'lowerRoman' || fmtRaw === 'upperRoman'
        ? 'lowerRoman'
        : fmtRaw === 'chicago' || fmtRaw.includes('circle')
          ? 'circled'
          : 'decimal';
    const restartRule: DocNoteRestartRule =
      rstRaw === 'eachPage' || rstRaw === 'eachSect' || rstRaw === 'eachSection'
        ? rstRaw === 'eachSect'
          ? 'eachSection'
          : (rstRaw as DocNoteRestartRule)
        : 'continuous';
    return { numberFormat, startAt: Math.max(1, startVal), restartRule };
  };
  const xmlFnSettings = parseOoxmlNotePr('footnotePr');
  const xmlEnSettings = parseOoxmlNotePr('endnotePr');
  const xmlNoteSettings =
    xmlFnSettings || xmlEnSettings
      ? {
          ...(xmlFnSettings ? { footnote: xmlFnSettings } : {}),
          ...(xmlEnSettings ? { endnote: xmlEnSettings } : {}),
        }
      : undefined;

  // Parse `docProps/app.xml` (`<Company>`) & `docProps/custom.xml` (`customProperties`)
  let xmlCompany: string | undefined;
  const appBytes = entries.get('docProps/app.xml');
  if (appBytes) {
    const appXml = decoder.decode(appBytes);
    const compMatch = appXml.match(/<Company>([\s\S]*?)<\/Company>/);
    if (compMatch && compMatch[1].trim()) {
      xmlCompany = unescapeXml(compMatch[1].trim());
    }
  }
  const xmlCustomProperties: Record<string, string | number | boolean> = {};
  const customBytes = entries.get('docProps/custom.xml');
  if (customBytes) {
    const customXml = decoder.decode(customBytes);
    for (const pm of customXml.matchAll(/<property\b([^>]*)>([\s\S]*?)<\/property>/g)) {
      const pName = unescapeXml(pm[1].match(/\bname="([^"]+)"/)?.[1] || '');
      if (!pName) continue;
      const pInner = pm[2] || '';
      const boolM = pInner.match(/<vt:bool>([\s\S]*?)<\/vt:bool>/);
      const numM = pInner.match(/<vt:(?:i4|i8|int|r4|r8|decimal)>([\s\S]*?)<\/vt:(?:i4|i8|int|r4|r8|decimal)>/);
      const strM = pInner.match(/<vt:(?:lpwstr|lpstr|bstr)>([\s\S]*?)<\/vt:(?:lpwstr|lpstr|bstr)>/);
      if (boolM) {
        xmlCustomProperties[pName] = boolM[1].trim() === 'true' || boolM[1].trim() === '1';
      } else if (numM) {
        const n = Number(numM[1].trim());
        xmlCustomProperties[pName] = Number.isFinite(n) ? n : numM[1].trim();
      } else if (strM) {
        xmlCustomProperties[pName] = unescapeXml(strM[1]);
      }
    }
  }

  // Parse Word Bibliography `<b:Sources>` CustomXML (`customXml/itemBibliography.xml` or `customXml/*.xml`)
  let xmlBibliographySources: IDocCitationSource[] = [];
  let xmlBibliographyStyle: CitationStyle | undefined;
  for (const [entryName, entryBytes] of entries.entries()) {
    if (!entryName.toLowerCase().startsWith('customxml/') || !entryName.toLowerCase().endsWith('.xml')) {
      continue;
    }
    const candidateXml = decoder.decode(entryBytes);
    if (!/<(?:b:)?Sources\b/.test(candidateXml)) continue;
    const parsedBib = parseOoxmlBibliographySourcesXml(candidateXml);
    if (parsedBib && parsedBib.sources.length > 0) {
      xmlBibliographySources = parsedBib.sources;
      xmlBibliographyStyle = parsedBib.style;
      break;
    }
  }

  // Convert `XE "..."` fields into `indexEntry` customRanges, `TA ...` fields into `taEntry` customRanges, & prose `=...` fields into `inlineFormula` customRanges
  let xmlParsedIndexEntries: IDocIndexEntry[] = [];
  let xmlParsedAuthorityCitations: IDocAuthorityCitation[] = [];
  const xmlParsedInlineFormulas: Record<string, IDocInlineFormula> = {};
  if (docData.body?.customRanges?.length) {
    const tblSpans = docData.body.tables ?? [];
    const bodyStream = docData.body.dataStream || '';
    for (const cr of docData.body.customRanges) {
      const props = (cr.properties ?? {}) as Record<string, any>;
      const instr = extractDocFieldInstruction(cr)?.trim() ?? '';
      if (/^XE\b/i.test(instr)) {
        const parsedXe = parseXeFieldInstrText(instr);
        if (parsedXe) {
          cr.properties = {
            ...props,
            yudaoBlockKind: 'indexEntry',
            fieldInstr: instr,
            indexEntry: {
              id: cr.rangeId,
              ...parsedXe,
              instrText: instr,
              pageNumber: 1,
              startIndex: cr.startIndex,
              endIndex: cr.endIndex,
            },
          };
        }
      } else if (/^TA\b/i.test(instr)) {
        const parsedTa = parseTaFieldInstrText(instr);
        if (parsedTa && (parsedTa.shortCitation || parsedTa.longCitation)) {
          const shortCit = parsedTa.shortCitation || parsedTa.longCitation!;
          const longCit = parsedTa.longCitation || shortCit;
          const cat = parsedTa.category ?? 'cases';
          const entry: IDocAuthorityCitation = {
            id: cr.rangeId,
            shortCitation: shortCit,
            longCitation: longCit,
            category: cat,
            ...(parsedTa.passim ? { passim: true } : {}),
            offset: cr.startIndex,
            instrText: instr,
            pageNumber: 1,
            startIndex: cr.startIndex,
            endIndex: cr.endIndex,
          };
          cr.properties = {
            ...props,
            yudaoBlockKind: 'taEntry',
            fieldType: 'TA',
            fieldInstr: instr,
            instruction: instr,
            shortCitation: shortCit,
            longCitation: longCit,
            category: cat,
            ...(parsedTa.passim ? { passim: true } : {}),
            authorityCitation: entry,
          };
        }
      } else if (
        instr.startsWith('=') &&
        props.yudaoBlockKind !== 'tableFormulaField' &&
        !tblSpans.some((tb) => cr.startIndex >= tb.startIndex && cr.endIndex < tb.endIndex)
      ) {
        const valStr = bodyStream
          .slice(cr.startIndex, cr.endIndex + 1)
          .replace(/[\r\n\u0000-\u001F]/g, '');
        const fmlEntry: IDocInlineFormula = {
          id: cr.rangeId,
          formula: instr,
          value: valStr,
          startIndex: cr.startIndex,
          endIndex: cr.endIndex,
        };
        cr.properties = {
          yudaoBlockKind: 'inlineFormula',
          spec: fmlEntry,
        };
        xmlParsedInlineFormulas[cr.rangeId] = fmlEntry;
      }
    }
    xmlParsedIndexEntries = listDocIndexEntries(docData);
    xmlParsedAuthorityCitations = listDocAuthorityCitations(docData);
  }

  // Collect XML-parsed OOXML charts (`word/charts/chart*.xml`), SmartArt SVGs, imageTransforms & paragraph-level metadata
  const xmlParsedCharts: Record<string, IDocEmbeddedChart & { id: string }> = {};
  const xmlParsedSmartArts: Record<string, IDocSmartArtSpec & { id: string }> = {};
  const xmlImageTransforms: Record<string, IDocImageTransformSpec> = {};
  for (const [drwId, drwObj] of Object.entries(collectedDrawings)) {
    if (drwObj?.yudaoTransform) {
      xmlImageTransforms[drwId] = drwObj.yudaoTransform;
    }
    if (drwObj?.yudaoParsedChart) {
      xmlParsedCharts[drwId] = drwObj.yudaoParsedChart as IDocEmbeddedChart & { id: string };
      delete drwObj.yudaoParsedChart;
    }
    if (drwObj?.yudaoParsedSmartArt) {
      xmlParsedSmartArts[drwId] = drwObj.yudaoParsedSmartArt as IDocSmartArtSpec & { id: string };
      delete drwObj.yudaoParsedSmartArt;
    }
  }
  if (
    (Object.keys(xmlParsedCharts).length > 0 || Object.keys(xmlParsedSmartArts).length > 0) &&
    docData.body?.customBlocks
  ) {
    for (const blk of docData.body.customBlocks) {
      const ch = xmlParsedCharts[blk.blockId];
      if (ch) {
        attachDrawingMetaRangeOnBody(docData.body, blk.blockId, blk.startIndex, 'docChart', ch);
      }
      const sa = xmlParsedSmartArts[blk.blockId];
      if (sa) {
        attachSmartArtMetaRangeOnBody(docData.body, blk.blockId, blk.startIndex, sa);
      }
    }
  }

  // Reconstruct `caption` customRanges and `crossRef` properties from OOXML `SEQ` / `REF` fields & `_RefCap_` bookmarks
  let xmlParsedCaptions: IDocCaptionEntry[] = [];
  let xmlParsedCrossRefs: IDocCrossReference[] = [];
  if (docData.body?.paragraphs?.length && docData.body.customRanges?.length) {
    const bodyStream = docData.body.dataStream || '';
    const sortedBodyParas = [...docData.body.paragraphs].sort(
      (a, b) => a.startIndex - b.startIndex
    );
    let paraStart = 0;
    for (const p of sortedBodyParas) {
      const paraEndExcl = p.startIndex;
      const paraEndIncl = Math.max(paraStart, paraEndExcl - 1);
      const existingCap = docData.body.customRanges.find(
        (r) =>
          (r.properties as any)?.yudaoBlockKind === 'caption' &&
          r.startIndex >= paraStart &&
          r.startIndex <= paraEndExcl
      );
      if (!existingCap) {
        const seqRange = docData.body.customRanges.find(
          (r) =>
            (r.properties as any)?.yudaoBlockKind === 'docField' &&
            String((r.properties as any)?.field?.fieldType || '').toUpperCase() === 'SEQ' &&
            r.startIndex >= paraStart &&
            r.endIndex < paraEndExcl
        );
        if (seqRange) {
          const seqArgs = String((seqRange.properties as any)?.field?.instructionArgs || '')
            .trim()
            .split(/\s+/);
          const seqToken = (seqArgs[0] || '').replace(/^["']|["']$/g, '');
          const seqUpper = seqToken.toUpperCase();
          const bmInPara = docData.body.customRanges.find(
            (r) =>
              r.rangeType === CustomRangeType.BOOKMARK &&
              r.startIndex >= paraStart &&
              r.startIndex <= paraEndExcl &&
              String((r.properties as any)?.bookmarkName || (r.properties as any)?.name || '').startsWith('_Ref')
          );
          const isKnownCapSeq =
            seqUpper === 'FIGURE' ||
            seqUpper === 'TABLE' ||
            seqUpper === 'EQUATION' ||
            seqToken === '图' ||
            seqToken === '表' ||
            seqToken === '公式' ||
            Boolean(bmInPara);
          if (isKnownCapSeq) {
            const bmName = String(
              (bmInPara?.properties as any)?.bookmarkName || (bmInPara?.properties as any)?.name || ''
            );
            const rawToken = bmName.startsWith('_RefCap_')
              ? bmName.slice('_RefCap_'.length)
              : bmName.startsWith('_Ref_')
                ? bmName.slice('_Ref_'.length)
                : '';
            const capId = rawToken
              ? rawToken.startsWith('cap_')
                ? rawToken
                : `cap_${rawToken}`
              : `cap_${generateRandomId(6)}`;
            const rawBeforeSeq = bodyStream
              .slice(paraStart, seqRange.startIndex)
              .replace(/[\r\n\u0000-\u001F]/g, '')
              .trim();
            const normCat = normalizeDocCaptionCategory(seqToken || 'figure', rawBeforeSeq || undefined);
            const prefixLabel = rawBeforeSeq || normCat.prefixLabel;
            const seqValStr = bodyStream
              .slice(seqRange.startIndex, seqRange.endIndex + 1)
              .replace(/[\r\n\u0000-\u001F]/g, '')
              .trim();
            const seqNumber = Math.max(1, Number(seqValStr) || 1);
            const titleText = bodyStream
              .slice(seqRange.endIndex + 1, paraEndExcl)
              .replace(/[\r\n\u0000-\u001F]/g, '')
              .replace(/^[：:\s]+/, '');
            const fullLineText = bodyStream
              .slice(paraStart, paraEndExcl)
              .replace(/[\r\n\u0000-\u001F]/g, '');
            const capEntry: IDocCaptionEntry = {
              id: capId,
              category: normCat.categoryKey,
              prefixLabel,
              seqNumber,
              number: seqNumber,
              title: titleText,
              anchorIndex: paraStart,
              fullText: fullLineText,
              bookmarkName:
                bmName || `_RefCap_${capId.replace(/^cap_/, '').replace(/[^A-Za-z0-9_]/g, '_')}`,
              fieldId: seqRange.rangeId,
              startIndex: paraStart,
              endIndex: paraEndIncl,
            };
            docData.body.customRanges.push({
              rangeId: capId,
              rangeType: CustomRangeType.CUSTOM,
              startIndex: paraStart,
              endIndex: paraEndIncl,
              wholeEntity: false,
              properties: {
                yudaoBlockKind: 'caption',
                caption: capEntry,
              },
            });
          }
        }
      }
      paraStart = p.startIndex + 1;
    }

    const capsAfterScan = listDocCaptions(docData);
    for (const r of docData.body.customRanges) {
      if ((r.properties as any)?.yudaoBlockKind !== 'docField') continue;
      if ((r.properties as any)?.crossRef) continue;
      const fld = (r.properties as any)?.field;
      const fldType = String(fld?.fieldType || '').toUpperCase();
      if (fldType !== 'REF') continue;
      const refArgs = String(fld?.instructionArgs || '')
        .trim()
        .split(/\s+/);
      const refBm = (refArgs[0] || '').replace(/^["']|["']$/g, '');
      const matchedCap = capsAfterScan.find(
        (c) =>
          c.bookmarkName === refBm ||
          `_RefCap_${c.id}` === refBm ||
          `_Ref_${c.id}` === refBm
      );
      if (matchedCap || refBm.startsWith('_RefCap_')) {
        const targetCaptionId = matchedCap?.id || refBm.slice('_RefCap_'.length);
        const renderedText = bodyStream
          .slice(r.startIndex, r.endIndex + 1)
          .replace(/[\r\n\u0000-\u001F]/g, '');
        const instrStr = String((r.properties as any)?.fieldInstr || fld?.instrText || '');
        const displayMode: IDocCrossReference['displayMode'] =
          /\s\\p\b/i.test(instrStr) || /^第\s*\d+\s*页$/.test(renderedText)
            ? 'pageNumber'
            : matchedCap?.title && renderedText.includes(matchedCap.title)
              ? 'fullCaption'
              : 'labelAndNumber';
        const xrEntry: IDocCrossReference = {
          id: r.rangeId,
          targetCaptionId,
          displayMode,
          renderedText,
          anchorIndex: r.startIndex,
          startIndex: r.startIndex,
          endIndex: r.endIndex,
        };
        r.properties = {
          ...(r.properties ?? {}),
          crossRef: xrEntry,
        };
      }
    }

    xmlParsedCaptions = listDocCaptions(docData);
    xmlParsedCrossRefs = listDocCrossRefs(docData);
  }
  if (Object.keys(xmlMiniSheets).length > 0 && docData.tableSource) {
    for (const ms of Object.values(xmlMiniSheets)) {
      if (ms.tableId && docData.tableSource[ms.tableId]) {
        (docData.tableSource[ms.tableId] as unknown as Record<string, unknown>).yudaoMiniSheetId = ms.id;
      }
    }
  }

  // Convert any `<w:fldSimple w:instr=" =... ">` / `<w:instrText> =... </w:instrText>` inside tables into live tableFormulaField ranges
  let hasImportedTableFormula = false;
  if (docData.body?.tables?.length && docData.body.customRanges?.length) {
    for (const tbl of docData.body.tables) {
      const parsedRows = parseTableRowsInStream(docData.body.dataStream, tbl.startIndex, tbl.endIndex);
      for (const rSpan of parsedRows) {
        rSpan.cells.forEach((cSpan, cIdx) => {
          for (const cr of docData.body!.customRanges!) {
            if (cr.startIndex >= cSpan.contentStart && cr.endIndex < cSpan.textEndExclusive) {
              const instr = extractDocFieldInstruction(cr);
              if (instr && instr.trim().startsWith('=')) {
                const fmlStr = instr.trim();
                cr.properties = {
                  ...(cr.properties ?? {}),
                  yudaoBlockKind: 'tableFormulaField',
                  fieldInstr: ` ${fmlStr} `,
                  yudaoTableFormula: fmlStr,
                };
                const cellKey = `${tbl.tableId}:${rSpan.rowIndex}:${cIdx}`;
                xmlTableCellProperties[cellKey] = {
                  ...(xmlTableCellProperties[cellKey] ?? {}),
                  formula: fmlStr,
                };
                hasImportedTableFormula = true;
              }
            }
          }
        });
      }
    }
  }
  const xmlParaBorders: Record<string, IDocParagraphBorderShadingSpec> = {};
  const xmlParaTabStops: Record<string, IDocTabStop[]> = {};
  const xmlParaPagination: Record<string, IDocParagraphPaginationSpec> = {};
  const xmlParaDirections: Record<string, DocTextDirection> = {};
  const xmlSectionOrientations: Record<string, DocPageOrientation> = {};
  if (trailingSectMatch) {
    const tPgSz = trailingSectMatch[1].match(/<w:pgSz\b([^>]*)\/?>/);
    if (tPgSz && /\bw:orient="landscape"/.test(tPgSz[1] || '')) {
      xmlSectionOrientations.__trailing__ = 'landscape';
    } else if (pageWidthPt > pageHeightPt) {
      xmlSectionOrientations.__trailing__ = 'landscape';
    }
  }
  for (const p of docData.body?.paragraphs ?? []) {
    const ps = (p.paragraphStyle ?? {}) as Record<string, any>;
    if (p.paragraphId) {
      if (ps.yudaoBorderShading) xmlParaBorders[p.paragraphId] = ps.yudaoBorderShading;
      if (ps.yudaoTabStops) xmlParaTabStops[p.paragraphId] = ps.yudaoTabStops;
      if (ps.yudaoPagination) xmlParaPagination[p.paragraphId] = ps.yudaoPagination;
      if (ps.yudaoTextDirection === 'rtl') xmlParaDirections[p.paragraphId] = 'rtl';
      if (ps.yudaoSectionOrientation === 'landscape' || ps.yudaoSectionOrientation === 'portrait') {
        xmlSectionOrientations[p.paragraphId] = ps.yudaoSectionOrientation;
      }
    }
  }

  if (
    Object.keys(parsedPrintCfg).length > 0 ||
    Boolean(parsedLineNumbering) ||
    Object.keys(xmlImageTransforms).length > 0 ||
    Object.keys(xmlParaBorders).length > 0 ||
    Object.keys(xmlParaTabStops).length > 0 ||
    Object.keys(xmlParaPagination).length > 0 ||
    Object.keys(xmlParaDirections).length > 0 ||
    Object.keys(xmlSectionOrientations).length > 0 ||
    Object.keys(xmlTableDirections).length > 0 ||
    Object.keys(xmlTableBorderPresets).length > 0 ||
    Object.keys(xmlTableCellProperties).length > 0 ||
    Object.keys(xmlListDefinitions).length > 0 ||
    Boolean(xmlNoteSettings) ||
    Boolean(xmlCompany) ||
    Object.keys(xmlCustomProperties).length > 0 ||
    Object.keys(xmlParsedCharts).length > 0 ||
    Object.keys(xmlParsedSmartArts).length > 0 ||
    xmlParsedCaptions.length > 0 ||
    xmlParsedCrossRefs.length > 0 ||
    xmlBibliographySources.length > 0 ||
    Boolean(xmlBibliographyStyle) ||
    xmlParsedIndexEntries.length > 0 ||
    xmlParsedAuthorityCitations.length > 0 ||
    Object.keys(xmlParsedInlineFormulas).length > 0 ||
    Boolean(xmlTermIndexConfig) ||
    Boolean(xmlToaConfig) ||
    Object.keys(xmlMiniSheets).length > 0 ||
    Boolean(xmlTocConfig)
  ) {
    const baseMeta = readDocTemplateMetadataFromSnapshot(docData);
    const cleanedDocFields = baseMeta.docFields
      ? Object.fromEntries(
          Object.entries(baseMeta.docFields).filter(
            ([, f]) => {
              const ins = String(f?.instrText || '').trim();
              return !ins.startsWith('=') && !/^XE\b/i.test(ins) && !/^TA\b/i.test(ins);
            }
          )
        )
      : undefined;
    writeDocTemplateMetadataToSnapshot(docData, {
      ...baseMeta,
      ...(cleanedDocFields !== undefined ? { docFields: cleanedDocFields } : {}),
      ...(Object.keys(xmlParsedInlineFormulas).length > 0
        ? { inlineFormulas: { ...(baseMeta.inlineFormulas ?? {}), ...xmlParsedInlineFormulas } }
        : {}),
      ...(xmlBibliographySources.length > 0 ? { citationSources: xmlBibliographySources } : {}),
      ...(xmlBibliographyStyle ? { citationStyle: xmlBibliographyStyle } : {}),
      ...(xmlParsedIndexEntries.length > 0 ? { indexEntries: xmlParsedIndexEntries } : {}),
      ...(xmlParsedAuthorityCitations.length > 0
        ? { authorityCitations: xmlParsedAuthorityCitations }
        : {}),
      ...(xmlTermIndexConfig ? { termIndexConfig: xmlTermIndexConfig } : {}),
      ...(xmlToaConfig ? { toaConfig: xmlToaConfig } : {}),
      ...(Object.keys(xmlParsedCharts).length > 0
        ? { docCharts: { ...(baseMeta.docCharts ?? {}), ...xmlParsedCharts } }
        : {}),
      ...(Object.keys(xmlParsedSmartArts).length > 0
        ? { smartArts: { ...(baseMeta.smartArts ?? {}), ...xmlParsedSmartArts } }
        : {}),
      ...(xmlParsedCaptions.length > 0 ? { captions: xmlParsedCaptions } : {}),
      ...(xmlParsedCrossRefs.length > 0 ? { crossRefs: xmlParsedCrossRefs } : {}),
      ...(Object.keys(xmlMiniSheets).length > 0
        ? { miniSheets: { ...(baseMeta.miniSheets ?? {}), ...xmlMiniSheets } }
        : {}),
      ...(Object.keys(parsedPrintCfg).length > 0
        ? { printConfig: { ...(baseMeta.printConfig ?? {}), ...parsedPrintCfg } }
        : {}),
      ...(parsedPageBorderAndGutter
        ? { pageBorderAndGutter: parsedPageBorderAndGutter }
        : {}),
      ...(parsedLineNumbering ? { lineNumbering: parsedLineNumbering } : {}),
      ...(Object.keys(xmlImageTransforms).length > 0
        ? { imageTransforms: { ...(baseMeta.imageTransforms ?? {}), ...xmlImageTransforms } }
        : {}),
      ...(Object.keys(xmlParaBorders).length > 0
        ? { paragraphBorders: { ...(baseMeta.paragraphBorders ?? {}), ...xmlParaBorders } }
        : {}),
      ...(Object.keys(xmlParaTabStops).length > 0
        ? { paragraphTabStops: { ...(baseMeta.paragraphTabStops ?? {}), ...xmlParaTabStops } }
        : {}),
      ...(Object.keys(xmlParaPagination).length > 0
        ? { paragraphPagination: { ...(baseMeta.paragraphPagination ?? {}), ...xmlParaPagination } }
        : {}),
      ...(Object.keys(xmlParaDirections).length > 0
        ? { paragraphDirections: { ...(baseMeta.paragraphDirections ?? {}), ...xmlParaDirections } }
        : {}),
      ...(Object.keys(xmlSectionOrientations).length > 0
        ? { sectionOrientations: { ...(baseMeta.sectionOrientations ?? {}), ...xmlSectionOrientations } }
        : {}),
      ...(Object.keys(xmlTableDirections).length > 0
        ? { tableDirections: { ...(baseMeta.tableDirections ?? {}), ...xmlTableDirections } }
        : {}),
      ...(Object.keys(xmlTableBorderPresets).length > 0
        ? { tableBorderPresets: { ...(baseMeta.tableBorderPresets ?? {}), ...xmlTableBorderPresets } }
        : {}),
      ...(Object.keys(xmlTableCellProperties).length > 0
        ? { tableCellProperties: { ...(baseMeta.tableCellProperties ?? {}), ...xmlTableCellProperties } }
        : {}),
      ...(Object.keys(xmlListDefinitions).length > 0
        ? { listDefinitions: { ...(baseMeta.listDefinitions ?? {}), ...xmlListDefinitions } }
        : {}),
      ...(xmlNoteSettings ? { noteSettings: xmlNoteSettings } : {}),
      ...(xmlCompany ? { company: xmlCompany } : {}),
      ...(Object.keys(xmlCustomProperties).length > 0
        ? { customProperties: { ...(baseMeta.customProperties ?? {}), ...xmlCustomProperties } }
        : {}),
      ...(xmlTocConfig ? { tocConfig: xmlTocConfig } : {}),
    });
  }

  const metaBytes = entries.get('docProps/yudao-meta.json');
  if (metaBytes) {
    try {
      const extraMeta = JSON.parse(decoder.decode(metaBytes));
      if (extraMeta && typeof extraMeta === 'object') {
        // Restore exact Callout & Quote IDs/presets onto body customRanges when present in yudao-meta.json
        if (docData.body?.customRanges) {
          if (Array.isArray(extraMeta.callouts) && extraMeta.callouts.length > 0) {
            let cSeq = 0;
            docData.body.customRanges = docData.body.customRanges.map((r) => {
              if ((r.properties as any)?.yudaoBlockKind === 'callout' && cSeq < extraMeta.callouts.length) {
                const orig = extraMeta.callouts[cSeq++];
                const mergedCallout = {
                  ...orig,
                  startIndex: r.startIndex,
                  endIndex: r.endIndex,
                };
                return {
                  ...r,
                  rangeId: orig.id || r.rangeId,
                  properties: { yudaoBlockKind: 'callout', callout: mergedCallout },
                };
              }
              return r;
            });
          }
          if (Array.isArray(extraMeta.quotes) && extraMeta.quotes.length > 0) {
            let qSeq = 0;
            docData.body.customRanges = docData.body.customRanges.map((r) => {
              if ((r.properties as any)?.yudaoBlockKind === 'quote' && qSeq < extraMeta.quotes.length) {
                const orig = extraMeta.quotes[qSeq++];
                const mergedQuote = {
                  ...orig,
                  startIndex: r.startIndex,
                  endIndex: r.endIndex,
                };
                return {
                  ...r,
                  rangeId: orig.id || r.rangeId,
                  properties: { yudaoBlockKind: 'quote', quote: mergedQuote },
                };
              }
              return r;
            });
          }
        }

        // Attach inline drawing customRanges for LaTeX formulas, charts, and shapes
        if (docData.body?.customBlocks) {
          for (const blk of docData.body.customBlocks) {
            if (extraMeta.latexFormulas?.[blk.blockId]) {
              attachDrawingMetaRangeOnBody(
                docData.body,
                blk.blockId,
                blk.startIndex,
                'latexFormula',
                extraMeta.latexFormulas[blk.blockId]
              );
            } else if (extraMeta.docCharts?.[blk.blockId]) {
              attachDrawingMetaRangeOnBody(
                docData.body,
                blk.blockId,
                blk.startIndex,
                'docChart',
                extraMeta.docCharts[blk.blockId]
              );
            } else if (extraMeta.docShapes?.[blk.blockId]) {
              attachDrawingMetaRangeOnBody(
                docData.body,
                blk.blockId,
                blk.startIndex,
                'docShape',
                extraMeta.docShapes[blk.blockId]
              );
            } else if (extraMeta.smartArts?.[blk.blockId]) {
              attachSmartArtMetaRangeOnBody(
                docData.body,
                blk.blockId,
                blk.startIndex,
                extraMeta.smartArts[blk.blockId]
              );
            } else if (extraMeta.labelBadges?.[blk.blockId]) {
              attachDrawingMetaRangeOnBody(
                docData.body,
                blk.blockId,
                blk.startIndex,
                'labelBadge',
                extraMeta.labelBadges[blk.blockId]
              );
            } else if (extraMeta.styledSeparators?.[blk.blockId]) {
              const sepEntry = extraMeta.styledSeparators[blk.blockId];
              attachDrawingMetaRangeOnBody(
                docData.body,
                blk.blockId,
                blk.startIndex,
                'styledSeparator',
                sepEntry
              );
              if (docData.body.paragraphs) {
                docData.body.paragraphs = docData.body.paragraphs.map((p) =>
                  p.startIndex === blk.startIndex + 1
                    ? {
                        ...p,
                        paragraphStyle: {
                          ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
                          yudaoStyledSeparator: sepEntry,
                        } as any,
                      }
                    : p
                );
              }
            } else if (extraMeta.embedBlocks?.[blk.blockId]) {
              attachDrawingMetaRangeOnBody(
                docData.body,
                blk.blockId,
                blk.startIndex,
                'embedBlock',
                extraMeta.embedBlocks[blk.blockId]
              );
            }
          }
        }

        // Restore Batch 3 `docAreas` paragraph markers (`yudaoAreaId` / `yudaoAreaMode`)
        if (Array.isArray(extraMeta.docAreas) && docData.body?.paragraphs) {
          const sortedParas = [...docData.body.paragraphs].sort(
            (a, b) => a.startIndex - b.startIndex
          );
          for (const area of extraMeta.docAreas as IDocAreaRegion[]) {
            if (area.hide) continue;
            for (
              let idx = Math.max(0, area.startParagraphIndex);
              idx <= Math.min(sortedParas.length - 1, area.endParagraphIndex);
              idx++
            ) {
              const p = sortedParas[idx];
              p.paragraphStyle = {
                ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
                yudaoAreaId: area.id,
                yudaoAreaMode: area.mode,
              } as any;
              if (idx === area.startParagraphIndex) area.startParagraphId = p.paragraphId;
              if (idx === area.endParagraphIndex) area.endParagraphId = p.paragraphId;
            }
          }
          docData.body.paragraphs = sortedParas;
        }

        // Restore `sdtExtendedSpecs` across `body`, `headers`, and `footers`
        if (extraMeta.sdtExtendedSpecs) {
          const extSpecs = Object.values(extraMeta.sdtExtendedSpecs) as Array<any>;
          const usedIds = new Set<string>();
          const applyExtendedSpecsToBody = (storyBody: IDocumentBody | undefined, segId?: string) => {
            if (!storyBody?.customRanges) return;
            storyBody.customRanges = storyBody.customRanges.map((r) => {
              if (r.rangeType !== CustomRangeType.SDT) return r;
              const rTag = (r.properties as any)?.tag;
              const hit = extSpecs.find(
                (es) =>
                  !usedIds.has(es.id) &&
                  (!segId ? !es.segmentId : !es.segmentId || es.segmentId === segId) &&
                  (es.id === r.rangeId || (es.tag && es.tag === rTag))
              );
              if (!hit) return r;
              usedIds.add(hit.id);
              const rawText = storyBody.dataStream
                .slice(r.startIndex, r.endIndex + 1)
                .replace(/[\r\n\u0000-\u001F]/g, '');
              const isPlaceholder =
                hit.sdtValue === '' &&
                (rawText.startsWith('▾') ||
                  rawText.startsWith('【请输入') ||
                  rawText.startsWith('【图片') ||
                  rawText.startsWith('【手写') ||
                  rawText.startsWith('请选择') ||
                  rawText.startsWith('请输入'));
              return {
                ...r,
                rangeId: hit.id || r.rangeId,
                properties: {
                  ...(r.properties ?? {}),
                  yudaoKind: hit.kind,
                  showingPlaceholder: isPlaceholder,
                  ...(hit.conceptId ? { conceptId: hit.conceptId } : {}),
                  ...(hit.deletable !== undefined ? { deletable: hit.deletable } : {}),
                  ...(hit.cascaderOptions ? { cascaderOptions: hit.cascaderOptions } : {}),
                  ...(hit.cascaderSeparator !== undefined
                    ? { cascaderSeparator: hit.cascaderSeparator }
                    : {}),
                  ...(hit.options ? { options: hit.options } : {}),
                  ...(hit.checkboxMarkType ? { checkboxMarkType: hit.checkboxMarkType } : {}),
                  ...(hit.layoutDirection ? { layoutDirection: hit.layoutDirection } : {}),
                  ...(hit.visualChrome ? { visualChrome: hit.visualChrome } : {}),
                  ...(hit.prefix !== undefined ? { prefix: hit.prefix } : {}),
                  ...(hit.postfix !== undefined ? { postfix: hit.postfix } : {}),
                  ...(hit.preText !== undefined ? { preText: hit.preText } : {}),
                  ...(hit.postText !== undefined ? { postText: hit.postText } : {}),
                  ...(hit.minWidthPt !== undefined ? { minWidthPt: hit.minWidthPt } : {}),
                  ...(hit.underlineBlank !== undefined
                    ? { underlineBlank: hit.underlineBlank }
                    : {}),
                  ...(hit.pasteDisabled !== undefined ? { pasteDisabled: hit.pasteDisabled } : {}),
                  ...(hit.hint !== undefined ? { hint: hit.hint } : {}),
                  ...(hit.calculatorEnabled !== undefined
                    ? { calculatorEnabled: hit.calculatorEnabled }
                    : {}),
                  ...(hit.sdtValue !== undefined ? { sdtValue: hit.sdtValue } : {}),
                },
              };
            });
          };
          applyExtendedSpecsToBody(docData.body);
          for (const [segId, hEntry] of Object.entries(docData.headers ?? {})) {
            applyExtendedSpecsToBody(hEntry?.body, segId);
          }
          for (const [segId, fEntry] of Object.entries(docData.footers ?? {})) {
            applyExtendedSpecsToBody(fEntry?.body, segId);
          }
        }

        // Restore exact imageTransforms onto drawings when present in yudao-meta.json
        if (extraMeta.imageTransforms && docData.drawings) {
          for (const [dId, tf] of Object.entries(extraMeta.imageTransforms)) {
            const drw = (docData.drawings as Record<string, any>)[dId];
            if (drw) {
              drw.yudaoTransform = tf;
            }
          }
        }

        // Restore repeatingSection original templateText on SDT customRanges
        if (extraMeta.repeatingSections && docData.body?.customRanges) {
          const repValues = Object.values(extraMeta.repeatingSections) as Array<any>;
          docData.body.customRanges = docData.body.customRanges.map((r) => {
            if (r.rangeType === CustomRangeType.SDT && (r.properties as any)?.yudaoKind === 'repeatingSection') {
              const hit = repValues.find(
                (rv) => rv.tag === (r.properties as any)?.tag || rv.alias === (r.properties as any)?.alias
              );
              if (hit?.templateText) {
                return {
                  ...r,
                  rangeId: hit.id || r.rangeId,
                  properties: {
                    ...(r.properties ?? {}),
                    templateText: hit.templateText,
                  },
                };
              }
            }
            return r;
          });
        }

        const curMeta = readDocTemplateMetadataFromSnapshot(docData);
        // Remap table-indexed metadata (`tableCellProperties`, `tableBorderPresets`, `tableDirections`) from old tableIds to live `docData.body.tables` IDs
        const liveTables = docData.body?.tables ?? [];
        const oldTableOrder: string[] = Array.isArray(extraMeta.tableOrder) ? extraMeta.tableOrder : [];
        const oldToNewTblId = new Map<string, string>();
        oldTableOrder.forEach((oldId, idx) => {
          if (liveTables[idx]?.tableId) {
            oldToNewTblId.set(oldId, liveTables[idx]!.tableId);
          }
        });
        const remappedRowLoops: Record<string, IDocTableRowLoopConfig> = {
          ...(curMeta.tableRowLoops ?? {}),
        };
        if (extraMeta.tableRowLoops && typeof extraMeta.tableRowLoops === 'object') {
          for (const [k, cfg] of Object.entries(
            extraMeta.tableRowLoops as Record<string, IDocTableRowLoopConfig>
          )) {
            if (!cfg || typeof cfg !== 'object') continue;
            const colonIdx = k.lastIndexOf(':');
            const rawTblId = cfg.tableId || (colonIdx > 0 ? k.slice(0, colonIdx) : k);
            const rawRowIdx =
              typeof cfg.rowIndex === 'number'
                ? cfg.rowIndex
                : colonIdx > 0
                  ? Number(k.slice(colonIdx + 1))
                  : 0;
            const mappedTblId =
              oldToNewTblId.get(rawTblId) ??
              (liveTables.length === 1 ? liveTables[0]!.tableId : rawTblId);
            const mappedKey = `${mappedTblId}:${rawRowIdx}`;
            remappedRowLoops[mappedKey] = {
              ...cfg,
              tableId: mappedTblId,
              rowIndex: rawRowIdx,
            };
          }
        }

        const remappedRepeatHeaders: Record<string, number> = {
          ...(curMeta.tableRepeatHeaders ?? {}),
        };
        if (extraMeta.tableRepeatHeaders && typeof extraMeta.tableRepeatHeaders === 'object') {
          for (const [oldTblId, hdrCount] of Object.entries(
            extraMeta.tableRepeatHeaders as Record<string, number>
          )) {
            if (typeof hdrCount !== 'number') continue;
            const mappedTblId =
              oldToNewTblId.get(oldTblId) ??
              (liveTables.length === 1 ? liveTables[0]!.tableId : oldTblId);
            remappedRepeatHeaders[mappedTblId] = hdrCount;
            const rows = docData.tableSource?.[mappedTblId]?.tableRows;
            if (rows) {
              rows.forEach((r, idx) => {
                r.repeatHeaderRow = idx < hdrCount ? BooleanNumber.TRUE : BooleanNumber.FALSE;
              });
            }
          }
        }

        const remappedCellProps: Record<string, IDocTableCellProperties> = {
          ...(curMeta.tableCellProperties ?? {}),
        };
        if (extraMeta.tableCellProperties && typeof extraMeta.tableCellProperties === 'object') {
          for (const [k, v] of Object.entries(extraMeta.tableCellProperties as Record<string, IDocTableCellProperties>)) {
            const parts = k.split(':');
            if (parts.length === 3) {
              const mappedTblId = oldToNewTblId.get(parts[0]!) ?? (liveTables.length === 1 ? liveTables[0]!.tableId : parts[0]!);
              const mappedKey = `${mappedTblId}:${parts[1]}:${parts[2]}`;
              remappedCellProps[mappedKey] = {
                ...(remappedCellProps[mappedKey] ?? {}),
                ...v,
                ...(remappedCellProps[mappedKey]?.borders || v.borders
                  ? {
                      borders: {
                        ...(remappedCellProps[mappedKey]?.borders ?? {}),
                        ...(v.borders ?? {}),
                      },
                    }
                  : {}),
              };
            } else {
              remappedCellProps[k] = v;
            }
          }
        }

        // Merge original comment IDs & reply threads onto XML-parsed comments
        let mergedComments = curMeta.comments;
        if (Array.isArray(extraMeta.comments) && extraMeta.comments.length > 0) {
          const xmlComments = listDocCommentsFromSnapshot(docData);
          if (xmlComments.length === extraMeta.comments.length && docData.body?.customRanges) {
            const oldToNewComment = new Map<string, IDocCommentThread>();
            mergedComments = xmlComments.map((xc, idx) => {
              const orig = extraMeta.comments[idx] as IDocCommentThread;
              const finalId = orig.id || xc.id;
              const merged: IDocCommentThread = {
                ...orig,
                id: finalId,
                startIndex: xc.startIndex,
                endIndex: xc.endIndex,
                quoteText: xc.quoteText || orig.quoteText,
                replies: orig.replies ?? xc.replies ?? [],
              };
              oldToNewComment.set(xc.id, merged);
              return merged;
            });
            docData.body.customRanges = docData.body.customRanges.map((r) => {
              if (r.rangeType === CustomRangeType.COMMENT && oldToNewComment.has(r.rangeId)) {
                const mc = oldToNewComment.get(r.rangeId)!;
                return {
                  ...r,
                  rangeId: mc.id,
                  properties: {
                    ...(r.properties ?? {}),
                    author: mc.author,
                    createdAt: mc.createdAt,
                    initials: mc.initials,
                    content: mc.content,
                    resolved: mc.resolved,
                    replies: mc.replies,
                  },
                };
              }
              return r;
            });
          } else {
            mergedComments = extraMeta.comments;
          }
        }

        writeDocTemplateMetadataToSnapshot(docData, {
          ...curMeta,
          ...(extraMeta.medicalFormulas ? { medicalFormulas: extraMeta.medicalFormulas } : {}),
          ...(extraMeta.barcodeBlocks ? { barcodeBlocks: extraMeta.barcodeBlocks } : {}),
          ...(extraMeta.codeBlocks ? { codeBlocks: extraMeta.codeBlocks } : {}),
          ...(extraMeta.activeRole ? { activeRole: extraMeta.activeRole } : {}),
          ...(extraMeta.latexFormulas ? { latexFormulas: extraMeta.latexFormulas } : {}),
          ...(extraMeta.docShapes ? { docCharts: { ...(curMeta.docCharts ?? {}), ...(extraMeta.docCharts ?? {}) }, docShapes: extraMeta.docShapes } : {}),
          ...(extraMeta.docCharts ? { docCharts: { ...(curMeta.docCharts ?? {}), ...extraMeta.docCharts } } : {}),
          ...(extraMeta.smartArts
            ? { smartArts: { ...(curMeta.smartArts ?? {}), ...extraMeta.smartArts } }
            : {}),
          ...(extraMeta.inlineFormulas ? { inlineFormulas: extraMeta.inlineFormulas } : {}),
          ...(extraMeta.docFields ? { docFields: extraMeta.docFields } : {}),
          ...(extraMeta.captions
            ? { captions: curMeta.captions?.length ? curMeta.captions : extraMeta.captions }
            : {}),
          ...(extraMeta.crossRefs
            ? { crossRefs: curMeta.crossRefs?.length ? curMeta.crossRefs : extraMeta.crossRefs }
            : {}),
          ...(extraMeta.citationSources
            ? {
                citationSources: curMeta.citationSources?.length
                  ? curMeta.citationSources
                  : extraMeta.citationSources,
              }
            : {}),
          ...(extraMeta.citationStyle || curMeta.citationStyle
            ? { citationStyle: extraMeta.citationStyle ?? curMeta.citationStyle }
            : {}),
          ...(extraMeta.indexEntries
            ? {
                indexEntries: curMeta.indexEntries?.length
                  ? curMeta.indexEntries
                  : extraMeta.indexEntries,
              }
            : {}),
          ...(extraMeta.termIndexConfig || curMeta.termIndexConfig
            ? { termIndexConfig: curMeta.termIndexConfig ?? extraMeta.termIndexConfig }
            : {}),
          ...(extraMeta.buildingBlocks ? { buildingBlocks: extraMeta.buildingBlocks } : {}),
          ...(extraMeta.imageTransforms ? { imageTransforms: { ...(curMeta.imageTransforms ?? {}), ...extraMeta.imageTransforms } } : {}),
          ...(extraMeta.printConfig ? { printConfig: { ...(curMeta.printConfig ?? {}), ...extraMeta.printConfig } } : {}),
          ...(extraMeta.pageBorderAndGutter || curMeta.pageBorderAndGutter
            ? {
                pageBorderAndGutter: {
                  ...(extraMeta.pageBorderAndGutter ?? {}),
                  ...(curMeta.pageBorderAndGutter ?? {}),
                },
              }
            : {}),
          ...(extraMeta.signatureSeal ? { signatureSeal: extraMeta.signatureSeal } : {}),
          ...(extraMeta.lineNumbering
            ? { lineNumbering: { ...(curMeta.lineNumbering ?? {}), ...extraMeta.lineNumbering } }
            : {}),
          ...(extraMeta.columnGroupConfig ? { columnGroupConfig: extraMeta.columnGroupConfig } : {}),
          ...(Object.keys(remappedRowLoops).length > 0 ? { tableRowLoops: remappedRowLoops } : {}),
          ...(Object.keys(remappedRepeatHeaders).length > 0
            ? { tableRepeatHeaders: remappedRepeatHeaders }
            : {}),
          ...(extraMeta.repeatingSections ? { repeatingSections: extraMeta.repeatingSections } : {}),
          ...(extraMeta.tocConfig ? { tocConfig: extraMeta.tocConfig } : {}),
          ...(Array.isArray(extraMeta.docAreas) ? { docAreas: extraMeta.docAreas } : {}),
          ...(extraMeta.mainBadge !== undefined ? { mainBadge: extraMeta.mainBadge } : {}),
          ...(extraMeta.labelBadges ? { labelBadges: extraMeta.labelBadges } : {}),
          ...(Array.isArray(extraMeta.cascadeRules) ? { cascadeRules: extraMeta.cascadeRules } : {}),
          ...(extraMeta.cascadeBaselines ? { cascadeBaselines: extraMeta.cascadeBaselines } : {}),
          ...(extraMeta.cascadeHeadingBaselines
            ? { cascadeHeadingBaselines: extraMeta.cascadeHeadingBaselines }
            : {}),
          ...(extraMeta.styledSeparators ? { styledSeparators: extraMeta.styledSeparators } : {}),
          ...(extraMeta.embedBlocks ? { embedBlocks: extraMeta.embedBlocks } : {}),
          ...(extraMeta.macros ? { macros: extraMeta.macros } : {}),
          ...(Array.isArray(extraMeta.graffitiStrokes)
            ? { graffitiStrokes: extraMeta.graffitiStrokes }
            : {}),
          ...(extraMeta.noteSettings ? { noteSettings: extraMeta.noteSettings } : {}),
          ...(extraMeta.company ? { company: extraMeta.company } : {}),
          ...(extraMeta.customProperties
            ? { customProperties: { ...(curMeta.customProperties ?? {}), ...extraMeta.customProperties } }
            : {}),
          ...(extraMeta.copyPastePolicy ? { copyPastePolicy: extraMeta.copyPastePolicy } : {}),
          ...(extraMeta.sectionOrientations
            ? { sectionOrientations: { ...(curMeta.sectionOrientations ?? {}), ...extraMeta.sectionOrientations } }
            : {}),
          ...(extraMeta.paragraphDirections ? { paragraphDirections: extraMeta.paragraphDirections } : {}),
          ...(extraMeta.tableDirections ? { tableDirections: { ...(curMeta.tableDirections ?? {}), ...extraMeta.tableDirections } } : {}),
          ...(extraMeta.tableBorderPresets ? { tableBorderPresets: { ...(curMeta.tableBorderPresets ?? {}), ...extraMeta.tableBorderPresets } } : {}),
          ...(Object.keys(remappedCellProps).length > 0 ? { tableCellProperties: remappedCellProps } : {}),
          ...(extraMeta.listDefinitions
            ? { listDefinitions: { ...(curMeta.listDefinitions ?? {}), ...extraMeta.listDefinitions } }
            : {}),
          ...(extraMeta.listParagraphChecks ? { listParagraphChecks: extraMeta.listParagraphChecks } : {}),
          ...(mergedComments ? { comments: mergedComments } : {}),
          ...(extraMeta.titleProperties ? { titleProperties: extraMeta.titleProperties } : {}),
          ...(extraMeta.miniSheets || curMeta.miniSheets
            ? {
                miniSheets: (() => {
                  const mergedMs: Record<string, IDocMiniSheet> = { ...(curMeta.miniSheets ?? {}) };
                  for (const [msId, rawMs] of Object.entries(
                    (extraMeta.miniSheets ?? {}) as Record<string, IDocMiniSheet>
                  )) {
                    if (!rawMs) continue;
                    const mappedTblId = rawMs.tableId
                      ? (oldToNewTblId.get(rawMs.tableId) ?? rawMs.tableId)
                      : mergedMs[msId]?.tableId;
                    mergedMs[msId] = evaluateDocMiniSheet({
                      ...rawMs,
                      id: msId,
                      ...(mappedTblId ? { tableId: mappedTblId } : {}),
                    });
                  }
                  return mergedMs;
                })(),
              }
            : {}),
          callouts: listDocCallouts(docData),
          quotes: listDocQuotes(docData),
          bookmarks: listDocBookmarks(docData),
        });
      }
    } catch {
      // Ignore malformed custom metadata part
    }
  }

  if (hasImportedTableFormula) {
    evaluateDocTableFormulasInPlace(docData);
  }
  renumberDocNotesInPlace(docData);
  normalizeDocDrawingsAndPluginResource(docData);

  const warnings = scanUnsupportedDocxFeatures(
    xml,
    warningsCounter.floatingImages,
    warningsCounter.dynamicFields ?? 0,
    warningsCounter.pctCellMargins ?? 0
  );
  return {
    documentData: docData,
    warnings,
  };
}

/**
 * Pure-frontend `.docx` parser returning Univer `IDocumentData`.
 * Throws `DocxImportError` on invalid or corrupt archives (no silent fallback!).
 */
export async function parseDocxBytesToDocData(
  bytes: Uint8Array,
  titleOrOptions?: string | IDocxParseOptions,
  explicitOptions?: IDocxParseOptions
): Promise<IDocumentData> {
  const { documentData } = await parseDocxBytesWithReport(bytes, titleOrOptions, explicitOptions);
  return documentData;
}
