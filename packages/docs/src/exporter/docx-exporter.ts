import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentBody,
  type IDocumentData,
  type IDocumentNote,
  type ITextStyle,
  NumberUnitType,
} from '@univerjs/core';
import type {
  DocCalloutPreset,
  DocImageWrapType,
  DocSectionBreakKind,
  DocSeparatorDashStyle,
  DocTabStopAlignment,
  DocTabStopLeader,
  IDocAreaRegion,
  IDocBookmark,
  IDocCalloutBlock,
  IDocCornerBadge,
  IDocEmbedBlock,
  IDocImageTransformSpec,
  IDocImportWarning,
  IDocLabelBadge,
  IDocPageBorderConfig,
  IDocParagraphBorderShadingSpec,
  IDocParagraphPaginationSpec,
  IDocPrintConfig,
  IDocQuoteBlock,
  IDocStyledSeparatorEntry,
  IDocTabStop,
  IDocTrackRevision,
} from '../types/doc-sdt';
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
  parseParagraphBorderLine,
} from '../utils/doc-layout-and-typography';
import {
  attachSmartArtMetaRangeOnBody,
  findMergedMasterInTableRows,
  listDocCaptions,
  listDocCitations,
  listDocFields,
  listLiveSmartArts,
  parseFieldInstrString,
} from '../utils/doc-smartart-and-fields';
import {
  buildStructuredDocData,
  DOC_TRACK_DELETE_STYLE,
  DOC_TRACK_INSERT_STYLE,
  type DocBuilderBlockInput,
  evaluateDocTableFormulas,
  fillDatasetIntoDocSnapshot,
  flattenCascaderLeafItems,
  type IDocBuilderParagraphInput,
  type IDocBuilderTableCellInput,
  listDocSdtControls,
  parseSdtRangeToResolved,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  resolvePathValue,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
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

export type DocxImportErrorCode =
  | 'INVALID_ZIP'
  | 'MISSING_DOCUMENT_XML'
  | 'DECOMPRESSION_UNSUPPORTED'
  | 'CORRUPT_ARCHIVE';

export class DocxImportError extends Error {
  readonly code: DocxImportErrorCode;

  constructor(code: DocxImportErrorCode, message: string) {
    super(message);
    this.name = 'DocxImportError';
    this.code = code;
  }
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

/**
 * Packs text and binary files into a standard ZIP container (`.docx`).
 */
function packStoreZip(files: IZipEntryInput[]): Uint8Array {
  const encoder = new TextEncoder();
  const entries = files.map((f) => {
    const nameBytes = encoder.encode(f.name);
    const dataBytes = typeof f.content === 'string' ? encoder.encode(f.content) : f.content;
    return {
      nameBytes,
      dataBytes,
      crc: crc32(dataBytes),
      offset: 0,
    };
  });

  let localTotal = 0;
  for (const e of entries) {
    e.offset = localTotal;
    localTotal += 30 + e.nameBytes.length + e.dataBytes.length;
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
    view.setUint16(pos + 8, 0, true);
    view.setUint16(pos + 10, 0, true);
    view.setUint16(pos + 12, 0x5821, true);
    view.setUint32(pos + 14, e.crc, true);
    view.setUint32(pos + 18, e.dataBytes.length, true);
    view.setUint32(pos + 22, e.dataBytes.length, true);
    view.setUint16(pos + 26, e.nameBytes.length, true);
    view.setUint16(pos + 28, 0, true);
    pos += 30;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
    out.set(e.dataBytes, pos);
    pos += e.dataBytes.length;
  }

  const centralDirOffset = pos;
  for (const e of entries) {
    view.setUint32(pos, 0x02014b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 20, true);
    view.setUint16(pos + 8, 0x0800, true);
    view.setUint16(pos + 10, 0, true);
    view.setUint16(pos + 12, 0, true);
    view.setUint16(pos + 14, 0x5821, true);
    view.setUint32(pos + 16, e.crc, true);
    view.setUint32(pos + 20, e.dataBytes.length, true);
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

function buildRunPrXml(ts?: ITextStyle): string {
  if (!ts) return '';
  const rPrParts: string[] = [];
  if (ts.ff) {
    const ff = escapeXml(ts.ff);
    rPrParts.push(`<w:rFonts w:ascii="${ff}" w:hAnsi="${ff}" w:eastAsia="${ff}" w:cs="${ff}"/>`);
  }
  if (ts.bl === 1) rPrParts.push('<w:b/>');
  if (ts.it === 1) rPrParts.push('<w:i/>');
  if (ts.ul?.s === 1) rPrParts.push('<w:u w:val="single"/>');
  if (ts.st?.s === 1) rPrParts.push('<w:strike/>');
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
  transform?: IDocImageTransformSpec
): string {
  const cx = Math.max(91440, Math.round(widthPt * 12700));
  const cy = Math.max(91440, Math.round(heightPt * 12700));
  const picName = escapeXml(blockId || `Picture_${docPrId}`);

  const crop = transform?.crop;
  const srcRectXml =
    crop && (crop.left || crop.top || crop.right || crop.bottom)
      ? `<a:srcRect l="${toOoxmlCropPct1000(crop.left)}" t="${toOoxmlCropPct1000(crop.top)}" r="${toOoxmlCropPct1000(crop.right)}" b="${toOoxmlCropPct1000(crop.bottom)}"/>`
      : '';
  const rotAttr =
    typeof transform?.rotationDeg === 'number' && transform.rotationDeg !== 0
      ? ` rot="${Math.round(transform.rotationDeg * 60000)}"`
      : '';

  const graphicXml = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${picName}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${relId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>${srcRectXml}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm${rotAttr}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;

  const wrapType = transform?.wrapType ?? 'inline';
  if (wrapType === 'inline') {
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${docPrId}" name="${picName}"/>${graphicXml}</wp:inline></w:drawing></w:r>`;
  }

  const behindDoc = wrapType === 'behindText' ? '1' : '0';
  let wrapNodeXml = '<wp:wrapNone/>';
  if (wrapType === 'square') {
    wrapNodeXml = '<wp:wrapSquare wrapText="bothSides"/>';
  } else if (wrapType === 'tight') {
    wrapNodeXml =
      '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>';
  }

  return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="${behindDoc}" locked="0" layoutInCell="1" allowOverlap="1" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/>${wrapNodeXml}<wp:docPr id="${docPrId}" name="${picName}"/>${graphicXml}</wp:anchor></w:drawing></w:r>`;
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
  pendingRevisions?: Array<IDocTrackRevision & { ooxmlId: number }>;
  fnOoxmlIdMap?: Map<string, number>;
  enOoxmlIdMap?: Map<string, number>;
  referencedNoteIds?: Set<string>;
  codeBlocks?: Array<{ startIndex: number; endIndex: number; language: string }>;
  bookmarks?: Array<IDocBookmark & { ooxmlId: number }>;
  emittedBmStarts?: Set<number>;
  emittedBmEnds?: Set<number>;
  callouts?: IDocCalloutBlock[];
  quotes?: IDocQuoteBlock[];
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
  const docFieldRanges = (body.customRanges ?? []).filter(
    (r) =>
      (r.properties as any)?.yudaoBlockKind === 'docField' &&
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

  const innerXml: string[] = [];
  let cursor = spanStart;

  const flushBookmarksAt = (pos: number) => {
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
  };

  while (cursor < spanEndExclusive) {
    flushBookmarksAt(cursor);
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

    const fieldAtCursor = docFieldRanges.find((r) => r.startIndex === cursor);
    if (fieldAtCursor) {
      const fldObj = (fieldAtCursor.properties as any)?.field;
      const instrText = String(fldObj?.instrText || fldObj?.fieldType || 'PAGE').trim();
      const fldValText = stream
        .slice(fieldAtCursor.startIndex, fieldAtCursor.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      const fldStyle = findStyleAtBody(body, fieldAtCursor.startIndex);
      innerXml.push(
        `<w:fldSimple w:instr=" ${escapeXml(instrText)} ">${buildRunXmlWithBreaks(fldValText, fldStyle)}</w:fldSimple>`
      );
      cursor = fieldAtCursor.endIndex + 1;
      continue;
    }

    const sdtAtCursor = sdtRanges.find((r) => r.startIndex === cursor);
    if (sdtAtCursor) {
      const resolved = parseSdtRangeToResolved(body, sdtAtCursor);
      const sdtText = stream
        .slice(sdtAtCursor.startIndex, sdtAtCursor.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      const rawTs = findStyleAtBody(body, sdtAtCursor.startIndex);
      let sdtRunStyle: ITextStyle | undefined = rawTs;
      if (resolved && !resolved.matchedHighlight) {
        if (resolved.visualChrome === 'underline') {
          sdtRunStyle = {
            ...(rawTs ?? {}),
            bg: undefined,
            ul: { s: 1 },
          };
        } else if (resolved.visualChrome === 'brackets' || resolved.visualChrome === 'clean') {
          sdtRunStyle = {
            ...(rawTs ?? {}),
            bg: undefined,
            ul: resolved.visualChrome === 'clean' ? undefined : rawTs?.ul,
          };
        }
      }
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
      innerXml.push(
        `<w:sdt><w:sdtPr><w:alias w:val="${escapeXml(resolved?.alias || '控件')}"/><w:tag w:val="${escapeXml(resolved?.tag || sdtAtCursor.rangeId)}"/>${lockXml}${bindingXml}${kindExtraXml}</w:sdtPr><w:sdtContent>${buildRunXmlWithBreaks(sdtText, sdtRunStyle)}</w:sdtContent></w:sdt>`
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
    const nextNoteStart =
      noteRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextRevStart =
      pendingRevs
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextBmBoundary =
      bookmarks
        .flatMap((b) => [b.startOffset, b.endOffset])
        .filter((pos) => pos > cursor && pos < spanEndExclusive)
        .sort((a, b) => a - b)[0] ?? spanEndExclusive;

    const limit = Math.min(
      spanEndExclusive,
      nextSdtStart,
      nextFieldStart,
      nextNoteStart,
      nextRevStart,
      nextBmBoundary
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

  flushBookmarksAt(spanEndExclusive);

  return innerXml.join('');
}

function buildParagraphOpenPrXml(
  para: any,
  opts?: {
    isCodeBlockPara?: boolean;
    callout?: IDocCalloutBlock;
    quote?: IDocQuoteBlock;
  }
): string {
  const pStyle = para?.paragraphStyle;
  const pPrParts: string[] = [];
  if (para?.bullet?.listId) {
    const ilvl = Math.max(0, Number(para.bullet.nestingLevel ?? 0));
    const numId = String(para.bullet.listId).toLowerCase().includes('order') ? 2 : 1;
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
    pPrParts.push('<w:ind w:left="480"/>');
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
  } else if (pStyle?.widowControl) {
    pPrParts.push('<w:widowControl/>');
  }
  const tabStops = pStyle?.yudaoTabStops as IDocTabStop[] | undefined;
  if (Array.isArray(tabStops) && tabStops.length > 0) {
    const tabTags = tabStops
      .map((t) => {
        const val = t.alignment || 'left';
        const ldr = t.leader && t.leader !== 'none' ? ` w:leader="${t.leader}"` : '';
        const posTwips = Math.max(0, Math.round((t.positionPt || 0) * 20));
        return `<w:tab w:val="${val}"${ldr} w:pos="${posTwips}"/>`;
      })
      .join('');
    pPrParts.push(`<w:tabs>${tabTags}</w:tabs>`);
  }
  if (pStyle?.horizontalAlign === 2) {
    pPrParts.push('<w:jc w:val="center"/>');
  } else if (pStyle?.horizontalAlign === 3) {
    pPrParts.push('<w:jc w:val="right"/>');
  } else if (pStyle?.horizontalAlign === 4) {
    pPrParts.push('<w:jc w:val="both"/>');
  }
  const spaceAbove = pStyle?.spaceAbove?.v;
  const spaceBelow = pStyle?.spaceBelow?.v;
  if (typeof spaceAbove === 'number' || typeof spaceBelow === 'number') {
    const before = Math.max(0, Math.round((spaceAbove ?? 0) * 20));
    const after = Math.max(0, Math.round((spaceBelow ?? 0) * 20));
    pPrParts.push(`<w:spacing w:before="${before}" w:after="${after}"/>`);
  }
  if (!opts?.quote) {
    const indentFirst = pStyle?.indentFirstLine?.v;
    const indentStart = pStyle?.indentStart?.v;
    if (typeof indentFirst === 'number' || typeof indentStart === 'number') {
      const left = Math.max(0, Math.round((indentStart ?? 0) * 20));
      const firstLine = Math.max(0, Math.round((indentFirst ?? 0) * 20));
      pPrParts.push(
        firstLine > 0 ? `<w:ind w:left="${left}" w:firstLine="${firstLine}"/>` : `<w:ind w:left="${left}"/>`
      );
    }
  }
  if (pStyle?.yudaoSectionBreakType) {
    pPrParts.push(
      `<w:sectPr><w:type w:val="${escapeXml(String(pStyle.yudaoSectionBreakType))}"/></w:sectPr>`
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

  const blocksXml: string[] = [];
  let cursor = 0;
  let tCursor = 0;
  let pCursor = 0;

  while (pCursor < paragraphs.length || tCursor < tables.length) {
    const nextTbl = tCursor < tables.length ? tables[tCursor] : null;
    const nextPara = pCursor < paragraphs.length ? paragraphs[pCursor] : null;

    if (nextTbl && (!nextPara || nextTbl.startIndex <= cursor || nextPara.startIndex >= nextTbl.startIndex)) {
      // Emit any leading text paragraph before table if needed
      while (pCursor < paragraphs.length && paragraphs[pCursor].startIndex < nextTbl.startIndex) {
        const p = paragraphs[pCursor++];
        const pPr = buildParagraphOpenPrXml(p, {
          isCodeBlockPara: isCodeSpan(cursor, p.startIndex),
          callout: findCalloutForSpan(cursor, p.startIndex),
          quote: findQuoteForSpan(cursor, p.startIndex),
        });
        const contentXml = serializeSpanToRunsAndSdtXml(body, cursor, p.startIndex, exportCtx);
        blocksXml.push(`<w:p>${pPr}${contentXml}</w:p>`);
        cursor = p.startIndex + 1;
      }

      // Advance pCursor past all cell paragraphs inside [nextTbl.startIndex, nextTbl.endIndex)
      while (pCursor < paragraphs.length && paragraphs[pCursor].startIndex < nextTbl.endIndex) {
        pCursor++;
      }

      // Serialize `<w:tbl>`
      const parsedRows = parseTableRowsInStream(stream, nextTbl.startIndex, nextTbl.endIndex);
      const tblDef = snapshot.tableSource?.[nextTbl.tableId];
      const hdrRowCount = resolveTableHeaderRowCount(snapshot, nextTbl.tableId);
      const colCount =
        tblDef?.tableColumns?.length || Math.max(1, ...parsedRows.map((r) => r.cells.length));
      const gridColsXml = Array.from({ length: colCount }, (_, cIdx) => {
        const wPt = tblDef?.tableColumns?.[cIdx]?.size?.width?.v ?? Math.floor(460 / colCount);
        return `<w:gridCol w:w="${Math.max(400, Math.round(wPt * 20))}"/>`;
      }).join('');

      const trXmlList = parsedRows.map((rSpan, rIdx) => {
        const rowDef = tblDef?.tableRows?.[rIdx];
        const trPrParts: string[] = [];
        if (rowDef?.repeatHeaderRow === BooleanNumber.TRUE || rIdx < hdrRowCount) {
          trPrParts.push('<w:tblHeader/>');
        }
        if (rowDef?.trHeight?.val?.v) {
          trPrParts.push(`<w:trHeight w:val="${Math.round(rowDef.trHeight.val.v * 20)}"/>`);
        }
        const trPrXml = trPrParts.length ? `<w:trPr>${trPrParts.join('')}</w:trPr>` : '';

        const tcXmlList: string[] = [];
        rSpan.cells.forEach((cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
          const master = findMergedMasterInTableRows(tblDef?.tableRows, rIdx, cIdx);
          if (master && cIdx > master.col) {
            return;
          }
          if (master && rIdx > master.row && cIdx === master.col) {
            const contPr: string[] = [];
            if (master.colSpan > 1) {
              contPr.push(`<w:gridSpan w:val="${master.colSpan}"/>`);
            }
            contPr.push('<w:vMerge/>');
            contPr.push(
              '<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/></w:tcBorders>'
            );
            tcXmlList.push(`<w:tc><w:tcPr>${contPr.join('')}</w:tcPr><w:p/></w:tc>`);
            return;
          }
          const tcPrParts: string[] = [];
          const colSpan = cellDef?.columnSpan ?? 1;
          const rowSpan = cellDef?.rowSpan ?? 1;
          if (colSpan > 1) {
            tcPrParts.push(`<w:gridSpan w:val="${colSpan}"/>`);
          }
          if (rowSpan > 1) {
            tcPrParts.push('<w:vMerge w:val="restart"/>');
          }
          const fillHex = normalizeHex6(cellDef?.backgroundColor?.rgb);
          if (fillHex) {
            tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${fillHex}"/>`);
          }
          tcPrParts.push(
            '<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/></w:tcBorders>'
          );
          const cellRunsXml = serializeSpanToRunsAndSdtXml(
            body,
            cSpan.contentStart,
            cSpan.textEndExclusive,
            exportCtx
          );
          tcXmlList.push(`<w:tc><w:tcPr>${tcPrParts.join('')}</w:tcPr><w:p>${cellRunsXml}</w:p></w:tc>`);
        });

        return `<w:tr>${trPrXml}${tcXmlList.join('')}</w:tr>`;
      });

      blocksXml.push(
        `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${gridColsXml}</w:tblGrid>${trXmlList.join('')}</w:tbl>`
      );

      cursor = nextTbl.endIndex;
      tCursor++;
      continue;
    }

    if (nextPara) {
      pCursor++;
      const spanStart = Math.max(cursor, 0);
      const pPr = buildParagraphOpenPrXml(nextPara, {
        isCodeBlockPara: isCodeSpan(spanStart, nextPara.startIndex),
        callout: findCalloutForSpan(spanStart, nextPara.startIndex),
        quote: findQuoteForSpan(spanStart, nextPara.startIndex),
      });
      const contentXml = serializeSpanToRunsAndSdtXml(
        body,
        spanStart,
        nextPara.startIndex,
        exportCtx
      );
      blocksXml.push(`<w:p>${pPr}${contentXml}</w:p>`);
      cursor = nextPara.startIndex + 1;
    }
  }

  return blocksXml.join('\n    ');
}

/**
 * Generates standard multi-part Word `.docx` binary bytes (`Uint8Array`) from a Univer `IDocumentData` snapshot,
 * preserving styles, numbering, headers/footers, inline images, tables (`gridSpan`, `vMerge`, `tblHeader`),
 * page breaks (`w:br w:type="page"`), document page setup, and `<w:sdt>` Structured Document Tags!
 */
export function exportDocxBytes(
  rawSnapshot: IDocumentData,
  data?: Record<string, unknown>
): Uint8Array {
  const snapshot = evaluateDocTableFormulas(
    data ? fillDatasetIntoDocSnapshot(rawSnapshot, data) : rawSnapshot
  );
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
  // Collect inline images & note customBlocks from `body.customBlocks` + `snapshot.drawings`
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

    const drawing = (snapshot.drawings as Record<string, any> | undefined)?.[block.blockId];
    const source = drawing?.source || drawing?.imageSource;
    if (typeof source === 'string' && source.startsWith('data:image/')) {
      const decoded = decodeDataUriImage(source);
      if (decoded) {
        const rId = `rIdImg${imgSeq}`;
        const mediaName = `media/image${imgSeq}.${decoded.ext}`;
        const wPt = drawing?.docTransform?.size?.width ?? 140;
        const hPt = drawing?.docTransform?.size?.height ?? 90;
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
          content: decoded.bytes,
        });
        imageExts.set(decoded.ext, decoded.mime);
        const baseDrawingXml = buildInlineImageDrawingXml(
          rId,
          imgSeq,
          wPt,
          hPt,
          block.blockId,
          drwTransform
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
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>`;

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
    const hdrBodyXml = serializeStoryBodyXml(snapshot, entry.body!);
    extraZipFiles.push({
      name: `word/${target}`,
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${hdrBodyXml}</w:hdr>`,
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
    const ftrBodyXml = serializeStoryBodyXml(snapshot, entry.body!);
    extraZipFiles.push({
      name: `word/${target}`,
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${ftrBodyXml}</w:ftr>`,
    });
  });

  // Optional header background image watermark (`printConfig.imageWatermarkDataUrl`)
  const wmDataUrl = exportMeta.printConfig?.imageWatermarkDataUrl;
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
        { wrapType: 'behindText' }
      );
      extraZipFiles.push({
        name: `word/${hdrWmTarget}`,
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p>${wmDrawingXml}</w:p></w:hdr>`,
      });
    }
  }

  const hasFirstPageHf =
    resolvedHeaders.some((h) => h.slot === 'first') ||
    resolvedFooters.some((f) => f.slot === 'first') ||
    docStyle?.useFirstPageHeaderFooter === BooleanNumber.TRUE;

  const hasEvenPageHf =
    resolvedHeaders.some((h) => h.slot === 'even') ||
    resolvedFooters.some((f) => f.slot === 'even') ||
    docStyle?.evenAndOddHeaders === BooleanNumber.TRUE;

  const wantAutoHyphenation = Boolean(exportMeta.printConfig?.autoHyphenation);
  const wantGutterAtTop = exportMeta.printConfig?.gutterPosition === 'top';

  if (hasEvenPageHf || wantAutoHyphenation || wantGutterAtTop) {
    relEntries.push({
      id: 'rIdSettings',
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
      target: 'settings.xml',
    });
    contentTypeOverrides += `\n  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`;
    const settingsInner = [
      hasEvenPageHf ? '  <w:evenAndOddHeaders/>' : '',
      wantAutoHyphenation ? '  <w:autoHyphenation/>' : '',
      wantGutterAtTop ? '  <w:gutterAtTop/>' : '',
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
  const liveSmartArtsArr = listLiveSmartArts(snapshot);
  const liveDocFields = listDocFields(snapshot);
  const liveCaptions = listDocCaptions(snapshot);
  const liveCitations = listDocCitations(snapshot);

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
      ctrl.conceptId ||
      ctrl.deletable !== undefined ||
      ctrl.cascaderOptions?.length ||
      ctrl.cascaderSeparator !== undefined
    ) {
      serializedSdtExtendedSpecs[ctrl.id] = {
        id: ctrl.id,
        tag: ctrl.tag,
        kind: ctrl.kind,
        ...(ctrl.conceptId ? { conceptId: ctrl.conceptId } : {}),
        ...(ctrl.deletable !== undefined ? { deletable: ctrl.deletable } : {}),
        ...(ctrl.cascaderOptions?.length ? { cascaderOptions: ctrl.cascaderOptions } : {}),
        ...(ctrl.cascaderSeparator !== undefined
          ? { cascaderSeparator: ctrl.cascaderSeparator }
          : {}),
        sdtValue: ctrl.showingPlaceholder ? '' : ctrl.value,
      };
    }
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
    Boolean(templateMeta.tableRepeatHeaders && Object.keys(templateMeta.tableRepeatHeaders).length > 0) ||
    Boolean(templateMeta.repeatingSections && Object.keys(templateMeta.repeatingSections).length > 0) ||
    Boolean(templateMeta.tocConfig) ||
    Boolean(templateMeta.imageTransforms && Object.keys(templateMeta.imageTransforms).length > 0) ||
    Boolean(templateMeta.printConfig && Object.keys(templateMeta.printConfig).length > 0) ||
    Boolean(templateMeta.columnGroupConfig) ||
    liveCaptions.length > 0 ||
    liveCitations.length > 0 ||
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
        latexFormulas: serializedLatexMap,
        docCharts: serializedChartMap,
        docShapes: serializedShapeMap,
        smartArts: serializedSmartArtMap,
        inlineFormulas: serializedInlineFmlMap,
        docFields: serializedFieldsMap,
        captions: liveCaptions,
        citationSources: liveCitations,
        buildingBlocks: templateMeta.buildingBlocks,
        imageTransforms: templateMeta.imageTransforms,
        printConfig: templateMeta.printConfig,
        columnGroupConfig: templateMeta.columnGroupConfig,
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
    callouts: liveCallouts,
    quotes: liveQuotes,
  });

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

  const pageW = Math.round((docStyle?.pageSize?.width ?? 595.28) * 20);
  const pageH = Math.round((docStyle?.pageSize?.height ?? 841.89) * 20);
  const orientAttr = pageW > pageH ? ' w:orient="landscape"' : '';
  const marTop = Math.round((docStyle?.marginTop ?? 56) * 20);
  const marBottom = Math.round((docStyle?.marginBottom ?? 56) * 20);
  const marLeft = Math.round((docStyle?.marginLeft ?? 64) * 20);
  const marRight = Math.round((docStyle?.marginRight ?? 64) * 20);
  const gutterTwips = Math.max(0, Math.round((templateMeta.printConfig?.gutterPt ?? 0) * 20));
  const gutterAttr = gutterTwips > 0 ? ` w:gutter="${gutterTwips}"` : '';

  let pgBordersXml = '';
  if (templateMeta.printConfig?.pageBorder) {
    const pb = templateMeta.printConfig.pageBorder;
    const bVal = pb.style === 'double' ? 'double' : 'single';
    const bSz = Math.max(2, Math.round((pb.widthPt || 1) * 8));
    const bSpace = Math.max(0, Math.round(pb.marginPt ?? 24));
    const bColor = normalizeHex6(pb.color) || '2C53F1';
    pgBordersXml = `\n      <w:pgBorders w:offsetFrom="page"><w:top w:val="${bVal}" w:sz="${bSz}" w:space="${bSpace}" w:color="${bColor}"/><w:left w:val="${bVal}" w:sz="${bSz}" w:space="${bSpace}" w:color="${bColor}"/><w:bottom w:val="${bVal}" w:sz="${bSz}" w:space="${bSpace}" w:color="${bColor}"/><w:right w:val="${bVal}" w:sz="${bSz}" w:space="${bSpace}" w:color="${bColor}"/></w:pgBorders>`;
  }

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

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w:body>
    ${bodyBlocksXml}
    <w:sectPr>
      ${sectHeaderFooterRefs}${titlePgXml}
      <w:pgSz w:w="${pageW}" w:h="${pageH}"${orientAttr}/>
      <w:pgMar w:top="${marTop}" w:right="${marRight}" w:bottom="${marBottom}" w:left="${marLeft}" w:header="720" w:footer="720"${gutterAttr}/>${pgBordersXml}${colsXml}
    </w:sectPr>
  </w:body>
</w:document>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei" w:cs="Times New Roman"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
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

  const numberingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`;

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
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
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

  return packStoreZip([
    { name: '[Content_Types].xml', content: contentTypesXml },
    { name: '_rels/.rels', content: rootRelsXml },
    { name: 'word/_rels/document.xml.rels', content: docRelsXml },
    { name: 'word/styles.xml', content: stylesXml },
    { name: 'word/numbering.xml', content: numberingXml },
    { name: 'word/document.xml', content: documentXml },
    ...extraZipFiles,
  ]);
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
  const inlineFormulaRanges = (body.customRanges ?? []).filter(
    (r) => (r.properties as any)?.yudaoBlockKind === 'inlineFormula'
  );
  const liveBookmarks = listDocBookmarks(snapshot);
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

  const renderSpanHtml = (spanStart: number, spanEnd: number): string => {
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

      const sdt = sdtRanges.find((r) => r.startIndex === cursor && r.endIndex < spanEnd);
      if (sdt) {
        const resolved = parseSdtRangeToResolved(body, sdt);
        const text = stream.slice(sdt.startIndex, sdt.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '');
        const hitRule = resolved?.matchedHighlight;
        const badgeStyle = computeSdtHtmlStyle(resolved);
        const riskAttr = hitRule && !fieldsOnly ? ` data-sdt-risk="${escapeXml(hitRule.keyword)}"` : '';
        const chromeAttr = resolved?.visualChrome
          ? ` data-sdt-chrome="${escapeXml(resolved.visualChrome)}"`
          : '';
        spans.push(
          `<span data-sdt-id="${escapeXml(sdt.rangeId)}" data-sdt-tag="${escapeXml(resolved?.tag || '')}" data-sdt-kind="${escapeXml(resolved?.kind || 'text')}"${chromeAttr}${riskAttr} style="${badgeStyle}">${escapeXml(text)}</span>`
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
        .filter((r) => r.startIndex > cursor && r.startIndex < spanEnd)
        .sort((a, b) => a.startIndex - b.startIndex)[0];
      const nextInlineFml = inlineFormulaRanges
        .filter((r) => r.startIndex > cursor && r.startIndex < spanEnd)
        .sort((a, b) => a.startIndex - b.startIndex)[0];
      const limit = Math.min(
        spanEnd,
        nextSdt ? nextSdt.startIndex : spanEnd,
        nextInlineFml ? nextInlineFml.startIndex : spanEnd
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
        if (baseStyle?.ff) styles.push(`font-family:'${escapeXml(baseStyle.ff)}',monospace`);
        if (baseStyle?.bl === 1) styles.push('font-weight:700');
        if (baseStyle?.it === 1) styles.push('font-style:italic');
        if (baseStyle?.ul?.s === 1 && !fieldsOnly) styles.push('text-decoration:underline');
        if (baseStyle?.fs) styles.push(`font-size:${baseStyle.fs}pt`);
        if (fieldsOnly && !curIsDynamic) {
          styles.push('color:transparent');
          styles.push('visibility:hidden');
          spans.push(
            `<span class="yudao-print-boilerplate" style="${styles.join(';')}">${escapeXml(chunk)}</span>`
          );
        } else {
          if (baseStyle?.cl?.rgb) styles.push(`color:${baseStyle.cl.rgb}`);
          if (baseStyle?.bg?.rgb && !fieldsOnly) styles.push(`background:${baseStyle.bg.rgb}`);
          spans.push(
            styles.length
              ? `<span style="${styles.join(';')}">${escapeXml(chunk)}</span>`
              : escapeXml(chunk)
          );
        }
      }
      cursor = endRun;
    }
    return spans.join('');
  };

  const isCodeBlockSpan = (pStart: number, pEnd: number): boolean =>
    Boolean(
      templateMeta.codeBlocks?.some((cb) => cb.endIndex > pStart && cb.startIndex <= pEnd)
    );

  const renderParaTagHtml = (p: any, pStart: number, pEnd: number, prefixHtml: string): string => {
    const align = p?.paragraphStyle?.horizontalAlign;
    const textAlign = align === 2 ? 'center' : align === 3 ? 'right' : 'left';
    const inner = renderSpanHtml(pStart, pEnd);
    if (!fieldsOnly) {
      const hitCallout = liveCallouts.find(
        (c) => c.startIndex !== undefined && c.endIndex !== undefined && c.startIndex >= pStart && c.endIndex < pEnd
      );
      if (hitCallout) {
        const bg = hitCallout.backgroundColor || '#F3F5FF';
        const bdr = hitCallout.borderColor || '#2C53F1';
        const tc = hitCallout.textColor || '#1B1C1F';
        return `<div class="yudao-doc-callout" data-callout-id="${escapeXml(hitCallout.id)}" data-callout-preset="${escapeXml(hitCallout.preset)}" style="margin:8pt 0;padding:8pt 12pt;background:${escapeXml(bg)};border:1px solid #D2DAFA;border-left:4px solid ${escapeXml(bdr)};border-radius:4px;color:${escapeXml(tc)};line-height:1.6;">${prefixHtml}${inner || '&nbsp;'}</div>`;
      }
      const hitQuote = liveQuotes.find(
        (q) => q.startIndex !== undefined && q.endIndex !== undefined && q.startIndex >= pStart && q.endIndex < pEnd
      );
      if (hitQuote) {
        const lineCol = hitQuote.lineColor || '#2C53F1';
        const tc = hitQuote.textColor || '#4E5565';
        return `<blockquote class="yudao-doc-quote" data-quote-id="${escapeXml(hitQuote.id)}" style="margin:8pt 0;padding:6pt 12pt;border-left:3px solid ${escapeXml(lineCol)};background:#F9FAFB;color:${escapeXml(tc)};font-style:italic;line-height:1.65;">${prefixHtml}${inner || '&nbsp;'}</blockquote>`;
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
    return `<p style="margin:0 0 8pt;line-height:1.65;text-align:${textAlign};${extraParaCss.join(';')}">${prefixHtml}${inner || '&nbsp;'}</p>`;
  };

  const htmlBlocks: string[] = [];
  let cursor = 0;
  let tIdx = 0;
  let pIdx = 0;
  let lineNo = 1;
  const renderLinePrefix = () =>
    printOptions?.showLineNumbers && !fieldsOnly
      ? `<span class="yudao-doc-lineno" style="display:inline-block;width:28px;margin-left:-34px;margin-right:6px;text-align:right;color:#94a3b8;font-size:8.5pt;font-family:monospace;user-select:none;">${lineNo++}</span>`
      : '';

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
        htmlBlocks.push(renderParaTagHtml(p, cursor, p.startIndex, renderLinePrefix()));
        cursor = p.startIndex + 1;
      }
      const tblFirstParaIdx = pIdx;
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.endIndex) {
        pIdx++;
      }
      syncAreaWrapper(paraAreaByIndex.get(tblFirstParaIdx));

      const parsedRows = parseTableRowsInStream(stream, nextTbl.startIndex, nextTbl.endIndex);
      const tblDef = snapshot.tableSource?.[nextTbl.tableId];
      const hdrCount = resolveTableHeaderRowCount(snapshot, nextTbl.tableId);
      const repeatHdr = hdrCount > 0;

      const renderTr = (rSpan: (typeof parsedRows)[number], rIndex: number, isHeader: boolean) => {
        const rowDef = tblDef?.tableRows?.[rIndex];
        const tag = isHeader ? 'th' : 'td';
        const cellsHtml = rSpan.cells
          .map((cSpan, cIdx) => {
            const cDef = rowDef?.tableCells?.[cIdx];
            const colspanAttr = (cDef?.columnSpan ?? 1) > 1 ? ` colspan="${cDef!.columnSpan}"` : '';
            const rowspanAttr = (cDef?.rowSpan ?? 1) > 1 ? ` rowspan="${cDef!.rowSpan}"` : '';
            const bg = fieldsOnly
              ? 'transparent'
              : cDef?.backgroundColor?.rgb || (isHeader ? '#f8fafc' : 'transparent');
            const borderCss = fieldsOnly ? '1px solid transparent' : '1px solid #cbd5e1';
            return `<${tag}${colspanAttr}${rowspanAttr} style="border:${borderCss};padding:6px 8px;background:${bg};font-size:10.5pt;">${renderSpanHtml(cSpan.contentStart, cSpan.textEndExclusive) || '&nbsp;'}</${tag}>`;
          })
          .join('');
        return `<tr>${cellsHtml}</tr>`;
      };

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
          `<table style="width:100%;border-collapse:collapse;margin:8pt 0 12pt;">${headHtml}${bodyHtml}</table>`
        );
      } else {
        const rowsHtml = parsedRows.map((r, i) => renderTr(r, i, false)).join('');
        htmlBlocks.push(
          `<table style="width:100%;border-collapse:collapse;margin:8pt 0 12pt;"><tbody>${rowsHtml}</tbody></table>`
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
      htmlBlocks.push(
        renderParaTagHtml(nextPara, Math.max(0, cursor), nextPara.startIndex, renderLinePrefix())
      );
      cursor = nextPara.startIndex + 1;
    }
  }
  syncAreaWrapper(undefined);

  const effPrintCfg: IDocPrintConfig = {
    ...(templateMeta.printConfig ?? {}),
    ...(printOptions ?? {}),
  };

  const textWmHtml =
    effPrintCfg.watermarkText && !fieldsOnly
      ? `<div style="position:fixed;inset:0;pointer-events:none;z-index:9;display:grid;grid-template-columns:repeat(3,1fr);gap:64px;padding:48px;opacity:0.10;">
        ${Array.from({ length: 12 })
          .map(
            () =>
              `<span style="transform:rotate(-28deg);font-size:20px;font-weight:700;color:#334155;white-space:nowrap;">${escapeXml(effPrintCfg.watermarkText!)}</span>`
          )
          .join('')}
      </div>`
      : '';

  const imageWmOpacity = Math.max(0.02, Math.min(1, effPrintCfg.imageWatermarkOpacity ?? 0.16));
  const imageWmHtml =
    effPrintCfg.imageWatermarkDataUrl && !fieldsOnly
      ? `<div class="yudao-doc-image-watermark" style="position:fixed;inset:0;pointer-events:none;z-index:8;display:flex;align-items:center;justify-content:center;opacity:${imageWmOpacity};">
        <img src="${escapeXml(effPrintCfg.imageWatermarkDataUrl)}" alt="Watermark" style="max-width:65%;max-height:65%;object-fit:contain;"/>
      </div>`
      : '';

  const watermarkHtml = `${imageWmHtml}${textWmHtml}`;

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

  const signatureHtml = printOptions?.signatureImageDataUrl
    ? `<div class="yudao-doc-signature" style="margin-top:18pt;display:flex;justify-content:flex-end;align-items:center;gap:12px;">
        <span style="font-size:10.5pt;color:${fieldsOnly ? 'transparent' : '#334155'};font-weight:600;">签署人手写签名：</span>
        <img src="${escapeXml(printOptions.signatureImageDataUrl)}" alt="手写签名" style="height:54px;max-width:180px;object-fit:contain;${fieldsOnly ? '' : 'border-bottom:1px solid #94a3b8;padding-bottom:2px;'}"/>
      </div>`
    : '';

  const redHeaderHtml =
    printOptions?.redHeaderTitle && !fieldsOnly
      ? `<div style="text-align:center;margin-bottom:18pt;">
        <div style="color:#dc2626;font-size:22pt;font-weight:800;letter-spacing:2px;font-family:'STZhongsong','SimSun',serif;">${escapeXml(printOptions.redHeaderTitle)}</div>
        <div style="margin-top:8pt;border-top:2.5px solid #dc2626;border-bottom:1px solid #dc2626;height:3px;"></div>
      </div>`
      : '';

  const footerHtml =
    printOptions?.showPageFooter !== false && !fieldsOnly
      ? `<div style="margin-top:24pt;padding-top:8pt;border-top:1px solid #e2e8f0;display:flex;justify-content:space-between;font-size:9.5pt;color:#64748b;">
          <span>文档标题：${escapeXml(snapshot.title || '标准合同文书')}</span>
          <span>A4 矢量排版输出</span>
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

  const bodyLeftPad = printOptions?.showLineNumbers && !fieldsOnly ? 'padding-left:36px;' : '';
  const bodyAttr = fieldsOnly ? ' data-print-fields-only="true"' : '';

  return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8">
  <title>${escapeXml(snapshot.title || 'Document')}</title>
  <style>
    @page { size: A4 portrait; margin: 18mm 20mm; }
    thead { display: table-header-group; }
    tr { break-inside: avoid; page-break-inside: avoid; }
    @media print { body { margin: 0 !important; max-width: none !important; } }
  </style>
</head>
<body${bodyAttr} style="position:relative;max-width:720px;margin:32px auto;${bodyLeftPad}font-family:'PingFang SC','Microsoft YaHei',sans-serif;color:#0f172a;">
${watermarkHtml}
${mainBadgeHtml}
${graffitiHtml}
${straddleSealHtml}
${redHeaderHtml}
${htmlBlocks.join('\n')}
${signatureHtml}
${footerHtml}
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
      if (typeof DecompressionStream === 'undefined') {
        throw new DocxImportError(
          'DECOMPRESSION_UNSUPPORTED',
          '当前浏览器环境不支持 DecompressionStream，无法在浏览器本地解压标准压缩 DOCX，请切换为「服务端处理」导入'
        );
      }
      try {
        const ds = new DecompressionStream('deflate-raw');
        const writer = ds.writable.getWriter();
        await writer.write(new Uint8Array(rawSlice));
        await writer.close();
        const decompressed = await new Response(ds.readable).arrayBuffer();
        out.set(name, new Uint8Array(decompressed));
      } catch (err: any) {
        throw new DocxImportError(
          'CORRUPT_ARCHIVE',
          `DOCX 压缩流解压失败 (${name}): ${err?.message || String(err)}`
        );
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

function parseRunStyleFromXml(rXml: string): ITextStyle | undefined {
  const rPrMatch = rXml.match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/);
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
  if (/<w:u(?:\s|\/|>)/.test(rPr) && !/<w:u\s[^>]*w:val="none"/.test(rPr)) {
    style.ul = { s: 1 };
    hasAny = true;
  }
  if (/<w:strike(?:\s|\/|>)/.test(rPr) && !/<w:strike\s[^>]*w:val="(?:0|false)"/.test(rPr)) {
    style.st = { s: 1 };
    hasAny = true;
  }
  const szMatch = rPr.match(/<w:sz\s[^>]*w:val="(\d+)"/);
  if (szMatch) {
    style.fs = Math.max(6, Math.round((Number(szMatch[1]) / 2) * 10) / 10);
    hasAny = true;
  }
  const fontMatch =
    rPr.match(/w:eastAsia="([^"]+)"/) || rPr.match(/w:ascii="([^"]+)"/);
  if (fontMatch) {
    style.ff = unescapeXml(fontMatch[1]);
    hasAny = true;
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

function parseParagraphXmlToBuilder(
  pXml: string,
  relsMap: Map<string, string>,
  entries: Map<string, Uint8Array>,
  collectedDrawings: Record<string, any>,
  inlineBlocksQueue: Array<{ blockId: string }>,
  warningsCounter: { floatingImages: number }
): IDocBuilderParagraphInput {
  const segments: IDocBuilderParagraphInput['segments'] = [];
  const pStyle: Record<string, unknown> = {};
  const jcMatch = pXml.match(/<w:jc\s[^>]*w:val="([^"]+)"/);
  if (jcMatch) {
    if (jcMatch[1] === 'center') pStyle.horizontalAlign = 2;
    else if (jcMatch[1] === 'right') pStyle.horizontalAlign = 3;
    else if (jcMatch[1] === 'both') pStyle.horizontalAlign = 4;
  }

  const pPrXml = pXml.match(/<w:pPr[\s>][\s\S]*?<\/w:pPr>/)?.[0] || '';
  const pBdrXml = pPrXml.match(/<w:pBdr[\s>][\s\S]*?<\/w:pBdr>/)?.[0] || '';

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

  // Parse `<w:tabs><w:tab w:val="..." w:leader="..." w:pos="..."/></w:tabs>`
  const tabsXml = pPrXml.match(/<w:tabs[\s>][\s\S]*?<\/w:tabs>/)?.[0] || '';
  if (tabsXml) {
    const parsedTabs: IDocTabStop[] = [];
    for (const tm of tabsXml.matchAll(/<w:tab\b([^>]*)\/?>/g)) {
      const attrs = tm[1] || '';
      const rawVal = (attrs.match(/w:val="([^"]+)"/)?.[1] || 'left').toLowerCase();
      const alignment: DocTabStopAlignment =
        rawVal === 'center' || rawVal === 'right' || rawVal === 'decimal' ? rawVal : 'left';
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

  // Parse paragraph-level `<w:sectPr><w:type w:val="..."/></w:sectPr>`
  const paraSectType = pPrXml.match(/<w:sectPr[\s>][\s\S]*?<w:type\s[^>]*w:val="([^"]+)"/)?.[1];
  if (
    paraSectType === 'nextPage' ||
    paraSectType === 'continuous' ||
    paraSectType === 'evenPage' ||
    paraSectType === 'oddPage'
  ) {
    pStyle.yudaoSectionBreakType = paraSectType as DocSectionBreakKind;
  }

  const tokenRegex =
    /<w:bookmarkStart\b[^>]*\/?>|<w:bookmarkEnd\b[^>]*\/?>|<w:fldSimple\b[^>]*>[\s\S]*?<\/w:fldSimple>|<w:sdt[\s>][\s\S]*?<\/w:sdt>|<w:ins[\s>][\s\S]*?<\/w:ins>|<w:del[\s>][\s\S]*?<\/w:del>|<w:r[\s>][\s\S]*?<\/w:r>/g;
  let tok: RegExpExecArray | null;
  let revSeq = 1;
  while ((tok = tokenRegex.exec(pXml)) !== null) {
    const chunk = tok[0];
    if (chunk.startsWith('<w:bookmarkStart')) {
      const bmId = chunk.match(/w:id="([^"]*)"/)?.[1] || '';
      const bmName = unescapeXml(chunk.match(/w:name="([^"]*)"/)?.[1] || '');
      if (bmId && bmName) {
        segments.push({ bookmarkStart: { wId: bmId, name: bmName } });
      }
      continue;
    }
    if (chunk.startsWith('<w:bookmarkEnd')) {
      const bmId = chunk.match(/w:id="([^"]*)"/)?.[1] || '';
      if (bmId) {
        segments.push({ bookmarkEnd: { wId: bmId } });
      }
      continue;
    }
    if (chunk.startsWith('<w:fldSimple')) {
      const instrRaw = unescapeXml(chunk.match(/w:instr="([^"]*)"/)?.[1] || 'PAGE').trim();
      const parsedInstr = parseFieldInstrString(instrRaw);
      const fldTexts = Array.from(chunk.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
        unescapeXml(m[1])
      );
      segments.push({
        docField: {
          fieldType: parsedInstr.fieldType,
          instructionArgs: parsedInstr.instructionArgs,
          instrText: instrRaw,
          value: fldTexts.join('') || '1',
        },
      });
      continue;
    }
    if (chunk.startsWith('<w:sdt')) {
      const aliasMatch = chunk.match(/<w:alias[^>]*w:val="([^"]*)"/);
      const tagMatch = chunk.match(/<w:tag[^>]*w:val="([^"]*)"/);
      const lockMatch = chunk.match(/<w:lock[^>]*w:val="([^"]*)"/);
      const xpathMatch = chunk.match(/<w:dataBinding[^>]*w:xpath="([^"]*)"/);
      const dateFmtMatch = chunk.match(/<w:dateFormat[^>]*w:val="([^"]*)"/);
      const isRepeatingSec = /<w15:repeatingSection[\s/>]/.test(chunk);
      const secTitleMatch = chunk.match(/<w15:sectionTitle[^>]*w:val="([^"]*)"/);
      const listItemMatches = Array.from(
        chunk.matchAll(/<w:listItem[^>]*w:displayText="([^"]*)"[^>]*w:value="([^"]*)"/g)
      );
      const textMatches = Array.from(chunk.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
        unescapeXml(m[1])
      );
      const valText = textMatches.join('');
      const hasCheckbox = valText.startsWith('☑') || valText.startsWith('☐') || /<w14:checkbox/.test(chunk);
      const kind = isRepeatingSec
        ? 'repeatingSection'
        : hasCheckbox
          ? 'checkbox'
          : listItemMatches.length > 0
            ? 'dropDownList'
            : dateFmtMatch
              ? 'date'
              : 'text';

      segments.push({
        sdt: {
          alias: unescapeXml(
            aliasMatch?.[1] || secTitleMatch?.[1] || tagMatch?.[1] || '控件'
          ),
          tag: unescapeXml(tagMatch?.[1] || 'sdt_field'),
          bindingPath: xpathMatch ? unescapeXml(xpathMatch[1]) : undefined,
          kind,
          lock: (lockMatch?.[1] as any) || 'sdtLocked',
          dateFormat: dateFmtMatch ? unescapeXml(dateFmtMatch[1]) : undefined,
          ...(isRepeatingSec ? { templateText: valText } : {}),
          listItems:
            listItemMatches.length > 0
              ? listItemMatches.map((m) => ({
                  displayText: unescapeXml(m[1]),
                  value: unescapeXml(m[2]),
                }))
              : undefined,
        },
        value: valText.startsWith('☑')
          ? true
          : valText.startsWith('☐')
            ? false
            : valText,
      });
    } else if (chunk.startsWith('<w:ins')) {
      const openTag = chunk.match(/^<w:ins\b[^>]*>/)?.[0] || '';
      const idAttr = openTag.match(/w:id="([^"]*)"/)?.[1] || String(revSeq++);
      const authorAttr = unescapeXml(openTag.match(/w:author="([^"]*)"/)?.[1] || '审阅人');
      const dateAttr = unescapeXml(openTag.match(/w:date="([^"]*)"/)?.[1] || new Date().toISOString());
      const insTexts = Array.from(chunk.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
        unescapeXml(m[1])
      );
      const insPlain = insTexts.join('');
      if (insPlain) {
        segments.push({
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
    } else if (chunk.startsWith('<w:del')) {
      const openTag = chunk.match(/^<w:del\b[^>]*>/)?.[0] || '';
      const idAttr = openTag.match(/w:id="([^"]*)"/)?.[1] || String(revSeq++);
      const authorAttr = unescapeXml(openTag.match(/w:author="([^"]*)"/)?.[1] || '审阅人');
      const dateAttr = unescapeXml(openTag.match(/w:date="([^"]*)"/)?.[1] || new Date().toISOString());
      const delTexts = Array.from(
        chunk.matchAll(/<w:(?:delText|t)(?=[\s>])[^>]*>([\s\S]*?)<\/w:(?:delText|t)>/g)
      ).map((m) => unescapeXml(m[1]));
      const delPlain = delTexts.join('');
      if (delPlain) {
        segments.push({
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
    } else {
      if (/<w:br\s[^>]*w:type="page"/.test(chunk)) {
        segments.push({ pageBreak: true });
      }
      if (/<w:tab(?:\s|\/|>)/.test(chunk)) {
        segments.push({ tab: true });
      }
      for (const fnMatch of chunk.matchAll(/<w:footnoteReference\b[^>]*w:id="([^"]+)"[^>]*\/?>/g)) {
        const fnId = fnMatch[1];
        if (Number(fnId) > 0 || (fnId !== '0' && fnId !== '-1')) {
          segments.push({
            noteRef: {
              noteId: `footnote_${fnId}`,
              noteType: 'footnote',
              label: `[${fnId}]`,
            },
          });
        }
      }
      for (const enMatch of chunk.matchAll(/<w:endnoteReference\b[^>]*w:id="([^"]+)"[^>]*\/?>/g)) {
        const enId = enMatch[1];
        if (Number(enId) > 0 || (enId !== '0' && enId !== '-1')) {
          segments.push({
            noteRef: {
              noteId: `endnote_${enId}`,
              noteType: 'endnote',
              label: `[e${enId}]`,
            },
          });
        }
      }
      if (/<w:drawing[\s>]/.test(chunk)) {
        if (/<wp:anchor[\s>]/.test(chunk)) {
          warningsCounter.floatingImages++;
        }
        const embedMatch = chunk.match(/r:embed="([^"]+)"/);
        if (embedMatch) {
          const targetRel = relsMap.get(embedMatch[1]);
          const zipKey = targetRel
            ? targetRel.startsWith('word/')
              ? targetRel
              : `word/${targetRel.replace(/^\.\//, '')}`
            : '';
          const imgBytes = zipKey ? entries.get(zipKey) : undefined;
          if (imgBytes) {
            const ext = (zipKey.split('.').pop() || 'png').toLowerCase();
            const mime =
              ext === 'jpg' || ext === 'jpeg'
                ? 'image/jpeg'
                : ext === 'svg'
                  ? 'image/svg+xml'
                  : `image/${ext}`;
            const docPrName = chunk.match(/<wp:docPr\s[^>]*name="([^"]+)"/)?.[1];
            const blockId =
              docPrName && !docPrName.startsWith('Picture_') && !docPrName.startsWith('Picture ')
                ? unescapeXml(docPrName)
                : `img_${generateRandomId(6)}`;
            const extMatch = chunk.match(/<wp:extent\s[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
            const wPt = extMatch ? Math.round(Number(extMatch[1]) / 12700) : 140;
            const hPt = extMatch ? Math.round(Number(extMatch[2]) / 12700) : 90;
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
            if (rotMatch) {
              parsedTransform.rotationDeg = Math.round((Number(rotMatch[1]) / 60000) * 100) / 100;
            }
            if (/<wp:wrapSquare[\s/>]/.test(chunk)) {
              parsedTransform.wrapType = 'square';
            } else if (/<wp:wrapTight[\s/>]/.test(chunk)) {
              parsedTransform.wrapType = 'tight';
            } else if (/<wp:anchor\b[^>]*behindDoc="1"/.test(chunk)) {
              parsedTransform.wrapType = 'behindText';
            } else if (/<wp:anchor[\s>]/.test(chunk) && /<wp:wrapNone[\s/>]/.test(chunk)) {
              parsedTransform.wrapType = 'inFrontOfText';
            } else if (Object.keys(parsedTransform).length > 0) {
              parsedTransform.wrapType = 'inline';
            }

            collectedDrawings[blockId] = {
              drawingId: blockId,
              drawingType: 0,
              source: `data:${mime};base64,${uint8ToBase64(imgBytes)}`,
              docTransform: {
                size: { width: wPt, height: hPt },
                ...(typeof parsedTransform.rotationDeg === 'number'
                  ? { angle: parsedTransform.rotationDeg }
                  : {}),
              },
              ...(Object.keys(parsedTransform).length > 0 ? { yudaoTransform: parsedTransform } : {}),
            };
            inlineBlocksQueue.push({ blockId });
            segments.push(DataStreamTreeTokenType.CUSTOM_BLOCK);
          }
        }
      }

      const textMatches = Array.from(chunk.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
        unescapeXml(m[1])
      );
      const plain = textMatches.join('');
      if (plain) {
        const style = parseRunStyleFromXml(chunk);
        segments.push(style ? { text: plain, style } : plain);
      }
    }
  }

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
    ...(Object.keys(pStyle).length > 0 ? { paragraphStyle: pStyle } : {}),
    ...(detectedCallout ? { callout: detectedCallout } : {}),
    ...(detectedQuote ? { quote: detectedQuote } : {}),
  };
}

/**
 * Extracts top-level `<w:p>` and `<w:tbl>` blocks in document order without flattening table cells into top-level paragraphs!
 */
function tokenizeBodyTopLevelBlocks(bodyXml: string): Array<{ tag: 'p' | 'tbl'; xml: string }> {
  const blocks: Array<{ tag: 'p' | 'tbl'; xml: string }> = [];
  const tagRe = /<\/?w:(p|tbl)(?=[\s/>])[^>]*>/g;
  let depthP = 0;
  let depthTbl = 0;
  let currentTag: 'p' | 'tbl' | null = null;
  let startIdx = -1;
  let m: RegExpExecArray | null;

  while ((m = tagRe.exec(bodyXml)) !== null) {
    const full = m[0];
    const name = m[1] as 'p' | 'tbl';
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
          else depthTbl = 1;
        }
      }
      continue;
    }

    if (isSelfClose) continue;
    if (name === 'p') {
      depthP += isClose ? -1 : 1;
    } else {
      depthTbl += isClose ? -1 : 1;
    }

    if (currentTag === 'p' && depthP === 0) {
      blocks.push({ tag: 'p', xml: bodyXml.slice(startIdx, m.index + full.length) });
      currentTag = null;
    } else if (currentTag === 'tbl' && depthTbl === 0) {
      blocks.push({ tag: 'tbl', xml: bodyXml.slice(startIdx, m.index + full.length) });
      currentTag = null;
    }
  }

  return blocks;
}

function scanUnsupportedDocxFeatures(xml: string, floatingImages: number): IDocImportWarning[] {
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
  check(/<w:commentRangeStart[\s/>]/g, 'UNSUPPORTED_COMMENT_TRACK', '批注');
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

  return warnings;
}

/**
 * Pure-frontend `.docx` parser returning both Univer `IDocumentData` and an explicit loss/warning manifest.
 * Throws `DocxImportError` instead of silently returning placeholder documents when archive/compression fails!
 */
export async function parseDocxBytesWithReport(
  bytes: Uint8Array,
  title = 'Imported Word Document'
): Promise<IDocxImportReport> {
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

  const bodyInnerMatch = xml.match(/<w:body[\s>]([\s\S]*?)<\/w:body>/);
  const bodyXml = bodyInnerMatch ? bodyInnerMatch[1] : xml;
  const rawBlocks = tokenizeBodyTopLevelBlocks(bodyXml);

  const collectedDrawings: Record<string, any> = {};
  const inlineBlocksQueue: Array<{ blockId: string }> = [];
  const warningsCounter = { floatingImages: 0 };
  const builderBlocks: DocBuilderBlockInput[] = [];

  for (const item of rawBlocks) {
    if (item.tag === 'p') {
      builderBlocks.push(
        parseParagraphXmlToBuilder(
          item.xml,
          relsMap,
          entries,
          collectedDrawings,
          inlineBlocksQueue,
          warningsCounter
        )
      );
    } else if (item.tag === 'tbl') {
      const colWidthsPt = Array.from(item.xml.matchAll(/<w:gridCol\s[^>]*w:w="(\d+)"/g)).map((m) =>
        Math.max(24, Math.round(Number(m[1]) / 20))
      );
      const trMatches = item.xml.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g) ?? [];
      let headerRowCount = 0;
      while (
        headerRowCount < trMatches.length &&
        /<w:tblHeader(?:\s|\/|>)/.test(trMatches[headerRowCount])
      ) {
        headerRowCount++;
      }
      const repeatHeaderRow = headerRowCount > 0;
      const rows: Array<Array<IDocBuilderTableCellInput>> = [];
      const activeVMerges = new Map<number, { startRow: number; colSpan: number }>();

      trMatches.forEach((trXml) => {
        const tcMatches = trXml.match(/<w:tc[\s>][\s\S]*?<\/w:tc>/g) ?? [];
        const rowIdx = rows.length;
        const rowCells: IDocBuilderTableCellInput[] = [];
        let gridCol = 0;

        for (const tcXml of tcMatches) {
          const spanMatch = tcXml.match(/<w:gridSpan\s[^>]*w:val="(\d+)"/);
          const colSpan = spanMatch ? Math.max(1, Number(spanMatch[1])) : 1;
          const vMergeTag = tcXml.match(/<w:vMerge\b([^>]*)\/?>/);
          const isVMergeRestart = Boolean(vMergeTag && /w:val="restart"/.test(vMergeTag[1] || ''));
          const isVMergeContinue = Boolean(vMergeTag && !isVMergeRestart);

          const shdMatch = tcXml.match(/<w:shd\s[^>]*w:fill="([0-9a-fA-F]{6})"/);
          const cellTexts = Array.from(tcXml.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g)).map((m) =>
            unescapeXml(m[1])
          );
          const firstRunMatch = tcXml.match(/<w:r[\s>][\s\S]*?<\/w:r>/);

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
            });
            for (let k = 1; k < colSpan; k++) {
              rowCells.push({ text: '', colSpan: 0, rowSpan: 0 });
            }
          } else {
            if (isVMergeRestart) {
              activeVMerges.set(gridCol, { startRow: rowIdx, colSpan });
            } else {
              activeVMerges.delete(gridCol);
            }
            rowCells.push({
              text: cellTexts.join(''),
              style: firstRunMatch ? parseRunStyleFromXml(firstRunMatch[0]) : undefined,
              colSpan,
              rowSpan: 1,
              backgroundRgb: shdMatch ? `#${shdMatch[1]}` : undefined,
            });
            for (let k = 1; k < colSpan; k++) {
              rowCells.push({ text: '', colSpan: 0, rowSpan: 1 });
            }
          }

          gridCol += colSpan;
        }

        if (rowCells.length > 0) {
          rows.push(rowCells);
        }
      });

      if (rows.length > 0) {
        builderBlocks.push({
          kind: 'table',
          columnWidthsPt: colWidthsPt.length > 0 ? colWidthsPt : undefined,
          repeatHeaderRow,
          headerRowCount,
          rows,
        });
      }
    }
  }

  // Page size & margins from `<w:sectPr>`
  const pgSzMatch = xml.match(/<w:pgSz\s[^>]*w:w="(\d+)"[^>]*w:h="(\d+)"/);
  const pageWidthPt = pgSzMatch ? Math.round((Number(pgSzMatch[1]) / 20) * 100) / 100 : 595.28;
  const pageHeightPt = pgSzMatch ? Math.round((Number(pgSzMatch[2]) / 20) * 100) / 100 : 841.89;

  const docData = buildStructuredDocData({
    title,
    blocks: builderBlocks.length > 0 ? builderBlocks : [{ segments: [''] }],
    pageWidthPt,
    pageHeightPt,
  });

  const pgMarMatch = xml.match(
    /<w:pgMar\s[^>]*w:top="(\d+)"[^>]*w:right="(\d+)"[^>]*w:bottom="(\d+)"[^>]*w:left="(\d+)"/
  );
  if (pgMarMatch && docData.documentStyle) {
    docData.documentStyle.marginTop = Math.round(Number(pgMarMatch[1]) / 20);
    docData.documentStyle.marginRight = Math.round(Number(pgMarMatch[2]) / 20);
    docData.documentStyle.marginBottom = Math.round(Number(pgMarMatch[3]) / 20);
    docData.documentStyle.marginLeft = Math.round(Number(pgMarMatch[4]) / 20);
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

  // Attach inline image customBlocks & drawings
  if (inlineBlocksQueue.length > 0 && docData.body) {
    const stream = docData.body.dataStream;
    const customBlocks: NonNullable<IDocumentBody['customBlocks']> = [];
    let qIdx = 0;
    for (let i = 0; i < stream.length && qIdx < inlineBlocksQueue.length; i++) {
      if (stream[i] === DataStreamTreeTokenType.CUSTOM_BLOCK) {
        customBlocks.push({
          startIndex: i,
          blockId: inlineBlocksQueue[qIdx++].blockId,
        });
      }
    }
    docData.body.customBlocks = customBlocks;
    docData.drawings = collectedDrawings;
    docData.drawingsOrder = Object.keys(collectedDrawings);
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
  const parseHfBodyFromZip = (rId: string, fallbackZipName: string): IDocumentBody | null => {
    const target = relsMap.get(rId);
    const key = target
      ? target.startsWith('word/')
        ? target
        : `word/${target.replace(/^\.\//, '')}`
      : fallbackZipName;
    const hfBytes = entries.get(key);
    if (!hfBytes) return null;
    const hfXml = decoder.decode(hfBytes);
    const pBlocks = tokenizeBodyTopLevelBlocks(hfXml).filter((b) => b.tag === 'p');
    const paras: IDocBuilderParagraphInput[] =
      pBlocks.length > 0
        ? pBlocks.map((pb) =>
            parseParagraphXmlToBuilder(pb.xml, relsMap, entries, {}, [], { floatingImages: 0 })
          )
        : [
            {
              segments: [
                Array.from(hfXml.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g))
                  .map((m) => unescapeXml(m[1]))
                  .join(''),
              ],
            },
          ];
    const hfDoc = buildStructuredDocData({ title: key, paragraphs: paras });
    return hfDoc.body ?? null;
  };

  const parsedHeaders: NonNullable<IDocumentData['headers']> = {};
  for (const hm of xml.matchAll(/<w:headerReference\b([^>]*)\/?>/g)) {
    const attrs = hm[1] || '';
    const rId = attrs.match(/r:id="([^"]+)"/)?.[1];
    if (!rId) continue;
    const rawType = (attrs.match(/w:type="([^"]+)"/)?.[1] || 'default').toLowerCase();
    const headerBody = parseHfBodyFromZip(rId, 'word/header1.xml');
    if (!headerBody) continue;
    if (rawType === 'first') {
      parsedHeaders.firstPageHeader = { headerId: 'firstPageHeader', body: headerBody };
      docData.documentStyle.firstPageHeaderId = 'firstPageHeader';
    } else if (rawType === 'even') {
      parsedHeaders.evenPageHeader = { headerId: 'evenPageHeader', body: headerBody };
      docData.documentStyle.evenPageHeaderId = 'evenPageHeader';
    } else {
      parsedHeaders.defaultHeader = { headerId: 'defaultHeader', body: headerBody };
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
    const footerBody = parseHfBodyFromZip(rId, 'word/footer1.xml');
    if (!footerBody) continue;
    if (rawType === 'first') {
      parsedFooters.firstPageFooter = { footerId: 'firstPageFooter', body: footerBody };
      docData.documentStyle.firstPageFooterId = 'firstPageFooter';
    } else if (rawType === 'even') {
      parsedFooters.evenPageFooter = { footerId: 'evenPageFooter', body: footerBody };
      docData.documentStyle.evenPageFooterId = 'evenPageFooter';
    } else {
      parsedFooters.defaultFooter = { footerId: 'defaultFooter', body: footerBody };
      docData.documentStyle.defaultFooterId = 'defaultFooter';
    }
  }
  if (Object.keys(parsedFooters).length > 0) {
    docData.footers = parsedFooters;
  }

  if (/<w:titlePg(?:\s|\/|>)/.test(xml) || docData.documentStyle.firstPageHeaderId || docData.documentStyle.firstPageFooterId) {
    docData.documentStyle.useFirstPageHeaderFooter = BooleanNumber.TRUE;
  }

  const settingsBytes = entries.get('word/settings.xml');
  const settingsXml = settingsBytes ? decoder.decode(settingsBytes) : '';
  if (
    /<w:evenAndOddHeaders(?:\s|\/|>)/.test(settingsXml) ||
    /<w:evenAndOddHeaders(?:\s|\/|>)/.test(xml) ||
    docData.documentStyle.evenPageHeaderId ||
    docData.documentStyle.evenPageFooterId
  ) {
    docData.documentStyle.evenAndOddHeaders = BooleanNumber.TRUE;
  }

  // Parse `<w:pgBorders>`, `<w:pgMar w:gutter="..."/>`, `<w:autoHyphenation/>`, `<w:gutterAtTop/>` from OOXML
  const parsedPrintCfg: IDocPrintConfig = {};
  const gutterAttrMatch = xml.match(/<w:pgMar\b[^>]*w:gutter="(\d+)"/);
  if (gutterAttrMatch && Number(gutterAttrMatch[1]) > 0) {
    parsedPrintCfg.gutterPt = Math.round((Number(gutterAttrMatch[1]) / 20) * 100) / 100;
    parsedPrintCfg.gutterPosition = /<w:gutterAtTop(?:\s|\/|>)/.test(settingsXml) ? 'top' : 'left';
  }
  if (/<w:autoHyphenation(?:\s|\/|>)/.test(settingsXml) && !/<w:autoHyphenation\s[^>]*w:val="(?:0|false)"/.test(settingsXml)) {
    parsedPrintCfg.autoHyphenation = true;
  }
  const pgBordersBlock = xml.match(/<w:pgBorders\b[\s\S]*?<\/w:pgBorders>/)?.[0] || '';
  if (pgBordersBlock) {
    const topEdge = pgBordersBlock.match(/<w:top\b([^>]*)\/?>/);
    if (topEdge) {
      const bAttrs = topEdge[1] || '';
      const rawVal = (bAttrs.match(/w:val="([^"]+)"/)?.[1] || 'single').toLowerCase();
      const sz = Number(bAttrs.match(/w:sz="(\d+)"/)?.[1] ?? 8);
      const sp = Number(bAttrs.match(/w:space="(\d+)"/)?.[1] ?? 24);
      const col = (bAttrs.match(/w:color="([0-9a-fA-F]{6})"/)?.[1] || '2C53F1').toUpperCase();
      parsedPrintCfg.pageBorder = {
        color: `#${col}`,
        widthPt: Math.max(0.5, Math.round((sz / 8) * 100) / 100),
        marginPt: sp,
        style: rawVal === 'double' ? 'double' : 'single',
      };
    }
  }

  // Collect XML-parsed imageTransforms & paragraph-level typography metadata
  const xmlImageTransforms: Record<string, IDocImageTransformSpec> = {};
  for (const [drwId, drwObj] of Object.entries(collectedDrawings)) {
    if (drwObj?.yudaoTransform) {
      xmlImageTransforms[drwId] = drwObj.yudaoTransform;
    }
  }
  const xmlParaBorders: Record<string, IDocParagraphBorderShadingSpec> = {};
  const xmlParaTabStops: Record<string, IDocTabStop[]> = {};
  const xmlParaPagination: Record<string, IDocParagraphPaginationSpec> = {};
  for (const p of docData.body?.paragraphs ?? []) {
    const ps = (p.paragraphStyle ?? {}) as Record<string, any>;
    if (p.paragraphId) {
      if (ps.yudaoBorderShading) xmlParaBorders[p.paragraphId] = ps.yudaoBorderShading;
      if (ps.yudaoTabStops) xmlParaTabStops[p.paragraphId] = ps.yudaoTabStops;
      if (ps.yudaoPagination) xmlParaPagination[p.paragraphId] = ps.yudaoPagination;
    }
  }

  if (
    Object.keys(parsedPrintCfg).length > 0 ||
    Object.keys(xmlImageTransforms).length > 0 ||
    Object.keys(xmlParaBorders).length > 0 ||
    Object.keys(xmlParaTabStops).length > 0 ||
    Object.keys(xmlParaPagination).length > 0
  ) {
    const baseMeta = readDocTemplateMetadataFromSnapshot(docData);
    writeDocTemplateMetadataToSnapshot(docData, {
      ...baseMeta,
      ...(Object.keys(parsedPrintCfg).length > 0
        ? { printConfig: { ...(baseMeta.printConfig ?? {}), ...parsedPrintCfg } }
        : {}),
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

        // Restore Batch 3 `sdtExtendedSpecs` (`kind: 'cascader'`, `conceptId`, `deletable`, `cascaderOptions`, `sdtValue`)
        if (extraMeta.sdtExtendedSpecs && docData.body?.customRanges) {
          const extSpecs = Object.values(extraMeta.sdtExtendedSpecs) as Array<any>;
          const usedIds = new Set<string>();
          docData.body.customRanges = docData.body.customRanges.map((r) => {
            if (r.rangeType !== CustomRangeType.SDT) return r;
            const rTag = (r.properties as any)?.tag;
            const hit = extSpecs.find(
              (es) => !usedIds.has(es.id) && (es.id === r.rangeId || (es.tag && es.tag === rTag))
            );
            if (!hit) return r;
            usedIds.add(hit.id);
            const rawText = docData.body!.dataStream
              .slice(r.startIndex, r.endIndex + 1)
              .replace(/[\r\n\u0000-\u001F]/g, '');
            const isPlaceholder =
              rawText.startsWith('▾') || rawText.startsWith('【请输入');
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
                ...(hit.sdtValue !== undefined ? { sdtValue: hit.sdtValue } : {}),
              },
            };
          });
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
        writeDocTemplateMetadataToSnapshot(docData, {
          ...curMeta,
          ...(extraMeta.medicalFormulas ? { medicalFormulas: extraMeta.medicalFormulas } : {}),
          ...(extraMeta.barcodeBlocks ? { barcodeBlocks: extraMeta.barcodeBlocks } : {}),
          ...(extraMeta.codeBlocks ? { codeBlocks: extraMeta.codeBlocks } : {}),
          ...(extraMeta.activeRole ? { activeRole: extraMeta.activeRole } : {}),
          ...(extraMeta.latexFormulas ? { latexFormulas: extraMeta.latexFormulas } : {}),
          ...(extraMeta.docShapes ? { docCharts: extraMeta.docCharts, docShapes: extraMeta.docShapes } : {}),
          ...(extraMeta.docCharts ? { docCharts: extraMeta.docCharts } : {}),
          ...(extraMeta.smartArts ? { smartArts: extraMeta.smartArts } : {}),
          ...(extraMeta.inlineFormulas ? { inlineFormulas: extraMeta.inlineFormulas } : {}),
          ...(extraMeta.docFields ? { docFields: extraMeta.docFields } : {}),
          ...(extraMeta.captions ? { captions: extraMeta.captions } : {}),
          ...(extraMeta.citationSources ? { citationSources: extraMeta.citationSources } : {}),
          ...(extraMeta.buildingBlocks ? { buildingBlocks: extraMeta.buildingBlocks } : {}),
          ...(extraMeta.imageTransforms ? { imageTransforms: { ...(curMeta.imageTransforms ?? {}), ...extraMeta.imageTransforms } } : {}),
          ...(extraMeta.printConfig ? { printConfig: { ...(curMeta.printConfig ?? {}), ...extraMeta.printConfig } } : {}),
          ...(extraMeta.columnGroupConfig ? { columnGroupConfig: extraMeta.columnGroupConfig } : {}),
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
          callouts: listDocCallouts(docData),
          quotes: listDocQuotes(docData),
          bookmarks: listDocBookmarks(docData),
        });
      }
    } catch {
      // Ignore malformed custom metadata part
    }
  }

  const warnings = scanUnsupportedDocxFeatures(xml, warningsCounter.floatingImages);
  return {
    documentData: docData,
    warnings,
  };
}

/**
 * Pure-frontend `.docx` parser returning Univer `IDocumentData`.
 * Throws `DocxImportError` on invalid archives or missing `DecompressionStream` (no silent fallback!).
 */
export async function parseDocxBytesToDocData(
  bytes: Uint8Array,
  title = 'Imported Word Document'
): Promise<IDocumentData> {
  const { documentData } = await parseDocxBytesWithReport(bytes, title);
  return documentData;
}
