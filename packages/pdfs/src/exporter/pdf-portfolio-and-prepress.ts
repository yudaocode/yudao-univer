import {
  cmyk,
  decodePDFRawStream,
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNumber,
  type PDFObject,
  PDFRawStream,
  PDFRef,
  PDFStream,
  PDFString,
  rgb,
  StandardFonts,
} from 'pdf-lib';
import {
  detectCJKCharacters,
  detectCJKInPdfTemplate,
} from '../diagnostics/pdf-template-doctor';
import {
  type IPdfDocumentData,
  type IPdfPageElement,
  type IPdfPageSize,
  mmToPt,
  normalizeImageCrop,
  PDF_PAGE_PRESETS,
  type PdfColorSpaceType,
  PdfElementType,
  ptToMm,
  resolvePdfCropBoxPt,
} from '../types/pdf-data';
import {
  isExifDimensionsSwapped,
  readJpegExifOrientation,
} from '../utils/pdf-schema-enhancements';

// ============================================================================
// ISO 32000-1 Section 12.3.5 PDF Portfolio (`/Collection`) Builder & Reader
// ============================================================================

export type PdfPortfolioViewMode = 'details' | 'tile' | 'hidden';

export interface IPdfPortfolioSchemaField {
  /** Dictionary key for the schema column (e.g. `'Category'`, `'Department'`) */
  key: string;
  /** Visible column header label in PDF Portfolio viewer */
  label: string;
  /** ISO 32000-1 Table 157 `/Subtype`: `'S'` (String), `'D'` (Date), `'N'` (Number), `'F'`, `'Desc'`, `'ModDate'`, `'Size'` */
  subtype?: 'S' | 'D' | 'N' | 'F' | 'Desc' | 'ModDate' | 'Size';
  /** 1-based column display order (`/O`) */
  order?: number;
  /** Initial column visibility (`/V`, default `true`) */
  visible?: boolean;
  /** Whether field is user-editable (`/E`, default `false`) */
  editable?: boolean;
}

export interface IPdfPortfolioFileEntry {
  /** File name inside the PDF Portfolio (e.g. `'contract.pdf'`, `'annex-ledger.xlsx'`) */
  name: string;
  /** Binary payload (`Uint8Array`, `ArrayBuffer`) or UTF-8 / Base64 Data URI string */
  data: Uint8Array | ArrayBuffer | string;
  /** MIME type (auto-inferred from file extension when omitted) */
  mimeType?: string;
  /** Optional file description stored in `/Filespec /Desc` and `/CI /Description` */
  description?: string;
  /** Optional file modification timestamp (`Date` or ISO-8601 string) */
  modifiedAt?: Date | string;
  /** Optional custom `/CI` collection item metadata values keyed by schema field key */
  fields?: Record<string, string | number>;
}

export interface IPdfPortfolioOptions {
  /** Cover PDF title (default `'PDF Portfolio'`) */
  title?: string;
  /** Optional subtitle displayed beneath the cover title */
  subtitle?: string;
  /** Optional document author metadata */
  author?: string;
  /** Portfolio creation timestamp (`Date` or ISO-8601 string, defaults to `new Date()`) */
  createdAt?: Date | string;
  /** Initial `/Collection /View` presentation mode: `'details'` (`/D`, default), `'tile'` (`/T`), or `'hidden'` (`/H`) */
  view?: PdfPortfolioViewMode;
  /** Optional `/Collection /D` initial embedded file key to select when opened */
  initialDocument?: string;
  /** Cover sheet page size (defaults to `PDF_PAGE_PRESETS.A4`) */
  pageSize?: IPdfPageSize;
  /** Optional custom `/Collection /Schema` column definitions */
  schemaFields?: IPdfPortfolioSchemaField[];
  /** Compress embedded file streams with FlateDecode (`true` by default) */
  compressStreams?: boolean;
}

export interface IPdfPortfolioExtractedEntry {
  name: string;
  description?: string;
  mimeType: string;
  size: number;
  data: Uint8Array;
  isPortfolio: boolean;
}

const EXTENSION_MIME_MAP: Record<string, string> = {
  pdf: 'application/pdf',
  json: 'application/json',
  csv: 'text/csv',
  txt: 'text/plain',
  md: 'text/markdown',
  html: 'text/html',
  htm: 'text/html',
  xml: 'application/xml',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  zip: 'application/zip',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};

/**
 * Infers an IANA MIME type from a file name extension (falling back to `'application/octet-stream'`).
 */
export function inferPortfolioMimeType(fileName: string): string {
  const clean = (fileName || '').trim();
  const dotIdx = clean.lastIndexOf('.');
  if (dotIdx < 0 || dotIdx === clean.length - 1) {
    return 'application/octet-stream';
  }
  const ext = clean.slice(dotIdx + 1).toLowerCase();
  return EXTENSION_MIME_MAP[ext] ?? 'application/octet-stream';
}

function base64ToUint8ArrayPure(base64Raw: string): Uint8Array {
  const clean = base64Raw.replace(/\s+/g, '');
  if (typeof Buffer !== 'undefined') {
    const buf = Buffer.from(clean, 'base64');
    return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength).slice();
  }
  const bin = atob(clean);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i) & 0xff;
  }
  return out;
}

function normalizePortfolioPayloadBytes(data: Uint8Array | ArrayBuffer | string): Uint8Array {
  if (data instanceof Uint8Array) {
    return new Uint8Array(data.buffer, data.byteOffset, data.byteLength).slice();
  }
  if (data instanceof ArrayBuffer) {
    return new Uint8Array(data).slice();
  }
  if (typeof data === 'string') {
    const dataUriMatch = /^data:[^;,]*;base64,(.*)$/s.exec(data);
    if (dataUriMatch) {
      return base64ToUint8ArrayPure(dataUriMatch[1]);
    }
    return new TextEncoder().encode(data);
  }
  return new Uint8Array(0);
}

function toSafeDate(input?: Date | string): Date {
  if (input instanceof Date && !Number.isNaN(input.getTime())) {
    return input;
  }
  if (typeof input === 'string' && input.trim()) {
    const parsed = new Date(input);
    if (!Number.isNaN(parsed.getTime())) {
      return parsed;
    }
  }
  return new Date();
}

function formatPdfAsn1Date(date: Date): string {
  const pad2 = (n: number) => String(n).padStart(2, '0');
  const yyyy = String(date.getUTCFullYear()).padStart(4, '0');
  const mm = pad2(date.getUTCMonth() + 1);
  const dd = pad2(date.getUTCDate());
  const hh = pad2(date.getUTCHours());
  const mi = pad2(date.getUTCMinutes());
  const ss = pad2(date.getUTCSeconds());
  return `D:${yyyy}${mm}${dd}${hh}${mi}${ss}Z`;
}

function formatHumanByteSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

/**
 * Ensures cover-page summary text is encodable in Standard 14 Helvetica (`WinAnsiEncoding`)
 * without throwing when filenames or descriptions contain CJK or emoji codepoints.
 * Full Unicode strings remain losslessly stored in `/UF`, `/Desc`, `/Names`, and `/Collection`.
 */
function toWinAnsiCoverSafe(raw: string, maxChars = 64): string {
  let out = '';
  for (const ch of String(raw ?? '')) {
    const cp = ch.codePointAt(0) ?? 0x3f;
    if (cp === 0x09 || cp === 0x0a || cp === 0x0d) {
      out += ' ';
    } else if (cp >= 0x20 && cp <= 0x7e) {
      out += ch;
    } else if (cp >= 0xa0 && cp <= 0xff) {
      out += ch;
    } else {
      out += `\\u${cp.toString(16).toUpperCase().padStart(4, '0')}`;
    }
    if (out.length >= maxChars) {
      return `${out.slice(0, Math.max(1, maxChars - 3))}...`;
    }
  }
  return out;
}

function viewModeToPdfName(view?: PdfPortfolioViewMode): PDFName {
  if (view === 'tile') return PDFName.of('T');
  if (view === 'hidden') return PDFName.of('H');
  return PDFName.of('D');
}

/**
 * Builds an ISO 32000-1 PDF Portfolio (`/Collection`) binary containing a formatted cover PDF
 * manifest sheet plus `/Catalog /Collection << /Type /Collection /View /D /Schema ... >>` and
 * `/Names << /EmbeddedFiles << /Names [...] >> >>` (`/Filespec` + `/EF << /F ... /UF ... >>` streams).
 */
export async function createPdfPortfolioBytes(
  entries: IPdfPortfolioFileEntry[],
  options?: IPdfPortfolioOptions
): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.create();
  const createdAtDate = toSafeDate(options?.createdAt);
  const createdIso = createdAtDate.toISOString();
  const title = (options?.title || 'PDF Portfolio').trim();
  const subtitle = (
    options?.subtitle ||
    'ISO 32000-1 PDF Portfolio (/Collection) Package — Open in a compliant PDF reader to browse embedded files.'
  ).trim();

  pdfDoc.setTitle(title);
  if (options?.author) {
    pdfDoc.setAuthor(options.author);
  }
  pdfDoc.setCreator('Univer PDFs Portfolio Engine');
  pdfDoc.setProducer('Univer PDFs');
  pdfDoc.setCreationDate(createdAtDate);
  pdfDoc.setModificationDate(createdAtDate);

  const pageSize = options?.pageSize ?? PDF_PAGE_PRESETS.A4;
  const pageW = Math.max(240, pageSize.width);
  const pageH = Math.max(240, pageSize.height);
  const helv = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const helvBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

  const normalized = (entries ?? []).map((entry, idx) => {
    const cleanName = (entry.name || `file-${idx + 1}.bin`).trim() || `file-${idx + 1}.bin`;
    const rawBytes = normalizePortfolioPayloadBytes(entry.data);
    const mimeType = (entry.mimeType || inferPortfolioMimeType(cleanName)).trim() || 'application/octet-stream';
    const modDate = toSafeDate(entry.modifiedAt ?? createdAtDate);
    return {
      originalIndex: idx,
      name: cleanName,
      description: entry.description,
      mimeType,
      bytes: rawBytes,
      size: rawBytes.byteLength,
      modDate,
      fields: entry.fields,
    };
  });

  const totalBytes = normalized.reduce((acc, item) => acc + item.size, 0);

  // 1. Render Cover Sheet Page(s) listing bundled files, sizes, descriptions, and creation timestamp
  const marginX = 40;
  const contentW = pageW - marginX * 2;
  const rowH = 22;
  const minBottomY = 48;

  let currentPage = pdfDoc.addPage([pageW, pageH]);
  let cursorY = pageH - 44;

  // Header Banner
  currentPage.drawRectangle({
    x: marginX,
    y: cursorY - 52,
    width: contentW,
    height: 56,
    color: rgb(0.11, 0.19, 0.42),
  });
  currentPage.drawText(toWinAnsiCoverSafe(title, 72), {
    x: marginX + 16,
    y: cursorY - 22,
    size: 16,
    font: helvBold,
    color: rgb(1, 1, 1),
  });
  currentPage.drawText(toWinAnsiCoverSafe(subtitle, 96), {
    x: marginX + 16,
    y: cursorY - 40,
    size: 8.5,
    font: helv,
    color: rgb(0.86, 0.9, 0.98),
  });
  cursorY -= 70;

  // Metadata Summary Strip
  currentPage.drawText(
    toWinAnsiCoverSafe(
      `Created: ${createdIso}   |   Files: ${normalized.length}   |   Total Size: ${formatHumanByteSize(totalBytes)} (${totalBytes} bytes)`,
      115
    ),
    {
      x: marginX,
      y: cursorY,
      size: 9,
      font: helv,
      color: rgb(0.28, 0.32, 0.39),
    }
  );
  cursorY -= 20;

  const drawTableHeader = (pg: ReturnType<typeof pdfDoc.addPage>, topY: number): number => {
    pg.drawRectangle({
      x: marginX,
      y: topY - rowH,
      width: contentW,
      height: rowH,
      color: rgb(0.94, 0.95, 0.97),
    });
    pg.drawText('#', { x: marginX + 8, y: topY - 15, size: 8.5, font: helvBold, color: rgb(0.12, 0.14, 0.18) });
    pg.drawText('File Name', {
      x: marginX + 30,
      y: topY - 15,
      size: 8.5,
      font: helvBold,
      color: rgb(0.12, 0.14, 0.18),
    });
    pg.drawText('MIME Type', {
      x: marginX + 205,
      y: topY - 15,
      size: 8.5,
      font: helvBold,
      color: rgb(0.12, 0.14, 0.18),
    });
    pg.drawText('Size', {
      x: marginX + 325,
      y: topY - 15,
      size: 8.5,
      font: helvBold,
      color: rgb(0.12, 0.14, 0.18),
    });
    pg.drawText('Description', {
      x: marginX + 390,
      y: topY - 15,
      size: 8.5,
      font: helvBold,
      color: rgb(0.12, 0.14, 0.18),
    });
    return topY - rowH;
  };

  cursorY = drawTableHeader(currentPage, cursorY);

  if (normalized.length === 0) {
    currentPage.drawText('No files bundled in this PDF Portfolio.', {
      x: marginX + 12,
      y: cursorY - 16,
      size: 9,
      font: helv,
      color: rgb(0.45, 0.48, 0.54),
    });
  } else {
    for (let idx = 0; idx < normalized.length; idx++) {
      if (cursorY - rowH < minBottomY) {
        currentPage = pdfDoc.addPage([pageW, pageH]);
        cursorY = drawTableHeader(currentPage, pageH - 44);
      }
      const item = normalized[idx];
      if (idx % 2 === 1) {
        currentPage.drawRectangle({
          x: marginX,
          y: cursorY - rowH,
          width: contentW,
          height: rowH,
          color: rgb(0.98, 0.985, 0.995),
        });
      }
      currentPage.drawLine({
        start: { x: marginX, y: cursorY - rowH },
        end: { x: marginX + contentW, y: cursorY - rowH },
        thickness: 0.4,
        color: rgb(0.88, 0.9, 0.93),
      });

      const textY = cursorY - 15;
      currentPage.drawText(String(idx + 1), {
        x: marginX + 8,
        y: textY,
        size: 8.5,
        font: helv,
        color: rgb(0.25, 0.28, 0.34),
      });
      currentPage.drawText(toWinAnsiCoverSafe(item.name, 30), {
        x: marginX + 30,
        y: textY,
        size: 8.5,
        font: helvBold,
        color: rgb(0.1, 0.12, 0.16),
      });
      currentPage.drawText(toWinAnsiCoverSafe(item.mimeType, 22), {
        x: marginX + 205,
        y: textY,
        size: 8,
        font: helv,
        color: rgb(0.3, 0.34, 0.4),
      });
      currentPage.drawText(formatHumanByteSize(item.size), {
        x: marginX + 325,
        y: textY,
        size: 8,
        font: helv,
        color: rgb(0.2, 0.24, 0.3),
      });
      currentPage.drawText(toWinAnsiCoverSafe(item.description || '-', 26), {
        x: marginX + 390,
        y: textY,
        size: 8,
        font: helv,
        color: rgb(0.3, 0.34, 0.4),
      });
      cursorY -= rowH;
    }
  }

  // 2. Build `/Names << /EmbeddedFiles << /Names [...] >> >>` with `/Filespec` + `/EF` streams
  const compressStreams = options?.compressStreams !== false;
  const usedTreeKeys = new Set<string>();
  const keyedSpecs: Array<{ treeKey: string; filespecRef: PDFRef }> = [];

  for (const item of normalized) {
    let treeKey = item.name;
    let suffix = 2;
    while (usedTreeKeys.has(treeKey)) {
      treeKey = `${item.name}#${suffix++}`;
    }
    usedTreeKeys.add(treeKey);

    const modPdfDate = formatPdfAsn1Date(item.modDate);
    const createdPdfDate = formatPdfAsn1Date(createdAtDate);
    const streamDict = {
      Type: 'EmbeddedFile',
      Subtype: PDFName.of(item.mimeType),
      Params: {
        Size: item.size,
        CreationDate: PDFString.of(createdPdfDate),
        ModDate: PDFString.of(modPdfDate),
      },
    };

    const efStream = compressStreams
      ? pdfDoc.context.flateStream(item.bytes, streamDict)
      : pdfDoc.context.stream(item.bytes, streamDict);
    const efRef = pdfDoc.context.register(efStream);

    const ciDictEntries: Record<string, PDFObject | string | number | boolean> = {
      Type: 'CollectionItem',
      FileName: PDFHexString.fromText(item.name),
      Size: item.size,
      Order: item.originalIndex,
      ModDate: PDFString.of(modPdfDate),
      ...(item.description !== undefined ? { Description: PDFHexString.fromText(item.description) } : {}),
    };
    if (item.fields) {
      for (const [fieldKey, fieldVal] of Object.entries(item.fields)) {
        ciDictEntries[fieldKey] =
          typeof fieldVal === 'number' ? fieldVal : PDFHexString.fromText(String(fieldVal));
      }
    }

    const asciiFallbackName = item.name.replace(/[^\x20-\x7E]/g, '_') || `file_${item.originalIndex + 1}.bin`;
    const filespecDict: Record<string, PDFObject | string | number | boolean | { F: PDFRef; UF: PDFRef }> = {
      Type: 'Filespec',
      F: PDFString.of(asciiFallbackName),
      UF: PDFHexString.fromText(item.name),
      AFRelationship: PDFName.of('Unspecified'),
      EF: {
        F: efRef,
        UF: efRef,
      },
      CI: pdfDoc.context.obj(ciDictEntries),
      ...(item.description !== undefined ? { Desc: PDFHexString.fromText(item.description) } : {}),
    };

    const filespecRef = pdfDoc.context.register(pdfDoc.context.obj(filespecDict));
    keyedSpecs.push({ treeKey, filespecRef });
  }

  // ISO 32000-1 Section 7.9.6 requires lexical ordering of keys in a Name Tree `/Names` array
  keyedSpecs.sort((a, b) => (a.treeKey < b.treeKey ? -1 : a.treeKey > b.treeKey ? 1 : 0));
  const namesArrayItems: Array<PDFHexString | PDFRef> = [];
  for (const entry of keyedSpecs) {
    namesArrayItems.push(PDFHexString.fromText(entry.treeKey), entry.filespecRef);
  }

  const efTreeRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Names: namesArrayItems,
    })
  );

  const existingNamesDict = pdfDoc.context.lookupMaybe(pdfDoc.catalog.get(PDFName.of('Names')), PDFDict);
  if (existingNamesDict) {
    existingNamesDict.set(PDFName.of('EmbeddedFiles'), efTreeRef);
  } else {
    pdfDoc.catalog.set(
      PDFName.of('Names'),
      pdfDoc.context.obj({
        EmbeddedFiles: efTreeRef,
      })
    );
  }

  // 3. Build Catalog `/Collection << /Type /Collection /View /D /Schema ... >>` (ISO 32000-1 Section 12.3.5)
  const defaultSchemaFields: IPdfPortfolioSchemaField[] = [
    { key: 'FileName', label: 'File Name', subtype: 'F', order: 1, visible: true, editable: false },
    { key: 'Description', label: 'Description', subtype: 'Desc', order: 2, visible: true, editable: true },
    { key: 'Size', label: 'Size', subtype: 'Size', order: 3, visible: true, editable: false },
    { key: 'ModDate', label: 'Modified', subtype: 'ModDate', order: 4, visible: true, editable: false },
    { key: 'Order', label: 'Order', subtype: 'N', order: 5, visible: false, editable: false },
  ];

  const mergedSchemaFields = options?.schemaFields?.length
    ? [...defaultSchemaFields, ...options.schemaFields]
    : defaultSchemaFields;

  const schemaDictObj: Record<string, PDFObject | string> = {
    Type: 'CollectionSchema',
  };
  mergedSchemaFields.forEach((field, idx) => {
    schemaDictObj[field.key] = pdfDoc.context.obj({
      Type: 'CollectionField',
      Subtype: PDFName.of(field.subtype || 'S'),
      N: PDFHexString.fromText(field.label),
      O: field.order ?? idx + 1,
      V: field.visible !== false,
      E: Boolean(field.editable),
    });
  });

  const schemaRef = pdfDoc.context.register(pdfDoc.context.obj(schemaDictObj));
  const collectionDictObj: Record<string, PDFObject | string> = {
    Type: 'Collection',
    View: viewModeToPdfName(options?.view),
    Schema: schemaRef,
    Sort: pdfDoc.context.obj({
      Type: 'CollectionSort',
      S: PDFName.of('Order'),
      A: true,
    }),
    ...(options?.initialDocument
      ? { D: PDFHexString.fromText(options.initialDocument) }
      : normalized.length > 0
        ? { D: PDFHexString.fromText(normalized[0].name) }
        : {}),
  };

  const collectionRef = pdfDoc.context.register(pdfDoc.context.obj(collectionDictObj));
  pdfDoc.catalog.set(PDFName.of('Collection'), collectionRef);
  pdfDoc.catalog.set(PDFName.of('PageMode'), PDFName.of('UseAttachments'));

  const saved = await pdfDoc.save({ useObjectStreams: false });
  return new Uint8Array(saved.buffer, saved.byteOffset, saved.byteLength).slice();
}

function decodePdfTextObject(obj: unknown): string | undefined {
  if (obj instanceof PDFHexString || obj instanceof PDFString) {
    return obj.decodeText();
  }
  return undefined;
}

function decodeStreamBytes(stream: PDFRawStream | PDFStream): Uint8Array {
  if (stream instanceof PDFRawStream) {
    const hasFilter = Boolean(stream.dict.get(PDFName.of('Filter')));
    if (hasFilter) {
      const decoded = decodePDFRawStream(stream).decode();
      return new Uint8Array(decoded.buffer, decoded.byteOffset, decoded.byteLength).slice();
    }
    const raw = stream.contents;
    return new Uint8Array(raw.buffer, raw.byteOffset, raw.byteLength).slice();
  }
  const raw = stream.getContents();
  return new Uint8Array(raw.buffer, raw.byteOffset, raw.byteLength).slice();
}

/**
 * Inspects `/Collection` + `/Names -> /EmbeddedFiles` on a PDF binary and extracts all bundled
 * files (`{ name, description, mimeType, size, data: Uint8Array, isPortfolio }[]`).
 */
export async function extractPdfPortfolioEntries(
  pdfBytes: Uint8Array
): Promise<IPdfPortfolioExtractedEntry[]> {
  const doc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const collectionDict = doc.context.lookupMaybe(doc.catalog.get(PDFName.of('Collection')), PDFDict);
  const isPortfolio = Boolean(collectionDict);

  const namesDict = doc.context.lookupMaybe(doc.catalog.get(PDFName.of('Names')), PDFDict);
  if (!namesDict) return [];
  const efRoot = doc.context.lookupMaybe(namesDict.get(PDFName.of('EmbeddedFiles')), PDFDict);
  if (!efRoot) return [];

  const collected: Array<{
    entry: IPdfPortfolioExtractedEntry;
    order: number | null;
    traversalIndex: number;
  }> = [];
  let traversalCounter = 0;

  const walkNameTreeNode = (node: PDFDict): void => {
    const namesArr = doc.context.lookupMaybe(node.get(PDFName.of('Names')), PDFArray);
    if (namesArr) {
      for (let i = 0; i + 1 < namesArr.size(); i += 2) {
        const keyObj = namesArr.get(i);
        const fsDict = doc.context.lookupMaybe(namesArr.get(i + 1), PDFDict);
        if (!fsDict) continue;

        const ciDict = doc.context.lookupMaybe(fsDict.get(PDFName.of('CI')), PDFDict);
        const name =
          decodePdfTextObject(fsDict.get(PDFName.of('UF'))) ??
          decodePdfTextObject(fsDict.get(PDFName.of('F'))) ??
          decodePdfTextObject(ciDict?.get(PDFName.of('FileName'))) ??
          decodePdfTextObject(keyObj) ??
          `attachment-${traversalCounter + 1}`;

        const description =
          decodePdfTextObject(fsDict.get(PDFName.of('Desc'))) ??
          decodePdfTextObject(ciDict?.get(PDFName.of('Description')));

        const efDict = doc.context.lookupMaybe(fsDict.get(PDFName.of('EF')), PDFDict);
        const streamEntry = efDict?.get(PDFName.of('UF')) ?? efDict?.get(PDFName.of('F'));
        const resolvedStream =
          streamEntry instanceof PDFRef ? doc.context.lookup(streamEntry) : streamEntry;
        if (!(resolvedStream instanceof PDFRawStream) && !(resolvedStream instanceof PDFStream)) {
          continue;
        }

        const data = decodeStreamBytes(resolvedStream);
        const subtypeObj = resolvedStream.dict.get(PDFName.of('Subtype'));
        const mimeType =
          subtypeObj instanceof PDFName && subtypeObj.decodeText()
            ? subtypeObj.decodeText()
            : inferPortfolioMimeType(name);

        const orderObj = ciDict?.get(PDFName.of('Order'));
        const explicitOrder = orderObj instanceof PDFNumber ? orderObj.asNumber() : null;

        collected.push({
          entry: {
            name,
            ...(description !== undefined ? { description } : {}),
            mimeType,
            size: data.byteLength,
            data,
            isPortfolio,
          },
          order: explicitOrder,
          traversalIndex: traversalCounter++,
        });
      }
    }

    const kidsArr = doc.context.lookupMaybe(node.get(PDFName.of('Kids')), PDFArray);
    if (kidsArr) {
      for (let k = 0; k < kidsArr.size(); k++) {
        const kidDict = doc.context.lookupMaybe(kidsArr.get(k), PDFDict);
        if (kidDict) {
          walkNameTreeNode(kidDict);
        }
      }
    }
  };

  walkNameTreeNode(efRoot);

  // Restore original insertion order when `/CI /Order` metadata is present
  if (collected.some((item) => item.order !== null)) {
    collected.sort((a, b) => {
      if (a.order !== null && b.order !== null) return a.order - b.order;
      if (a.order !== null) return -1;
      if (b.order !== null) return 1;
      return a.traversalIndex - b.traversalIndex;
    });
  }

  return collected.map((item) => item.entry);
}

// ============================================================================
// Print Prepress Preflight & PDF/X-1a:2001 Compliance Engine
// ============================================================================

export type PdfPreflightIssueCode =
  | 'IMAGE_LOW_DPI'
  | 'RGB_COLOR_IN_CMYK_WORKFLOW'
  | 'HAIRLINE_STROKE'
  | 'BLEED_SAFETY_MARGIN'
  | 'MISSING_TRIM_OR_BLEED_BOX'
  | 'UNEMBEDDED_CJK_FONT';

export interface IPdfPreflightIssue {
  code: PdfPreflightIssueCode;
  severity: 'error' | 'warning';
  message: string;
  pageIndex?: number;
  pageId?: string;
  elementId?: string;
  fieldName?: string;
  actualDpi?: number;
  minDpi?: number;
  strokeWidthPt?: number;
  minStrokeWidthPt?: number;
  colorValue?: string;
  marginDistancePt?: number;
  requiredSafetyMarginPt?: number;
}

export interface IPdfPreflightOptions {
  /** Minimum effective image DPI for print production (default `300`) */
  minDpi?: number;
  /** Minimum printable stroke/border width in PostScript points (default `0.25`) */
  minStrokeWidthPt?: number;
  /** Warn/error when RGB colors are used in a CMYK print workflow (`true` by default) */
  requireCmyk?: boolean;
  /** Treat RGB colors in CMYK workflow as `'error'` instead of `'warning'` (`false` by default) */
  strictCmyk?: boolean;
  /** Minimum safe inset margin from trim edge in millimeters for non-bleeding elements (default `3` mm) */
  safetyMarginMm?: number;
  /** Expected bleed extension beyond trim edge in millimeters for full-bleed elements (default `3` mm) */
  bleedMm?: number;
  /** Require explicit bleed/trim configuration on the document (`true` by default) */
  requireTrimAndBleed?: boolean;
  /** Optional list of embedded custom font family names registered by the host */
  embeddedFontFamilies?: string[];
  /** Optional CJK export rendering mode (`'standard-fallback' | 'custom-font' | 'subset-ttf' | 'cid-vector'`) */
  cjkTextMode?: string;
}

export interface IPdfPreflightReport {
  /** True when zero `'error'`-severity preflight issues were found */
  valid: boolean;
  /** True when zero preflight issues (neither errors nor warnings) were found */
  compliant: boolean;
  /** Alias for `compliant` */
  passed: boolean;
  /** Overall prepress readiness score (`0..100`) */
  score: number;
  /** Total pages inspected */
  pageCount: number;
  /** Whether CJK characters were detected in the document */
  hasCJKContent: boolean;
  /** Effective document color space (`'rgb'` | `'cmyk'`) */
  colorType: PdfColorSpaceType;
  /** All preflight issues ordered by detection sequence */
  issues: IPdfPreflightIssue[];
  /** Subset of `issues` with `severity === 'error'` */
  errors: IPdfPreflightIssue[];
  /** Subset of `issues` with `severity === 'warning'` */
  warnings: IPdfPreflightIssue[];
}

export interface IRasterImageDimensions {
  widthPx: number;
  heightPx: number;
  format: 'png' | 'jpeg' | 'gif' | 'bmp' | 'webp';
}

/**
 * Parses intrinsic pixel dimensions (`widthPx`, `heightPx`) directly from PNG, JPEG (EXIF-aware),
 * GIF, BMP, or WebP binary headers or `data:image/...;base64,...` Data URIs in pure TypeScript.
 */
export function inspectRasterImageDimensions(
  dataOrUri: Uint8Array | string
): IRasterImageDimensions | null {
  let bytes: Uint8Array;
  if (typeof dataOrUri === 'string') {
    const trimmed = dataOrUri.trim();
    if (!trimmed || trimmed.startsWith('data:image/svg')) {
      return null;
    }
    const commaIdx = trimmed.indexOf(',');
    if (trimmed.startsWith('data:')) {
      if (commaIdx < 0) return null;
      const meta = trimmed.slice(0, commaIdx).toLowerCase();
      if (!meta.includes(';base64')) return null;
      try {
        bytes = base64ToUint8ArrayPure(trimmed.slice(commaIdx + 1));
      } catch {
        return null;
      }
    } else {
      return null;
    }
  } else if (dataOrUri instanceof Uint8Array) {
    bytes = dataOrUri;
  } else {
    return null;
  }

  if (bytes.length < 10) return null;

  // 1. PNG (`89 50 4E 47 0D 0A 1A 0A` + `IHDR` at 12..15)
  if (
    bytes.length >= 24 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const widthPx = dv.getUint32(16, false);
    const heightPx = dv.getUint32(20, false);
    if (widthPx > 0 && heightPx > 0) {
      return { widthPx, heightPx, format: 'png' };
    }
  }

  // 2. JPEG (`FF D8` + SOFn markers)
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    let pos = 2;
    while (pos + 4 <= bytes.length) {
      if (bytes[pos] !== 0xff) {
        pos++;
        continue;
      }
      while (pos < bytes.length && bytes[pos] === 0xff) {
        pos++;
      }
      if (pos >= bytes.length) break;
      const marker = bytes[pos++];
      if (marker === 0xd9 || marker === 0xda) break; // EOI or SOS
      if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) continue;
      if (pos + 2 > bytes.length) break;
      const segLen = (bytes[pos] << 8) | bytes[pos + 1];
      if (segLen < 2 || pos + segLen > bytes.length) break;

      const isSof =
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf);
      if (isSof && segLen >= 7) {
        const rawH = (bytes[pos + 3] << 8) | bytes[pos + 4];
        const rawW = (bytes[pos + 5] << 8) | bytes[pos + 6];
        if (rawW > 0 && rawH > 0) {
          const exif = readJpegExifOrientation(bytes);
          const swapped = isExifDimensionsSwapped(exif);
          return {
            widthPx: swapped ? rawH : rawW,
            heightPx: swapped ? rawW : rawH,
            format: 'jpeg',
          };
        }
      }
      pos += segLen;
    }
  }

  // 3. GIF (`GIF87a` / `GIF89a`)
  if (
    bytes[0] === 0x47 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x38
  ) {
    const widthPx = bytes[6] | (bytes[7] << 8);
    const heightPx = bytes[8] | (bytes[9] << 8);
    if (widthPx > 0 && heightPx > 0) {
      return { widthPx, heightPx, format: 'gif' };
    }
  }

  // 4. BMP (`BM`)
  if (bytes.length >= 26 && bytes[0] === 0x42 && bytes[1] === 0x4d) {
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const widthPx = Math.abs(dv.getInt32(18, true));
    const heightPx = Math.abs(dv.getInt32(22, true));
    if (widthPx > 0 && heightPx > 0) {
      return { widthPx, heightPx, format: 'bmp' };
    }
  }

  // 5. WebP (`RIFF....WEBP`)
  if (
    bytes.length >= 30 &&
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    const chunkTag = String.fromCharCode(bytes[12], bytes[13], bytes[14], bytes[15]);
    if (chunkTag === 'VP8X') {
      const widthPx = 1 + (bytes[24] | (bytes[25] << 8) | (bytes[26] << 16));
      const heightPx = 1 + (bytes[27] | (bytes[28] << 8) | (bytes[29] << 16));
      return { widthPx, heightPx, format: 'webp' };
    }
    if (chunkTag === 'VP8 ' && bytes.length >= 30) {
      const widthPx = bytes[26] | ((bytes[27] & 0x3f) << 8);
      const heightPx = bytes[28] | ((bytes[29] & 0x3f) << 8);
      if (widthPx > 0 && heightPx > 0) return { widthPx, heightPx, format: 'webp' };
    }
    if (chunkTag === 'VP8L' && bytes.length >= 25) {
      const b0 = bytes[21];
      const b1 = bytes[22];
      const b2 = bytes[23];
      const b3 = bytes[24];
      const widthPx = 1 + (((b1 & 0x3f) << 8) | b0);
      const heightPx = 1 + (((b3 & 0x0f) << 10) | (b2 << 2) | ((b1 & 0xc0) >> 6));
      if (widthPx > 0 && heightPx > 0) return { widthPx, heightPx, format: 'webp' };
    }
  }

  return null;
}

function isRgbColorLiteral(raw?: string): boolean {
  if (!raw) return false;
  const norm = raw.trim().toLowerCase();
  if (!norm || norm === 'none' || norm === 'transparent' || norm === 'inherit') {
    return false;
  }
  if (norm.startsWith('cmyk(') || norm.startsWith('device-cmyk(')) {
    return false;
  }
  return true;
}

function collectElementColorLiterals(el: IPdfPageElement): string[] {
  const colors: Array<string | undefined> = [];
  if ('style' in el && el.style) {
    colors.push(el.style.color, el.style.backgroundColor, el.style.borderColor);
  }
  if (el.type === PdfElementType.TEXT && el.richSpans) {
    for (const sp of el.richSpans) {
      colors.push(sp.color, sp.backgroundColor);
    }
  } else if (el.type === PdfElementType.SHAPE || el.type === PdfElementType.ELLIPSE || el.type === PdfElementType.POLYGON) {
    colors.push(el.fillColor, el.strokeColor);
  } else if (el.type === PdfElementType.LINE || el.type === PdfElementType.INK) {
    colors.push(el.strokeColor);
  } else if (el.type === PdfElementType.CIRCLE_MARK) {
    colors.push(el.strokeColor);
  } else if (el.type === PdfElementType.IMAGE) {
    colors.push(el.borderColor);
  } else if (el.type === PdfElementType.TABLE) {
    colors.push(
      el.borderColor,
      el.stripedColor,
      el.zebraStripeColor,
      el.headerStyle?.color,
      el.headerStyle?.backgroundColor,
      el.bodyStyle?.color,
      el.bodyStyle?.backgroundColor
    );
    if (el.cellStyles) {
      for (const cs of Object.values(el.cellStyles)) {
        colors.push(cs.color, cs.backgroundColor, cs.borderColor);
      }
    }
  } else if (el.type === PdfElementType.QRCODE) {
    colors.push(el.foregroundColor, el.backgroundColor);
  } else if (el.type === PdfElementType.BARCODE) {
    colors.push(el.foregroundColor, el.barColor, el.textColor, el.backgroundColor);
  } else if (el.type === PdfElementType.DATE_TIME) {
    colors.push(el.color, el.backgroundColor);
  } else if (el.type === PdfElementType.STAMP) {
    colors.push(el.color);
  } else if (el.type === PdfElementType.SVG && el.svgContent) {
    const attrMatches = el.svgContent.matchAll(/\b(?:fill|stroke)\s*=\s*["']([^"']+)["']/gi);
    for (const m of attrMatches) {
      colors.push(m[1]);
    }
  }
  return colors.filter((c): c is string => Boolean(c && c.trim()));
}

function collectElementPositiveStrokeWidthsPt(el: IPdfPageElement): number[] {
  const widths: number[] = [];
  const pushIfPositive = (w: unknown, color?: string) => {
    if (color && (color.trim().toLowerCase() === 'none' || color.trim().toLowerCase() === 'transparent')) {
      return;
    }
    const n = Number(w);
    if (Number.isFinite(n) && n > 0) {
      widths.push(n);
    }
  };

  if ('style' in el && el.style?.borderWidth !== undefined) {
    pushIfPositive(el.style.borderWidth, el.style.borderColor);
  }

  switch (el.type) {
    case PdfElementType.SHAPE:
    case PdfElementType.LINE:
    case PdfElementType.ELLIPSE:
    case PdfElementType.POLYGON:
    case PdfElementType.INK:
      pushIfPositive(el.strokeWidth, el.strokeColor);
      break;
    case PdfElementType.CIRCLE_MARK:
      if (el.strokeWidthMm !== undefined) {
        pushIfPositive(mmToPt(el.strokeWidthMm), el.strokeColor);
      }
      break;
    case PdfElementType.IMAGE:
      pushIfPositive(el.borderWidth, el.borderColor);
      break;
    case PdfElementType.TABLE:
      pushIfPositive(el.borderWidth, el.borderColor);
      if (el.borderWidths) {
        pushIfPositive(el.borderWidths.top, el.borderColor);
        pushIfPositive(el.borderWidths.right, el.borderColor);
        pushIfPositive(el.borderWidths.bottom, el.borderColor);
        pushIfPositive(el.borderWidths.left, el.borderColor);
      }
      if (el.cellStyles) {
        for (const cs of Object.values(el.cellStyles)) {
          pushIfPositive(cs.borderWidth, cs.borderColor);
          if (cs.borderWidths) {
            pushIfPositive(cs.borderWidths.top, cs.borderColor);
            pushIfPositive(cs.borderWidths.right, cs.borderColor);
            pushIfPositive(cs.borderWidths.bottom, cs.borderColor);
            pushIfPositive(cs.borderWidths.left, cs.borderColor);
          }
        }
      }
      break;
    case PdfElementType.SVG:
      if (el.svgContent) {
        const swMatches = el.svgContent.matchAll(/\bstroke-width\s*=\s*["']([0-9.]+)(?:pt|px)?["']/gi);
        for (const m of swMatches) {
          pushIfPositive(Number(m[1]));
        }
      }
      break;
    default:
      break;
  }

  return widths;
}

function hasExplicitPrepressBoxConfig(unit: IPdfDocumentData): boolean {
  const meta = unit.metadata ?? {};
  const docMeta = unit.document.metadata ?? {};
  const prepressObj =
    meta.prepress && typeof meta.prepress === 'object'
      ? (meta.prepress as Record<string, unknown>)
      : null;

  if (
    typeof meta.bleedMm === 'number' ||
    typeof meta.bleedPt === 'number' ||
    Boolean(meta.bleedBox) ||
    Boolean(meta.trimBox) ||
    Boolean(meta.pdfXCompliant) ||
    typeof docMeta.bleedMm === 'number' ||
    Boolean(docMeta.trimBox) ||
    (prepressObj &&
      (typeof prepressObj.bleedMm === 'number' ||
        Boolean(prepressObj.trimBox) ||
        Boolean(prepressObj.bleedBox)))
  ) {
    return true;
  }

  for (const pid of unit.document.pageOrder) {
    const pg = unit.document.pages[pid] as unknown as Record<string, unknown> | undefined;
    if (pg && (pg.trimBox || pg.bleedBox || pg.cropBox)) {
      return true;
    }
  }
  return false;
}

/**
 * Inspects an `IPdfDocumentData` unit for commercial print prepress & PDF/X-1a readiness:
 * - `IMAGE_LOW_DPI`: raster images below `minDpi` (default `300` DPI)
 * - `RGB_COLOR_IN_CMYK_WORKFLOW`: RGB color definitions when CMYK prepress is required
 * - `HAIRLINE_STROKE`: ultra-thin strokes/borders `< 0.25pt`
 * - `BLEED_SAFETY_MARGIN`: elements inside the trim safety margin without extending to the bleed line
 * - `MISSING_TRIM_OR_BLEED_BOX`: missing prepress bleed/trim configuration
 * - `UNEMBEDDED_CJK_FONT`: CJK glyphs present without an embedded CJK font or CID vector font mode
 */
export function inspectPdfPreflight(
  unit: IPdfDocumentData,
  options?: IPdfPreflightOptions
): IPdfPreflightReport {
  const minDpi = options?.minDpi ?? 300;
  const minStrokeWidthPt = options?.minStrokeWidthPt ?? 0.25;
  const requireCmyk = options?.requireCmyk !== false;
  const cmykIssueSeverity: 'error' | 'warning' = options?.strictCmyk ? 'error' : 'warning';
  const safetyMarginMm = options?.safetyMarginMm ?? 3;
  const safetyMarginPt = mmToPt(safetyMarginMm);
  const configuredBleedMm =
    options?.bleedMm ??
    (typeof unit.metadata?.bleedMm === 'number' ? Number(unit.metadata.bleedMm) : 3);
  const requiredBleedPt = mmToPt(Math.max(0, configuredBleedMm));
  const requireTrimAndBleed = options?.requireTrimAndBleed !== false;

  const docColorType: PdfColorSpaceType =
    unit.metadata?.colorType === 'cmyk' || unit.document.metadata?.colorType === 'cmyk'
      ? 'cmyk'
      : 'rgb';

  const issues: IPdfPreflightIssue[] = [];
  const layersById = new Map((unit.layers ?? []).map((l) => [l.id, l]));

  // 1. Check document-level TrimBox / BleedBox configuration
  if (requireTrimAndBleed && !hasExplicitPrepressBoxConfig(unit)) {
    issues.push({
      code: 'MISSING_TRIM_OR_BLEED_BOX',
      severity: 'warning',
      message:
        'Document does not define explicit print TrimBox or BleedBox settings (e.g. metadata.bleedMm = 3).',
    });
  }

  // 2. Inspect elements page-by-page
  unit.document.pageOrder.forEach((pageId, pageIndex) => {
    const pageMeta = unit.document.pages[pageId];
    const pageSize = pageMeta?.pageSize ?? unit.document.pageSize;
    const cropRect = resolvePdfCropBoxPt(pageMeta?.cropBox);
    const trimLeft = cropRect ? cropRect.left : 0;
    const trimTop = cropRect ? cropRect.top : 0;
    const trimRight = cropRect ? cropRect.left + cropRect.width : pageSize.width;
    const trimBottom = cropRect ? cropRect.top + cropRect.height : pageSize.height;

    const map = unit.editState.elementsByPage[pageId] ?? {};
    const order = unit.editState.elementOrderByPage[pageId] ?? Object.keys(map);

    for (const elId of order) {
      const el = map[elId];
      if (!el || el.hidden) continue;
      if (el.layerId) {
        const layer = layersById.get(el.layerId);
        if (layer && layer.printable === false) continue;
      }

      const fieldLabel = el.name || el.formFieldName || el.fieldKey || el.bindingField || el.id;

      // 2a. Low-DPI Raster Image check (`IMAGE_LOW_DPI`)
      if (el.type === PdfElementType.IMAGE) {
        let src = el.src ?? '';
        if (el.resourceId && unit.resourceBindings?.[el.resourceId]) {
          src = unit.resourceBindings[el.resourceId].dataUri;
        }
        const parsedDims = src ? inspectRasterImageDimensions(src) : null;
        const metaW = Number(
          el.metadata?.widthPx ?? el.metadata?.naturalWidth ?? el.metadata?.pixelWidth ?? 0
        );
        const metaH = Number(
          el.metadata?.heightPx ?? el.metadata?.naturalHeight ?? el.metadata?.pixelHeight ?? 0
        );
        const intrinsicW = parsedDims?.widthPx || (metaW > 0 ? metaW : 0);
        const intrinsicH = parsedDims?.heightPx || (metaH > 0 ? metaH : 0);

        if (intrinsicW > 0 && intrinsicH > 0) {
          const crop = normalizeImageCrop(el.crop);
          const visiblePxW = intrinsicW * Math.max(0.05, 1 - crop.left - crop.right);
          const visiblePxH = intrinsicH * Math.max(0.05, 1 - crop.top - crop.bottom);
          const widthInches = Math.max(1, el.transform.width) / 72;
          const heightInches = Math.max(1, el.transform.height) / 72;
          const dpiX = visiblePxW / widthInches;
          const dpiY = visiblePxH / heightInches;
          const effectiveDpi = Math.round(Math.min(dpiX, dpiY) * 100) / 100;

          if (effectiveDpi < minDpi) {
            issues.push({
              code: 'IMAGE_LOW_DPI',
              severity: 'error',
              pageIndex,
              pageId,
              elementId: el.id,
              fieldName: fieldLabel,
              actualDpi: effectiveDpi,
              minDpi,
              message: `Image "${fieldLabel}" on page ${pageIndex + 1} has effective resolution ${effectiveDpi} DPI (minimum required: ${minDpi} DPI).`,
            });
          }
        }
      }

      // 2b. RGB color in CMYK prepress workflow (`RGB_COLOR_IN_CMYK_WORKFLOW`)
      if (requireCmyk) {
        const effectiveColorType: PdfColorSpaceType = el.colorType ?? docColorType;
        if (effectiveColorType !== 'cmyk') {
          const colorLiterals = collectElementColorLiterals(el);
          const rgbLiteral = colorLiterals.find((c) => isRgbColorLiteral(c));
          if (rgbLiteral) {
            issues.push({
              code: 'RGB_COLOR_IN_CMYK_WORKFLOW',
              severity: cmykIssueSeverity,
              pageIndex,
              pageId,
              elementId: el.id,
              fieldName: fieldLabel,
              colorValue: rgbLiteral,
              message: `Element "${fieldLabel}" on page ${pageIndex + 1} uses RGB color "${rgbLiteral}" in a CMYK print workflow (set colorType: "cmyk").`,
            });
          } else if (
            el.type === PdfElementType.TEXT ||
            el.type === PdfElementType.LIST ||
            el.type === PdfElementType.TABLE
          ) {
            issues.push({
              code: 'RGB_COLOR_IN_CMYK_WORKFLOW',
              severity: cmykIssueSeverity,
              pageIndex,
              pageId,
              elementId: el.id,
              fieldName: fieldLabel,
              colorValue: '#1B1C1F',
              message: `Element "${fieldLabel}" on page ${pageIndex + 1} defaults to DeviceRGB text rendering in a CMYK print workflow (set colorType: "cmyk").`,
            });
          }
        }
      }

      // 2c. Ultra-thin hairline strokes `< 0.25pt` (`HAIRLINE_STROKE`)
      const strokeWidths = collectElementPositiveStrokeWidthsPt(el);
      const hairlineWidth = strokeWidths.find((w) => w < minStrokeWidthPt);
      if (hairlineWidth !== undefined) {
        issues.push({
          code: 'HAIRLINE_STROKE',
          severity: 'warning',
          pageIndex,
          pageId,
          elementId: el.id,
          fieldName: fieldLabel,
          strokeWidthPt: Math.round(hairlineWidth * 1000) / 1000,
          minStrokeWidthPt,
          message: `Element "${fieldLabel}" on page ${pageIndex + 1} uses hairline stroke width ${hairlineWidth}pt (< ${minStrokeWidthPt}pt minimum for offset plates).`,
        });
      }

      // 2d. Trim / Bleed safety margin check (`BLEED_SAFETY_MARGIN`)
      const elLeft = el.transform.left;
      const elTop = el.transform.top;
      const elRight = el.transform.left + el.transform.width;
      const elBottom = el.transform.top + el.transform.height;

      const edgeDistances = [
        elLeft - trimLeft,
        elTop - trimTop,
        trimRight - elRight,
        trimBottom - elBottom,
      ];

      const isTextBearing =
        el.type === PdfElementType.TEXT ||
        el.type === PdfElementType.LIST ||
        el.type === PdfElementType.TABLE ||
        el.type === PdfElementType.QRCODE ||
        el.type === PdfElementType.BARCODE;

      let violatingDist: number | undefined;
      for (const dist of edgeDistances) {
        if (isTextBearing) {
          if (dist < safetyMarginPt) {
            violatingDist = violatingDist === undefined ? dist : Math.min(violatingDist, dist);
          }
        } else if (dist > -requiredBleedPt + 0.5 && dist < safetyMarginPt) {
          violatingDist = violatingDist === undefined ? dist : Math.min(violatingDist, dist);
        }
      }

      if (violatingDist !== undefined) {
        const roundedDist = Math.round(violatingDist * 100) / 100;
        issues.push({
          code: 'BLEED_SAFETY_MARGIN',
          severity: 'warning',
          pageIndex,
          pageId,
          elementId: el.id,
          fieldName: fieldLabel,
          marginDistancePt: roundedDist,
          requiredSafetyMarginPt: safetyMarginPt,
          message: `Element "${fieldLabel}" on page ${pageIndex + 1} sits ${ptToMm(roundedDist)}mm (${roundedDist}pt) from the trim edge — keep inside ${safetyMarginMm}mm safety margin or extend ${configuredBleedMm}mm past trim for full bleed.`,
        });
      }
    }
  });

  // 3. Unembedded CJK Font Check (`UNEMBEDDED_CJK_FONT`)
  const cjkTemplateReport = detectCJKInPdfTemplate(unit);
  let hasNativeSpanCjk = false;
  let firstNativeCjkPageIndex = 0;
  const suppressedSet = new Set(unit.editState.suppressedSourceIds ?? []);
  const spansByPage =
    unit.metadata?.nativeTextSpansByPage ?? unit.editState.nativeTextSpansByPage ?? {};
  unit.document.pageOrder.forEach((pid, pIdx) => {
    for (const sp of spansByPage[pid] ?? []) {
      if (sp.suppressed || suppressedSet.has(sp.id)) continue;
      if (detectCJKCharacters(sp.text).hasCJK) {
        if (!hasNativeSpanCjk) {
          hasNativeSpanCjk = true;
          firstNativeCjkPageIndex = pIdx;
        }
      }
    }
  });

  const hasCJKContent = cjkTemplateReport.hasCJK || hasNativeSpanCjk;
  if (hasCJKContent) {
    const effectiveCjkMode = String(
      options?.cjkTextMode ?? unit.metadata?.cjkTextMode ?? ''
    ).toLowerCase();
    const hasFontResourceBinding = Object.values(unit.resourceBindings ?? {}).some(
      (res) => res.type === 'font' && Boolean(res.dataUri)
    );
    const hasEmbeddedFamilies = Boolean(
      options?.embeddedFontFamilies && options.embeddedFontFamilies.length > 0
    );
    const hasMetadataCustomFont = Boolean(
      unit.metadata?.customFontBytes || unit.metadata?.embeddedFonts
    );
    const isCjkEmbedded =
      hasFontResourceBinding ||
      hasEmbeddedFamilies ||
      hasMetadataCustomFont ||
      effectiveCjkMode === 'cid-vector' ||
      effectiveCjkMode === 'custom-font' ||
      effectiveCjkMode === 'subset-ttf';

    if (!isCjkEmbedded) {
      if (cjkTemplateReport.affectedFields.length > 0) {
        for (const af of cjkTemplateReport.affectedFields) {
          issues.push({
            code: 'UNEMBEDDED_CJK_FONT',
            severity: 'error',
            pageIndex: af.pageIndex >= 0 ? af.pageIndex : 0,
            fieldName: af.fieldName,
            message: `Field "${af.fieldName}" contains CJK characters (${af.sampleChars.slice(0, 6).join('')}) without an embedded CJK font (PDF/X-1a requires 100% font embedding).`,
          });
        }
      } else {
        issues.push({
          code: 'UNEMBEDDED_CJK_FONT',
          severity: 'error',
          pageIndex: firstNativeCjkPageIndex,
          message:
            'Document contains CJK characters without an embedded CJK font resource (PDF/X-1a requires all fonts to be embedded).',
        });
      }
    }
  }

  const errors = issues.filter((i) => i.severity === 'error');
  const warnings = issues.filter((i) => i.severity === 'warning');
  const score = Math.max(0, 100 - errors.length * 20 - warnings.length * 8);

  return {
    valid: errors.length === 0,
    compliant: issues.length === 0,
    passed: issues.length === 0,
    score,
    pageCount: unit.document.pageOrder.length,
    hasCJKContent,
    colorType: docColorType,
    issues,
    errors,
    warnings,
  };
}

export interface IPdfPrintBoxRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface IPdfPrintProductionOptions {
  /** Bleed distance outside `/TrimBox` in millimeters on all 4 sides (default `3` mm) */
  bleedMm?: number;
  /** Explicit `/TrimBox` override in PostScript points (defaults to each page's finished box) */
  trimBox?: IPdfPrintBoxRect;
  /** Explicit `/ArtBox` override in PostScript points (defaults to `/TrimBox`) */
  artBox?: IPdfPrintBoxRect;
  /** Draw 100% CMYK registration corner crop/trim marks outside `/BleedBox` on every page (`false` by default) */
  drawTrimMarks?: boolean;
  /** Offset distance from `/TrimBox` corner to start of trim mark in millimeters (default `max(bleedMm, 3)`) */
  trimMarkOffsetMm?: number;
  /** Length of each corner printer trim mark line in millimeters (default `6` mm) */
  trimMarkLengthMm?: number;
  /** Stroke width of printer trim marks in PostScript points (default `0.3` pt) */
  trimMarkLineWidthPt?: number;
  /** Document title written to `/Info /Title` if missing (required by PDF/X-1a:2001) */
  title?: string;
  /** Whether page trapping has been performed (`false` -> `/Trapped /False` by default, `true` -> `/Trapped /True`) */
  trapped?: boolean;
  /** Standard CMYK OutputIntent condition identifier (default `'CGATS TR 001'`) */
  outputConditionIdentifier?: string;
  /** Human-readable CMYK output condition description */
  outputCondition?: string;
  /** ICC OutputIntent registry URI (default `'http://www.color.org'`) */
  registryName?: string;
  /** Optional raw 4-channel CMYK ICC destination profile stream bytes */
  iccProfileBytes?: Uint8Array;
}

export interface IPdfInspectedPrintProductionInfo {
  isPdfX1a: boolean;
  gtsPdfxVersion?: string;
  gtsPdfxConformance?: string;
  trapped?: string;
  outputIntentSubtype?: string;
  outputConditionIdentifier?: string;
  registryName?: string;
  pages: Array<{
    pageIndex: number;
    mediaBox: IPdfPrintBoxRect;
    bleedBox: IPdfPrintBoxRect;
    trimBox: IPdfPrintBoxRect;
    artBox: IPdfPrintBoxRect;
  }>;
}

function roundPt2(val: number): number {
  return Math.round(val * 100) / 100;
}

/**
 * Applies commercial print prepress page boxes (`/TrimBox`, `/BleedBox`, `/ArtBox`), `/Trapped /False`,
 * `/Info` `/GTS_PDFXVersion (PDF/X-1:2001)` & `/GTS_PDFXConformance (PDF/X-1a:2001)`, catalog
 * `/OutputIntents` (`/S /GTS_PDFX`, `/OutputConditionIdentifier (CGATS TR 001)`), and optional
 * 4-plate CMYK printer corner trim marks (`drawTrimMarks`) onto every page of a PDF binary.
 */
export async function applyPdfPrintBoxesAndPdfX(
  pdfBytes: Uint8Array,
  options?: IPdfPrintProductionOptions
): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const bleedMm = Math.max(0, options?.bleedMm ?? 3);
  const bleedPt = mmToPt(bleedMm);
  const drawTrimMarks = Boolean(options?.drawTrimMarks);
  const markOffsetPt = Math.max(bleedPt, mmToPt(options?.trimMarkOffsetMm ?? Math.max(bleedMm, 3)));
  const markLengthPt = mmToPt(Math.max(2, options?.trimMarkLengthMm ?? 6));
  const markLineWidthPt = Math.max(0.25, options?.trimMarkLineWidthPt ?? 0.3);
  const registrationCmyk = cmyk(1, 1, 1, 1);

  const pages = pdfDoc.getPages();
  for (const page of pages) {
    const origMedia = page.getMediaBox();
    const hasExplicitTrim = Boolean(page.node.get(PDFName.of('TrimBox')));
    const baseTrim = options?.trimBox
      ? { ...options.trimBox }
      : hasExplicitTrim
        ? page.getTrimBox()
        : { ...origMedia };

    const trimX = roundPt2(baseTrim.x);
    const trimY = roundPt2(baseTrim.y);
    const trimW = roundPt2(baseTrim.width);
    const trimH = roundPt2(baseTrim.height);

    const bleedX = roundPt2(trimX - bleedPt);
    const bleedY = roundPt2(trimY - bleedPt);
    const bleedW = roundPt2(trimW + bleedPt * 2);
    const bleedH = roundPt2(trimH + bleedPt * 2);

    const artRect = options?.artBox ?? { x: trimX, y: trimY, width: trimW, height: trimH };

    // Expand MediaBox (and CropBox if present) so BleedBox and slug printer trim marks lie strictly inside MediaBox
    const outerPadPt = drawTrimMarks
      ? markOffsetPt + markLengthPt + mmToPt(2)
      : bleedPt;
    const reqMinX = roundPt2(Math.min(origMedia.x, trimX - outerPadPt));
    const reqMinY = roundPt2(Math.min(origMedia.y, trimY - outerPadPt));
    const reqMaxX = roundPt2(Math.max(origMedia.x + origMedia.width, trimX + trimW + outerPadPt));
    const reqMaxY = roundPt2(Math.max(origMedia.y + origMedia.height, trimY + trimH + outerPadPt));

    page.setMediaBox(reqMinX, reqMinY, roundPt2(reqMaxX - reqMinX), roundPt2(reqMaxY - reqMinY));
    if (page.node.get(PDFName.of('CropBox'))) {
      page.setCropBox(reqMinX, reqMinY, roundPt2(reqMaxX - reqMinX), roundPt2(reqMaxY - reqMinY));
    }

    page.setTrimBox(trimX, trimY, trimW, trimH);
    page.setBleedBox(bleedX, bleedY, bleedW, bleedH);
    page.setArtBox(
      roundPt2(artRect.x),
      roundPt2(artRect.y),
      roundPt2(artRect.width),
      roundPt2(artRect.height)
    );

    if (drawTrimMarks) {
      const leftX = trimX;
      const rightX = trimX + trimW;
      const bottomY = trimY;
      const topY = trimY + trimH;

      const segments: Array<[{ x: number; y: number }, { x: number; y: number }]> = [
        // Bottom-left corner
        [
          { x: leftX - markOffsetPt - markLengthPt, y: bottomY },
          { x: leftX - markOffsetPt, y: bottomY },
        ],
        [
          { x: leftX, y: bottomY - markOffsetPt - markLengthPt },
          { x: leftX, y: bottomY - markOffsetPt },
        ],
        // Bottom-right corner
        [
          { x: rightX + markOffsetPt, y: bottomY },
          { x: rightX + markOffsetPt + markLengthPt, y: bottomY },
        ],
        [
          { x: rightX, y: bottomY - markOffsetPt - markLengthPt },
          { x: rightX, y: bottomY - markOffsetPt },
        ],
        // Top-left corner
        [
          { x: leftX - markOffsetPt - markLengthPt, y: topY },
          { x: leftX - markOffsetPt, y: topY },
        ],
        [
          { x: leftX, y: topY + markOffsetPt },
          { x: leftX, y: topY + markOffsetPt + markLengthPt },
        ],
        // Top-right corner
        [
          { x: rightX + markOffsetPt, y: topY },
          { x: rightX + markOffsetPt + markLengthPt, y: topY },
        ],
        [
          { x: rightX, y: topY + markOffsetPt },
          { x: rightX, y: topY + markOffsetPt + markLengthPt },
        ],
      ];

      for (const [start, end] of segments) {
        page.drawLine({
          start,
          end,
          thickness: markLineWidthPt,
          color: registrationCmyk,
        });
      }
    }
  }

  // Ensure Document `/Info` dictionary exists and carries required PDF/X-1a:2001 keys
  const now = new Date();
  pdfDoc.setModificationDate(now);
  if (!pdfDoc.getTitle()) {
    pdfDoc.setTitle(options?.title || 'Print Production PDF/X-1a Document');
  }

  let infoDict = pdfDoc.context.lookupMaybe(pdfDoc.context.trailerInfo.Info, PDFDict);
  if (!infoDict) {
    infoDict = pdfDoc.context.obj({});
    pdfDoc.context.trailerInfo.Info = pdfDoc.context.register(infoDict);
  }
  const trappedName = PDFName.of(options?.trapped === true ? 'True' : 'False');
  infoDict.set(PDFName.of('Trapped'), trappedName);
  infoDict.set(PDFName.of('GTS_PDFXVersion'), PDFString.of('PDF/X-1:2001'));
  infoDict.set(PDFName.of('GTS_PDFXConformance'), PDFString.of('PDF/X-1a:2001'));
  pdfDoc.catalog.set(PDFName.of('Trapped'), trappedName);

  // Build Catalog `/OutputIntents` with `/S /GTS_PDFX`
  const conditionId = options?.outputConditionIdentifier || 'CGATS TR 001';
  const conditionDesc =
    options?.outputCondition || 'CGATS TR 001 (SWOP) CMYK Coated Press Production';
  const registryUri = options?.registryName || 'http://www.color.org';

  let destProfileRef: PDFRef | undefined;
  if (options?.iccProfileBytes && options.iccProfileBytes.byteLength > 0) {
    const iccStream = pdfDoc.context.flateStream(options.iccProfileBytes, {
      N: 4,
      Alternate: PDFName.of('DeviceCMYK'),
    });
    destProfileRef = pdfDoc.context.register(iccStream);
  }

  const outputIntentDict = pdfDoc.context.obj({
    Type: 'OutputIntent',
    S: 'GTS_PDFX',
    OutputConditionIdentifier: PDFString.of(conditionId),
    OutputCondition: PDFString.of(conditionDesc),
    RegistryName: PDFString.of(registryUri),
    Info: PDFString.of(conditionDesc),
    ...(destProfileRef ? { DestOutputProfile: destProfileRef } : {}),
  });
  const outputIntentRef = pdfDoc.context.register(outputIntentDict);
  pdfDoc.catalog.set(PDFName.of('OutputIntents'), pdfDoc.context.obj([outputIntentRef]));

  const saved = await pdfDoc.save({ useObjectStreams: false });
  return new Uint8Array(saved.buffer, saved.byteOffset, saved.byteLength).slice();
}

/**
 * Inspects a PDF binary for PDF/X-1a:2001 metadata (`/GTS_PDFXVersion`, `/GTS_PDFXConformance`,
 * `/Trapped`), `/OutputIntents` (`/S /GTS_PDFX`), and per-page `/MediaBox`, `/BleedBox`, `/TrimBox`, `/ArtBox`.
 */
export async function inspectPdfPrintBoxesAndPdfX(
  pdfBytes: Uint8Array
): Promise<IPdfInspectedPrintProductionInfo> {
  const doc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const infoDict = doc.context.lookupMaybe(doc.context.trailerInfo.Info, PDFDict);

  const gtsPdfxVersion = decodePdfTextObject(infoDict?.get(PDFName.of('GTS_PDFXVersion')));
  const gtsPdfxConformance = decodePdfTextObject(infoDict?.get(PDFName.of('GTS_PDFXConformance')));
  const trappedObj =
    infoDict?.get(PDFName.of('Trapped')) ?? doc.catalog.get(PDFName.of('Trapped'));
  const trapped =
    trappedObj instanceof PDFName
      ? trappedObj.decodeText()
      : decodePdfTextObject(trappedObj);

  let outputIntentSubtype: string | undefined;
  let outputConditionIdentifier: string | undefined;
  let registryName: string | undefined;

  const outputIntentsArr = doc.context.lookupMaybe(
    doc.catalog.get(PDFName.of('OutputIntents')),
    PDFArray
  );
  if (outputIntentsArr && outputIntentsArr.size() > 0) {
    const firstIntent = doc.context.lookupMaybe(outputIntentsArr.get(0), PDFDict);
    if (firstIntent) {
      const sObj = firstIntent.get(PDFName.of('S'));
      if (sObj instanceof PDFName) {
        outputIntentSubtype = sObj.decodeText();
      }
      outputConditionIdentifier = decodePdfTextObject(
        firstIntent.get(PDFName.of('OutputConditionIdentifier'))
      );
      registryName = decodePdfTextObject(firstIntent.get(PDFName.of('RegistryName')));
    }
  }

  const pages = doc.getPages().map((page, pageIndex) => ({
    pageIndex,
    mediaBox: page.getMediaBox(),
    bleedBox: page.getBleedBox(),
    trimBox: page.getTrimBox(),
    artBox: page.getArtBox(),
  }));

  const isPdfX1a =
    gtsPdfxVersion === 'PDF/X-1:2001' &&
    gtsPdfxConformance === 'PDF/X-1a:2001' &&
    outputIntentSubtype === 'GTS_PDFX' &&
    trapped === 'False';

  return {
    isPdfX1a,
    gtsPdfxVersion,
    gtsPdfxConformance,
    trapped,
    outputIntentSubtype,
    outputConditionIdentifier,
    registryName,
    pages,
  };
}
