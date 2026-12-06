import { Tools } from '@univerjs/core';
import {
  appendBezierCurve,
  beginText,
  clip,
  closePath,
  cmyk,
  concatTransformationMatrix,
  degrees,
  drawObject,
  endPath,
  endText,
  moveText,
  moveTo,
  PDFArray,
  PDFBool,
  PDFCheckBox,
  PDFDict,
  PDFDocument,
  PDFDropdown,
  type PDFFont,
  PDFHexString,
  type PDFImage,
  PDFName,
  PDFNumber,
  PDFOperator,
  PDFOptionList,
  type PDFPage,
  PDFRadioGroup,
  PDFRawStream,
  PDFRef,
  PDFStream,
  PDFString,
  PDFTextField,
  popGraphicsState,
  pushGraphicsState,
  rectangle,
  rgb,
  rotateAndSkewTextDegreesAndTranslate,
  setCharacterSpacing,
  setFillingCmykColor,
  setFillingRgbColor,
  setFontAndSize,
  setLineWidth,
  setStrokingCmykColor,
  setStrokingRgbColor,
  showText,
  StandardFonts,
  stroke,
  TextAlignment,
} from 'pdf-lib';
import QRCode from 'qrcode';
import {
  fromPdfmeTemplate,
  type IPdfmeTemplate,
} from '../adapters/pdfme-adapter';
import {
  buildPdfReadingOrderTree,
  type IPdfStructureTagNode,
  isInteractiveFormElement,
  normalizePdfBcp47Lang,
  resolveHeadingLevelForText,
} from '../diagnostics/pdf-accessibility';
import {
  type IPdfAnnotationElement,
  type IPdfAttachment,
  type IPdfBarcodeElement,
  type IPdfBatesConfig,
  type IPdfBookmarkItem,
  type IPdfCheckboxElement,
  type IPdfCircleMarkElement,
  type IPdfDateTimeElement,
  type IPdfDynamicFontSizeConfig,
  type IPdfEllipseElement,
  type IPdfHeaderFooterConfig,
  type IPdfLayer,
  type IPdfLineElement,
  type IPdfListElement,
  type IPdfNativeTextSpan,
  type IPdfPageElement,
  type IPdfPageSize,
  type IPdfPolygonElement,
  type IPdfRadioGroupElement,
  type IPdfRedactionElement,
  type IPdfRichTextSpan,
  type IPdfSecurityConfig,
  type IPdfSelectElement,
  type IPdfSignatureElement,
  type IPdfSvgElement,
  type IPdfTableBorders,
  type IPdfTableBorderWidths,
  type IPdfTableCellStyle,
  type IPdfTableColumn,
  type IPdfTableElement,
  type IPdfTablePadding,
  type IPdfTableTheme,
  type IPdfTableThemePreset,
  type IPdfTextElement,
  type IPdfTextStyle,
  type IPdfUnitData,
  type IPdfWatermarkConfig,
  mmToPt,
  normalizeImageCrop,
  PDF_PAGE_PRESETS,
  type PdfBarcodeFormat,
  type PdfColorSpaceType,
  type PdfDynamicFontFitMode,
  PdfElementType,
  type PdfTableBorderStyle,
  ptToMm,
  resolvePdfCropBoxPt,
  resolvePolygonNormalizedPoints,
} from '../types/pdf-data';
import { extractSvgTextDescriptors } from './pdf-stamps';
import {
  computeCircleMarkBezierEllipse,
  computeDynamicLayoutSplitRanges,
  computeExifTransformMatrix,
  computeExpandedTextHeightPt,
  evaluateSafeTemplateExpression,
  formatPdfDateTimeValue,
  type IDynamicLayoutSplitRange,
  type IParsedPdfColor,
  type IPdfListPageChunk,
  isCircleMarkChecked,
  isExifDimensionsSwapped,
  mayBeJson,
  paginatePdfListItems,
  parseInlineMarkdownToSpans,
  parsePdfColorWithAlpha,
  parseSafeKeyValueRecord,
  type PdfExifOrientation,
  readJpegExifOrientation,
  resolveMultiVariableText,
  rgbToCmyk,
  safeLookupVariablePath,
  scanTemplateExpressionTokens,
  visitTemplateVariables,
  wrapPdfTextLines,
} from '../utils/pdf-schema-enhancements';
import {
  formatGs1HumanReadable,
} from './pdf-2d-barcodes';
import {
  computeBarcodeLayoutBox,
  encodeBarcodeByFormat,
  encodeNw7,
  normalizeBarcodeFormatType,
  renderBarcodeSvgDataUrlByFormat,
} from './pdf-barcode-encoder';
import {
  collectMissingGlyphsFromPdfUnit,
  collectUsedCodePointsFromPdfUnit,
  inspectTrueTypeFont,
  type IPdfMissingGlyphItem,
  type ISubsetFontResult,
  subsetTrueTypeFont,
} from './pdf-font-subsetter';
import {
  extractNativeTextSpansFromPdfBytes,
  mergePdfBytes,
  rectsIntersect,
  splitPdfBytes,
  stripPdfPageNativeTextInRects,
} from './pdf-native-text';
import {
  applyPdfSecurityToDocument,
  encryptPdfBytes,
  isPdfSecurityActive,
} from './pdf-security';
import {
  computeElementCenterTransformMatrix,
  computeImageFitPlacement,
  drawVectorSvgOnPdfPage,
  type IImageFitPlacement,
  parseSvgToVectorCommands,
  toPdfLibColor,
} from './pdf-svg-vector';

export {
  computeElementCenterTransformMatrix,
  computeImageFitPlacement,
  extractNativeTextSpansFromPdfBytes,
  type IImageFitPlacement,
  mergePdfBytes,
  parseSvgToVectorCommands,
  splitPdfBytes,
};

export type PdfCjkTextMode = 'raster-hd' | 'cid-vector' | 'subset-ttf';
export type PdfFontFallbackPolicy = 'error' | 'raster-hd' | 'cid-vector';
export type PdfMissingGlyphPolicy = 'error' | 'warn';
export type PdfTablePaginationMode = 'auto' | 'none';
export type PdfZebraParityMode = 'continuous' | 'chunk';
export type PdfFontFailureKind = 'network' | 'http' | 'integrity' | 'format' | 'empty';

export interface IPdfFontSource {
  /** Optional font family label (used in diagnostics and optional family matching) */
  family?: string;
  /** Font weight ('normal' default, or 'bold' for dedicated bold glyph embedding) */
  weight?: 'normal' | 'bold';
  /** Raw TrueType (.ttf) font bytes supplied by host */
  bytes?: Uint8Array | ArrayBuffer;
  /** Same-origin or CDN URL to a TrueType (.ttf) font file hosted by host */
  url?: string;
  /** Optional SRI digest ('sha256-...', 'sha384-...', or 'sha512-...') verified before parsing */
  integrity?: string;
  /** Optional fetch credentials mode ('omit' | 'same-origin' | 'include') forwarded when fetching `url` */
  credentials?: RequestCredentials;
  /** Optional custom `fetch` init options (e.g. auth headers, mode, cache) merged when fetching `url` */
  fetchInit?: RequestInit;
}

export interface IPdfFailedFontEntry {
  index: number;
  family?: string;
  weight?: 'normal' | 'bold';
  url?: string;
  kind: PdfFontFailureKind;
  status?: number;
  reason: string;
}

export interface IPdfRenderWarning {
  code: 'FONT_FALLBACK_ACTIVATED' | 'MISSING_GLYPH' | 'TABLE_OVERFLOW';
  message: string;
  pageId?: string;
  elementId?: string;
  details?: Record<string, unknown>;
}

export class PdfRenderError extends Error {
  readonly code: 'FONT_UNAVAILABLE' | 'MISSING_GLYPH';
  readonly failedFonts?: IPdfFailedFontEntry[];
  readonly missingGlyphs?: IPdfMissingGlyphItem[];

  constructor(
    code: 'FONT_UNAVAILABLE' | 'MISSING_GLYPH',
    message: string,
    extra?: { failedFonts?: IPdfFailedFontEntry[]; missingGlyphs?: IPdfMissingGlyphItem[] }
  ) {
    super(message);
    this.name = 'PdfRenderError';
    this.code = code;
    if (extra?.failedFonts) this.failedFonts = extra.failedFonts;
    if (extra?.missingGlyphs) this.missingGlyphs = extra.missingGlyphs;
  }
}

export interface IPdfBrowserRenderOptions {
  /** Default: 'raster-hd' when omitted and no `fonts` are supplied; defaults to 'subset-ttf' when `fonts` is non-empty */
  cjkTextMode?: PdfCjkTextMode;
  /** Host-provided TrueType fonts tried in array order (never written into snapshot) */
  fonts?: IPdfFontSource[];
  /**
   * Action when `subset-ttf` is requested or `fonts` are provided and all candidate fonts fail:
   * - `'error'` (default): throw `PdfRenderError('FONT_UNAVAILABLE', ...)` naming failed font(s)
   * - `'raster-hd' | 'cid-vector'`: explicitly fall back and emit `FONT_FALLBACK_ACTIVATED` via `onWarning`
   */
  fallback?: PdfFontFallbackPolicy;
  /**
   * Action when embedded subset TrueType font lacks glyphs present in the document:
   * - `'error'` (default when `fonts` is explicitly provided): throw `PdfRenderError('MISSING_GLYPH', ...)`
   * - `'warn'` (default when `fonts` is omitted): emit `MISSING_GLYPH` warning with `pageId`, `elementId`, `chars`, `codePoints`
   */
  missingGlyph?: PdfMissingGlyphPolicy;
  /** Structured diagnostic warning callback */
  onWarning?: (warning: IPdfRenderWarning) => void;
  /** Table overflow pagination mode (`'auto'` default, or `'none'` to keep 1 page and emit `TABLE_OVERFLOW`) */
  tablePagination?: PdfTablePaginationMode;
  /** Whether paginated tables repeat their header row on continuation pages (`true` default) */
  repeatHeader?: boolean;
  /** Zebra stripe parity across continuation pages (`'continuous'` default or `'chunk'`) */
  zebraParity?: PdfZebraParityMode;
  /** Optional deterministic creation/modification timestamp for reproducible byte output */
  creationDate?: Date | string;
}

export const DEFAULT_PDF_CJK_FONT_PACKAGE = '@yudaocode/univer-pdf-fonts';
export const DEFAULT_PDF_CJK_FONT_VERSION = '1.0.0';
export const DEFAULT_PDF_CJK_FONT_FAMILY = 'Noto Sans SC';

export const DEFAULT_PDF_CJK_FONT_FILES = Object.freeze({
  normal: Object.freeze({
    file: 'NotoSansSC-Regular.ttf',
    family: DEFAULT_PDF_CJK_FONT_FAMILY,
    weight: 'normal' as const,
    integrity: 'sha384-WYgE+CQjxrXCFCynsUOYE86llni41IspZsiH2huo8yxlgR2GKNE5fzeurmHXRfIe',
  }),
  bold: Object.freeze({
    file: 'NotoSansSC-Bold.ttf',
    family: DEFAULT_PDF_CJK_FONT_FAMILY,
    weight: 'bold' as const,
    integrity: 'sha384-jI+dGvcJGGgO8RayO+x2LHDI85inVoe36tfbBKtSD6SQ0A8VKi5s+0lG+of4qB6j',
  }),
});

export interface IPdfCjkFontSourcesOptions {
  /** Fixed version of `@yudaocode/univer-pdf-fonts` when using the default CDN path (default `'1.0.0'`) */
  version?: string;
  /**
   * Custom base URL directory containing `NotoSansSC-Regular.ttf` / `NotoSansSC-Bold.ttf`
   * (defaults to `'https://cdn.jsdmirror.com/npm/@yudaocode/univer-pdf-fonts@${version}/fonts'`).
   */
  baseUrl?: string;
  /**
   * Font weights to generate `IPdfFontSource` entries for:
   * - `'normal'` / `['normal']` (default: Regular only)
   * - `'bold'` / `['bold']` (Bold only)
   * - `'both'` / `['normal', 'bold']` (both Regular and Bold)
   */
  weights?: Array<'normal' | 'bold'> | 'normal' | 'bold' | 'both';
  /** Font family label recorded on each `IPdfFontSource` (default `'Noto Sans SC'`) */
  family?: string;
  /**
   * Subresource integrity behavior:
   * - `true` (default when `version` matches `'1.0.0'`): attaches built-in `sha384` hashes
   * - `false`: omits `integrity`
   * - `{ normal?: string; bold?: string }`: attaches custom integrity hashes per weight
   */
  integrity?: boolean | Partial<Record<'normal' | 'bold', string>>;
  /** Optional `RequestCredentials` forwarded to each generated `IPdfFontSource` for authenticated endpoints */
  credentials?: RequestCredentials;
  /** Optional `RequestInit` forwarded to each generated `IPdfFontSource` for custom headers/options */
  fetchInit?: RequestInit;
}

/**
 * Pure helper generating standard `render.fonts` (`IPdfFontSource[]`) entries for the standalone
 * open-licensed `@yudaocode/univer-pdf-fonts` package (or a host-overridden `baseUrl`).
 * Performs zero network I/O until passed to `exportPdfBytes` / `encodePdf` / `mountPdf`.
 */
export function createPdfCjkFontSources(options?: IPdfCjkFontSourcesOptions): IPdfFontSource[] {
  const ver = (options?.version ?? DEFAULT_PDF_CJK_FONT_VERSION).trim() || DEFAULT_PDF_CJK_FONT_VERSION;
  const family = options?.family ?? DEFAULT_PDF_CJK_FONT_FAMILY;
  const rawBase = (
    options?.baseUrl ??
    `https://cdn.jsdmirror.com/npm/${DEFAULT_PDF_CJK_FONT_PACKAGE}@${ver}/fonts`
  ).replace(/\{version\}/g, ver);
  const cleanBase = rawBase.replace(/\/+$/, '');

  let requestedWeights: Array<'normal' | 'bold'>;
  if (options?.weights === 'both') {
    requestedWeights = ['normal', 'bold'];
  } else if (options?.weights === 'normal' || options?.weights === 'bold') {
    requestedWeights = [options.weights];
  } else if (Array.isArray(options?.weights) && options.weights.length > 0) {
    requestedWeights = [];
    for (const w of options.weights) {
      if ((w === 'normal' || w === 'bold') && !requestedWeights.includes(w)) {
        requestedWeights.push(w);
      }
    }
    if (requestedWeights.length === 0) {
      requestedWeights = ['normal'];
    }
  } else {
    requestedWeights = ['normal'];
  }

  return requestedWeights.map((weight) => {
    const preset = DEFAULT_PDF_CJK_FONT_FILES[weight];
    let integrity: string | undefined;
    if (options?.integrity && typeof options.integrity === 'object') {
      integrity = options.integrity[weight];
    } else if (options?.integrity === false) {
      integrity = undefined;
    } else if (options?.integrity === true || (options?.integrity === undefined && ver === DEFAULT_PDF_CJK_FONT_VERSION)) {
      integrity = preset.integrity;
    }
    return {
      url: `${cleanBase}/${preset.file}`,
      family,
      weight,
      ...(integrity ? { integrity } : {}),
      ...(options?.credentials !== undefined ? { credentials: options.credentials } : {}),
      ...(options?.fetchInit !== undefined ? { fetchInit: options.fetchInit } : {}),
    };
  });
}

const pdfFontUrlByteCache = new Map<string, Uint8Array>();

export function computeFontUrlCacheKey(url: string, integrity?: string): string {
  return `${url}|${integrity ?? ''}`;
}

export function clearPdfFontUrlCache(): void {
  pdfFontUrlByteCache.clear();
}

class PdfFontCandidateLoadError extends Error {
  readonly kind: PdfFontFailureKind;
  readonly status?: number;

  constructor(kind: PdfFontFailureKind, message: string, status?: number) {
    super(message);
    this.name = 'PdfFontCandidateLoadError';
    this.kind = kind;
    if (status !== undefined) {
      this.status = status;
    }
  }
}

function toFailedFontEntry(
  index: number,
  src: Partial<Pick<IPdfFontSource, 'family' | 'weight' | 'url'>>,
  err: unknown
): IPdfFailedFontEntry {
  const kind: PdfFontFailureKind =
    err instanceof PdfFontCandidateLoadError ? err.kind : 'format';
  const status =
    err instanceof PdfFontCandidateLoadError ? err.status : undefined;
  return {
    index,
    ...(src.family !== undefined ? { family: src.family } : {}),
    ...(src.weight !== undefined ? { weight: src.weight } : {}),
    ...(src.url !== undefined ? { url: src.url } : {}),
    kind,
    ...(status !== undefined ? { status } : {}),
    reason: (err as Error)?.message || String(err),
  };
}

function bytesToBase64Standard(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let bin = '';
  for (let i = 0; i < bytes.byteLength; i++) {
    bin += String.fromCharCode(bytes[i]);
  }
  return btoa(bin);
}

async function verifyFontSubresourceIntegrity(bytes: Uint8Array, integrity: string): Promise<void> {
  const trimmed = integrity.trim();
  if (!trimmed) return;
  const m = trimmed.match(/^(sha256|sha384|sha512)-([A-Za-z0-9+/=_-]+)$/i);
  if (!m) {
    throw new PdfFontCandidateLoadError(
      'integrity',
      `Unsupported integrity format '${trimmed}' (expected sha256-/sha384-/sha512-).`
    );
  }
  const algoMap: Record<string, string> = {
    sha256: 'SHA-256',
    sha384: 'SHA-384',
    sha512: 'SHA-512',
  };
  const algo = algoMap[m[1].toLowerCase()];
  const expectedB64 = m[2].replace(/-/g, '+').replace(/_/g, '/');
  const subtle = globalThis.crypto?.subtle;
  if (!subtle) {
    throw new PdfFontCandidateLoadError(
      'integrity',
      'Web Crypto API is unavailable to verify font integrity.'
    );
  }
  const digestBuf = await subtle.digest(
    algo,
    bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer
  );
  const actualB64 = bytesToBase64Standard(new Uint8Array(digestBuf)).replace(/=+$/, '');
  const normExpected = expectedB64.replace(/=+$/, '');
  if (actualB64 !== normExpected) {
    throw new PdfFontCandidateLoadError('integrity', `Font SRI integrity mismatch (${m[1]}).`);
  }
}

async function fetchFontBytesWithSri(
  url: string,
  options?: {
    integrity?: string;
    credentials?: RequestCredentials;
    fetchInit?: RequestInit;
  }
): Promise<Uint8Array> {
  const cacheKey = computeFontUrlCacheKey(url, options?.integrity);
  const cached = pdfFontUrlByteCache.get(cacheKey);
  if (cached) {
    return cached;
  }

  const mergedInit: RequestInit = {
    ...(options?.fetchInit ?? {}),
    ...(options?.credentials !== undefined ? { credentials: options.credentials } : {}),
  };
  const hasInitKeys = Object.keys(mergedInit).length > 0;

  let resp: Response;
  try {
    resp = hasInitKeys ? await fetch(url, mergedInit) : await fetch(url);
  } catch (err) {
    throw new PdfFontCandidateLoadError(
      'network',
      `Network error fetching '${url}': ${(err as Error)?.message || String(err)}`
    );
  }
  if (!resp.ok) {
    throw new PdfFontCandidateLoadError(
      'http',
      `HTTP ${resp.status} fetching '${url}'.`,
      resp.status
    );
  }

  let ab: ArrayBuffer;
  try {
    ab = await resp.arrayBuffer();
  } catch (err) {
    throw new PdfFontCandidateLoadError(
      'network',
      `Network error reading font body for '${url}': ${(err as Error)?.message || String(err)}`
    );
  }

  const rawBytes = new Uint8Array(ab);
  if (rawBytes.byteLength === 0) {
    throw new PdfFontCandidateLoadError('empty', `Font response for '${url}' is empty (0 bytes).`);
  }
  if (options?.integrity) {
    await verifyFontSubresourceIntegrity(rawBytes, options.integrity);
  }
  try {
    inspectTrueTypeFont(rawBytes);
  } catch (err) {
    throw new PdfFontCandidateLoadError('format', (err as Error)?.message || String(err));
  }
  pdfFontUrlByteCache.set(cacheKey, rawBytes);
  return rawBytes;
}

async function loadSingleFontCandidate(src: IPdfFontSource): Promise<Uint8Array> {
  if (src.bytes != null) {
    const rawBytes = src.bytes instanceof Uint8Array ? src.bytes : new Uint8Array(src.bytes);
    if (rawBytes.byteLength === 0) {
      throw new PdfFontCandidateLoadError('empty', 'Font binary is empty (0 bytes).');
    }
    if (src.integrity) {
      await verifyFontSubresourceIntegrity(rawBytes, src.integrity);
    }
    try {
      inspectTrueTypeFont(rawBytes);
    } catch (err) {
      throw new PdfFontCandidateLoadError('format', (err as Error)?.message || String(err));
    }
    return rawBytes;
  }
  if (src.url && src.url.trim()) {
    return fetchFontBytesWithSri(src.url, {
      integrity: src.integrity,
      credentials: src.credentials,
      fetchInit: src.fetchInit,
    });
  }
  throw new PdfFontCandidateLoadError('empty', 'Font source has neither bytes nor url.');
}

export interface IDiagnosticGridOverlayOptions {
  /** Minor grid step in millimeters (default `5`) */
  minorStepMm?: number;
  /** Major grid & ruler label step in millimeters (default `10`) */
  majorStepMm?: number;
  /** Render top & left millimeter tick labels (default `true`) */
  showRulerLabels?: boolean;
  /** Draw dashed bounding boxes around every template element (default `true`) */
  showElementBounds?: boolean;
  /** Draw `fieldName (type)` labels on element bounding boxes (default `true`) */
  showElementLabels?: boolean;
  /** Opacity of the diagnostic grid lines (`0..1`, default `0.35`) */
  gridOpacity?: number;
}

export interface IPdfExportOptions {
  /**
   * When `true`, generates interactive standard PDF `AcroForm` widgets (`PDFTextField`,
   * `PDFCheckBox`, `PDFRadioGroup`, `PDFDropdown`) via `pdfDoc.getForm()`.
   * Defaults to `false` (print-flattened PDF).
   */
  interactiveForm?: boolean;
  /** Alias for `interactiveForm`: emits standard interactive PDF AcroForm widgets when `true`. */
  exportAcroForm?: boolean;
  /**
   * CJK text rendering strategy:
   * - `'raster-hd'`: 3x DPI browser canvas PNG (default when no vector mode specified)
   * - `'cid-vector'`: 0KB embedded PDF `Type0` + `CIDFontType2 /STSong-Light` + `/UniGB-UTF16-H` selectable vector text
   * - `'subset-ttf'`: pure-TS subset TrueType `FontFile2` + `CIDFontType2` + `ToUnicode` searchable vector text
   */
  cjkTextMode?: PdfCjkTextMode;
  /** Custom TrueType (`.ttf`) font bytes used when `cjkTextMode === 'subset-ttf'` */
  customFontBytes?: Uint8Array;
  /** Optional dedicated bold TrueType (`.ttf`) font bytes used when `fontWeight === 'bold'` in `subset-ttf` */
  customBoldFontBytes?: Uint8Array;
  /** Unified browser/export rendering, font fallback, missing-glyph, and table pagination options */
  render?: IPdfBrowserRenderOptions;
  /** Color space emission mode (`'rgb'` default or print `'cmyk'`) */
  colorType?: PdfColorSpaceType;
  /** Overlays a minor/major millimeter diagnostic grid + dashed element bounding boxes & `fieldName (type)` labels */
  diagnosticGridOverlay?: boolean | IDiagnosticGridOverlayOptions;
  /** Horizontal needle/thermal printer feed offset compensation in millimeters (shifts output without mutating snapshot) */
  printerOffsetXMm?: number;
  /** Vertical needle/thermal printer feed offset compensation in millimeters (shifts output without mutating snapshot) */
  printerOffsetYMm?: number;
  /** Emits PDF/A-1b XMP Dublin Core `/Metadata` stream & sRGB `/OutputIntents` */
  pdfACompliant?: boolean;
  /** Emits PDF/UA `/MarkInfo << /Marked true >>`, `/StructTreeRoot`, & `/Alt` element tagging */
  accessibilityTagged?: boolean;
  /** Emits PDF/UA `/Lang`, `/MarkInfo << /Marked true >>`, `/ViewerPreferences`, & `/StructTreeRoot` tagged PDF */
  taggedPdf?: boolean;
  /** Primary document language tag (BCP-47, e.g. `'zh-CN'` default or `'en-US'`) when `taggedPdf` is enabled */
  lang?: string;
  /** Compresses uncompressed streams with FlateDecode & prunes unreferenced indirect objects */
  optimizeSize?: boolean;
  /** Optional standard PDF password encryption & permission restrictions (`/Standard` RC4) */
  security?: IPdfSecurityConfig;
  /** Optional `AbortSignal` to cancel PDF compilation before or during async rendering */
  signal?: AbortSignal;
}

interface IVectorCjkEmbedState {
  mode: 'cid-vector' | 'subset-ttf';
  type0FontRef: PDFRef;
  subset?: ISubsetFontResult;
  pageFontKeys: WeakMap<PDFPage, PDFName>;
  boldType0FontRef?: PDFRef;
  boldSubset?: ISubsetFontResult;
  boldPageFontKeys?: WeakMap<PDFPage, PDFName>;
}

function getByPath(data: Record<string, unknown> | undefined, path?: string): unknown {
  if (!data || !path) return undefined;
  return safeLookupVariablePath(data, path);
}

export function resolveTemplateString(
  raw: string,
  bindingField?: string,
  data?: Record<string, unknown>,
  pageMeta?: { pageNumber: number; totalPages: number; includeSystemDates?: boolean }
): string {
  let out = raw;
  if (pageMeta) {
    out = out
      .replace(/\{\{\s*(?:page|currentPage)\s*\}\}/gi, String(pageMeta.pageNumber))
      .replace(/\{\s*(?:page|currentPage)\s*\}/gi, String(pageMeta.pageNumber))
      .replace(/\{\{\s*totalPages\s*\}\}/gi, String(pageMeta.totalPages))
      .replace(/\{\s*totalPages\s*\}/gi, String(pageMeta.totalPages));
    if (pageMeta.includeSystemDates) {
      const nowIso = new Date().toISOString();
      const dateFallback =
        data && data.date !== undefined && data.date !== null ? String(data.date) : nowIso.slice(0, 10);
      const dtFallback =
        data && data.dateTime !== undefined && data.dateTime !== null
          ? String(data.dateTime)
          : `${nowIso.slice(0, 10)} ${nowIso.slice(11, 16)}`;
      out = out
        .replace(/\{\{\s*date\s*\}\}/gi, dateFallback)
        .replace(/\{\s*date\s*\}/gi, dateFallback)
        .replace(/\{\{\s*dateTime\s*\}\}/gi, dtFallback)
        .replace(/\{\s*dateTime\s*\}/gi, dtFallback);
    }
  }

  if (data && bindingField) {
    const bound = getByPath(data, bindingField);
    if (bound !== undefined && bound !== null) {
      if (mayBeJson(bound) || (typeof bound === 'object' && !Array.isArray(bound))) {
        return resolveMultiVariableText(out, bound, data);
      }
      if (scanTemplateExpressionTokens(out).length === 0) {
        return String(bound);
      }
      return resolveMultiVariableText(out, data);
    }
  }

  if (!data) return out;
  const tokens = scanTemplateExpressionTokens(out);
  if (tokens.length === 0) return out;

  const safeDict = parseSafeKeyValueRecord(data);
  const chunks: string[] = [];
  let cursor = 0;
  for (const tok of tokens) {
    if (tok.start > cursor) {
      chunks.push(out.slice(cursor, tok.start));
    }
    let v = safeLookupVariablePath(safeDict, tok.name);
    let evalOk = v !== undefined;
    if (v === undefined) {
      const evaluated = evaluateSafeTemplateExpression(tok.name, safeDict);
      evalOk = evaluated.ok;
      v = evaluated.value;
    }
    if (v !== undefined && v !== null && typeof v !== 'object') {
      if (typeof v === 'number') {
        chunks.push(Number.isFinite(v) ? String(Math.round(v * 1e8) / 1e8) : '');
      } else {
        chunks.push(String(v));
      }
    } else if (!evalOk) {
      chunks.push(tok.rawToken);
    } else if (tok.syntax === 'brace') {
      chunks.push(Object.keys(safeDict).length > 0 ? '' : tok.rawToken);
    } else {
      chunks.push('');
    }
    cursor = tok.end;
  }
  if (cursor < out.length) {
    chunks.push(out.slice(cursor));
  }
  return chunks.join('');
}

export interface IPdfVariableValidationResult {
  valid: boolean;
  missingVariables: string[];
  referencedVariables: string[];
  missingByElement: Array<{
    pageId: string;
    elementId: string;
    elementName?: string;
    missing: string[];
  }>;
}

function collectPlaceholdersInText(text: string): string[] {
  return visitTemplateVariables(text).map((m) => m.name);
}

function isMissingVariableValue(val: unknown): boolean {
  if (val === undefined || val === null) return true;
  if (typeof val === 'string' && val.trim() === '') return true;
  return false;
}

/**
 * Validates required template variables across all pages of an `IPdfUnitData` unit against `data`.
 * Inspects `IPdfTextElement.requiredVariables` as well as elements marked `required: true`.
 */
export function validatePdfTemplateVariables(
  unitData: IPdfUnitData,
  data?: Record<string, unknown>
): IPdfVariableValidationResult {
  const targetData = data !== undefined ? data : (unitData.metadata?.sampleData ?? {});
  const referencedSet = new Set<string>();
  const missingSet = new Set<string>();
  const missingByElement: IPdfVariableValidationResult['missingByElement'] = [];

  for (const pageId of unitData.document.pageOrder) {
    const map = unitData.editState.elementsByPage[pageId] ?? {};
    const order = unitData.editState.elementOrderByPage[pageId] ?? Object.keys(map);

    for (const elementId of order) {
      const el = map[elementId];
      if (!el || el.hidden) continue;

      const elementReferenced = new Set<string>();
      const elementRequired = new Set<string>();

      if (el.bindingField) {
        elementReferenced.add(el.bindingField);
        if (el.required) elementRequired.add(el.bindingField);
      }

      if (el.type === PdfElementType.TEXT) {
        for (const k of collectPlaceholdersInText(el.content)) {
          elementReferenced.add(k);
          if (el.required) elementRequired.add(k);
        }
        if (el.richSpans?.length) {
          for (const span of el.richSpans) {
            for (const k of collectPlaceholdersInText(span.text)) {
              elementReferenced.add(k);
              if (el.required) elementRequired.add(k);
            }
          }
        }
        if (el.requiredVariables?.length) {
          for (const reqVar of el.requiredVariables) {
            const trimmed = reqVar.trim();
            if (trimmed) {
              elementReferenced.add(trimmed);
              elementRequired.add(trimmed);
            }
          }
        }
      }

      for (const refKey of elementReferenced) {
        referencedSet.add(refKey);
      }

      const elMissing: string[] = [];
      for (const reqKey of elementRequired) {
        const val = getByPath(targetData, reqKey);
        if (isMissingVariableValue(val)) {
          missingSet.add(reqKey);
          elMissing.push(reqKey);
        }
      }

      if (elMissing.length > 0) {
        missingByElement.push({
          pageId,
          elementId,
          elementName: el.name,
          missing: elMissing,
        });
      }
    }
  }

  return {
    valid: missingSet.size === 0,
    missingVariables: Array.from(missingSet),
    referencedVariables: Array.from(referencedSet),
    missingByElement,
  };
}

function parseHexColor(hex?: string): IParsedPdfColor | null {
  return parsePdfColorWithAlpha(hex);
}

function hasNonAscii(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    if (text.charCodeAt(i) > 127) return true;
  }
  return false;
}

function dataUriToBytes(dataUri: string): Uint8Array {
  const commaIdx = dataUri.indexOf(',');
  const base64 = commaIdx >= 0 ? dataUri.slice(commaIdx + 1) : dataUri;
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(base64, 'base64'));
  }
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes;
}

function toUtf16BeHex(str: string, includeBom = false): string {
  let hex = includeBom ? 'FEFF' : '';
  for (let i = 0; i < str.length; i++) {
    hex += str.charCodeAt(i).toString(16).padStart(4, '0').toUpperCase();
  }
  return hex;
}

function buildToUnicodeCmapString(codePointToGid: Record<number, number>): string {
  const entries: Array<{ gidHex: string; uniHex: string }> = [];
  for (const [cpStr, gid] of Object.entries(codePointToGid)) {
    const cp = Number(cpStr);
    if (!Number.isInteger(cp) || cp <= 0 || gid <= 0) continue;
    const gidHex = gid.toString(16).padStart(4, '0').toUpperCase();
    const uniHex = toUtf16BeHex(String.fromCodePoint(cp), false);
    entries.push({ gidHex, uniHex });
  }
  entries.sort((a, b) => a.gidHex.localeCompare(b.gidHex));

  const bfBlocks: string[] = [];
  for (let i = 0; i < entries.length; i += 100) {
    const chunk = entries.slice(i, i + 100);
    const lines = chunk.map((e) => `<${e.gidHex}> <${e.uniHex}>`).join('\n');
    bfBlocks.push(`${chunk.length} beginbfchar\n${lines}\nendbfchar`);
  }

  return [
    '/CIDInit /ProcSet findresource begin',
    '12 dict begin',
    'begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /Adobe-Identity-UCS def',
    '/CMapType 2 def',
    '1 begincodespacerange',
    '<0000> <FFFF>',
    'endcodespacerange',
    ...bfBlocks,
    'endcmap',
    'CMapName currentdict /CMap defineresource pop',
    'end',
    'end',
  ].join('\n');
}

function registerSubsetType0FontInDoc(
  pdfDoc: PDFDocument,
  fontBytes: Uint8Array,
  usedCodePoints: number[],
  fontTag: string
): { type0FontRef: PDFRef; subset: ISubsetFontResult } {
  const subset = subsetTrueTypeFont(fontBytes, usedCodePoints);
  const scale = 1000 / (subset.unitsPerEm || 1000);

  const fontFileStream = pdfDoc.context.flateStream(subset.subsetBytes, {
    Length1: subset.subsetBytes.byteLength,
  });
  const fontFileRef = pdfDoc.context.register(fontFileStream);

  const scaledWidths = subset.gidAdvanceWidths.map((w) => Math.round(w * scale));
  const fontDescriptorRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'FontDescriptor',
      FontName: fontTag,
      Flags: 32,
      FontBBox: subset.bbox.map((v) => Math.round(v * scale)),
      ItalicAngle: 0,
      Ascent: Math.round(subset.ascent * scale),
      Descent: Math.round(subset.descent * scale),
      CapHeight: Math.round(subset.ascent * scale),
      StemV: fontTag.includes('Bold') ? 140 : 80,
      FontFile2: fontFileRef,
    })
  );

  const cidFontRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'Font',
      Subtype: 'CIDFontType2',
      BaseFont: fontTag,
      CIDSystemInfo: {
        Registry: PDFString.of('Adobe'),
        Ordering: PDFString.of('Identity'),
        Supplement: 0,
      },
      FontDescriptor: fontDescriptorRef,
      DW: 1000,
      W: [0, scaledWidths],
      CIDToGIDMap: 'Identity',
    })
  );

  const toUnicodeCmap = buildToUnicodeCmapString(subset.codePointToGid);
  const toUnicodeRef = pdfDoc.context.register(pdfDoc.context.flateStream(toUnicodeCmap));

  const type0FontRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'Font',
      Subtype: 'Type0',
      BaseFont: fontTag,
      Encoding: 'Identity-H',
      DescendantFonts: [cidFontRef],
      ToUnicode: toUnicodeRef,
    })
  );

  return { type0FontRef, subset };
}

function buildCidUtf16ToUnicodeCmapString(usedCodePoints: number[]): string {
  const bmpHexList: string[] = [];
  const suppHexList: string[] = [];
  const seen = new Set<number>();

  for (const cp of usedCodePoints) {
    if (!Number.isInteger(cp) || cp <= 0 || cp === 0xfeff || seen.has(cp)) continue;
    seen.add(cp);
    const hex = toUtf16BeHex(String.fromCodePoint(cp), false);
    if (cp <= 0xffff) {
      bmpHexList.push(hex);
    } else {
      suppHexList.push(hex);
    }
  }
  bmpHexList.sort();
  suppHexList.sort();

  const bfBlocks: string[] = [];
  for (const list of [bmpHexList, suppHexList]) {
    for (let i = 0; i < list.length; i += 100) {
      const chunk = list.slice(i, i + 100);
      const lines = chunk.map((h) => `<${h}> <${h}>`).join('\n');
      bfBlocks.push(`${chunk.length} beginbfchar\n${lines}\nendbfchar`);
    }
  }

  const codespaceLines =
    suppHexList.length > 0
      ? ['2 begincodespacerange', '<0000> <FFFF>', '<D800DC00> <DBFFDFFF>', 'endcodespacerange']
      : ['1 begincodespacerange', '<0000> <FFFF>', 'endcodespacerange'];

  return [
    '/CIDInit /ProcSet findresource begin',
    '12 dict begin',
    'begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /Adobe-Identity-UCS def',
    '/CMapType 2 def',
    ...codespaceLines,
    ...bfBlocks,
    'endcmap',
    'CMapName currentdict /CMap defineresource pop',
    'end',
    'end',
  ].join('\n');
}

function detectUsedPdfTextWeights(
  snapshot: IPdfUnitData,
  effectiveData?: Record<string, unknown>
): { usesNormal: boolean; usesBold: boolean } {
  let usesNormal = false;
  let usesBold = false;

  if (snapshot.metadata?.watermarkText && snapshot.metadata?.watermarkConfig?.enabled !== false) {
    usesNormal = true;
  }
  if (snapshot.metadata?.batesConfig?.enabled) {
    usesNormal = true;
  }

  const totalPages = snapshot.document.pageOrder.length;
  const startPageOffset = Math.max(1, Number(snapshot.metadata?.startPageNumber ?? 1) || 1);

  snapshot.document.pageOrder.forEach((pageId, pIdx) => {
    const pageCtx = { pageNumber: startPageOffset + pIdx, totalPages: startPageOffset + totalPages - 1 };
    const map = snapshot.editState.elementsByPage[pageId] ?? {};
    const order = snapshot.editState.elementOrderByPage[pageId] ?? Object.keys(map);

    for (const id of order) {
      const el = map[id];
      if (!el || el.hidden) continue;

      if (el.type === PdfElementType.TEXT) {
        if (el.richSpans?.length) {
          for (const span of el.richSpans) {
            const t = resolveTemplateString(span.text, undefined, effectiveData, pageCtx);
            if (!t) continue;
            const spanIsBold = span.bold !== undefined ? span.bold : el.style?.fontWeight === 'bold';
            if (spanIsBold) usesBold = true;
            else usesNormal = true;
          }
        } else {
          const t = resolveTemplateString(el.content, el.fieldKey || el.bindingField, effectiveData, pageCtx);
          if (t) {
            if (el.style?.fontWeight === 'bold') usesBold = true;
            else usesNormal = true;
          }
        }
      } else if (el.type === PdfElementType.LIST) {
        if (el.items?.length) {
          if (el.style?.fontWeight === 'bold') usesBold = true;
          else usesNormal = true;
        }
      } else if (el.type === PdfElementType.STAMP) {
        if (el.primaryText) usesBold = true;
        if (el.secondaryText) usesNormal = true;
      } else if (el.type === PdfElementType.TABLE) {
        if (el.showHead !== false && el.columns?.length) {
          if ((el.headerStyle?.fontWeight ?? 'bold') === 'bold') usesBold = true;
          else usesNormal = true;
        }
        if ((el.rows && el.rows.length > 0) || Boolean(el.bindingField && effectiveData)) {
          if (el.bodyStyle?.fontWeight === 'bold') usesBold = true;
          else usesNormal = true;
        }
        if (el.showPageSubtotal || el.showGrandTotal) {
          usesBold = true;
        }
      } else if (
        el.type === PdfElementType.CHECKBOX ||
        el.type === PdfElementType.RADIO_GROUP ||
        el.type === PdfElementType.SELECT ||
        el.type === PdfElementType.DATE_TIME ||
        el.type === PdfElementType.BARCODE ||
        el.type === PdfElementType.REDACTION ||
        el.type === PdfElementType.ANNOTATION
      ) {
        usesNormal = true;
      }
    }
  });

  return { usesNormal, usesBold };
}

async function resolveRenderFontsForExport(
  snapshot: IPdfUnitData,
  effectiveData: Record<string, unknown> | undefined,
  options?: IPdfExportOptions
): Promise<{
  effectiveMode: PdfCjkTextMode;
  normalFontBytes?: Uint8Array;
  boldFontBytes?: Uint8Array;
  hasExplicitRenderFonts: boolean;
}> {
  const renderCfg = options?.render;
  const hasExplicitRenderFonts = Array.isArray(renderCfg?.fonts);
  const explicitMode = renderCfg?.cjkTextMode ?? options?.cjkTextMode;
  const requestedMode: PdfCjkTextMode =
    explicitMode ?? (hasExplicitRenderFonts ? 'subset-ttf' : 'raster-hd');

  if (requestedMode === 'raster-hd' || requestedMode === 'cid-vector') {
    return { effectiveMode: requestedMode, hasExplicitRenderFonts };
  }

  const failedFonts: IPdfFailedFontEntry[] = [];
  let normalFontBytes: Uint8Array | undefined;
  let boldFontBytes: Uint8Array | undefined;

  if (hasExplicitRenderFonts && renderCfg?.fonts) {
    // Explicit `render.fonts` contract:
    // - Never fall through to `customFontBytes` or `snapshot.resourceBindings`
    // - Only request candidate weights actually required by the document
    // - If all candidates of a required weight fail (or `fonts` is empty), fail strictly with `FONT_UNAVAILABLE`
    const normalCandidates = renderCfg.fonts
      .map((f, index) => ({ f, index }))
      .filter(({ f }) => f.weight !== 'bold');
    const boldCandidates = renderCfg.fonts
      .map((f, index) => ({ f, index }))
      .filter(({ f }) => f.weight === 'bold');

    const { usesNormal, usesBold } = detectUsedPdfTextWeights(snapshot, effectiveData);
    let requiredWeightsFailed = renderCfg.fonts.length === 0;

    if (normalCandidates.length > 0 && boldCandidates.length === 0) {
      for (const { f, index } of normalCandidates) {
        try {
          normalFontBytes = await loadSingleFontCandidate(f);
          break;
        } catch (err) {
          failedFonts.push(toFailedFontEntry(index, f, err));
        }
      }
      if (!normalFontBytes) requiredWeightsFailed = true;
    } else if (normalCandidates.length === 0 && boldCandidates.length > 0) {
      for (const { f, index } of boldCandidates) {
        try {
          const loadedBold = await loadSingleFontCandidate(f);
          normalFontBytes = loadedBold;
          boldFontBytes = loadedBold;
          break;
        } catch (err) {
          failedFonts.push(toFailedFontEntry(index, f, err));
        }
      }
      if (!normalFontBytes) requiredWeightsFailed = true;
    } else if (normalCandidates.length > 0 && boldCandidates.length > 0) {
      const needNormal = usesNormal || !usesBold;
      const needBold = usesBold;

      if (needNormal) {
        for (const { f, index } of normalCandidates) {
          try {
            normalFontBytes = await loadSingleFontCandidate(f);
            break;
          } catch (err) {
            failedFonts.push(toFailedFontEntry(index, f, err));
          }
        }
        if (!normalFontBytes) requiredWeightsFailed = true;
      }

      if (!requiredWeightsFailed && needBold) {
        for (const { f, index } of boldCandidates) {
          try {
            boldFontBytes = await loadSingleFontCandidate(f);
            break;
          } catch (err) {
            failedFonts.push(toFailedFontEntry(index, f, err));
          }
        }
        if (!boldFontBytes) requiredWeightsFailed = true;
        if (!needNormal && boldFontBytes) {
          normalFontBytes = boldFontBytes;
        }
      }
    }

    if (!requiredWeightsFailed && normalFontBytes && normalFontBytes.byteLength > 0) {
      return {
        effectiveMode: 'subset-ttf',
        normalFontBytes,
        boldFontBytes,
        hasExplicitRenderFonts: true,
      };
    }
  } else {
    // No explicit `render.fonts`: preserve existing `customFontBytes` -> `snapshot.resourceBindings` behavior
    boldFontBytes = options?.customBoldFontBytes;
    if (options?.customFontBytes !== undefined) {
      if (options.customFontBytes.byteLength === 0) {
        failedFonts.push({
          index: failedFonts.length,
          kind: 'empty',
          reason: 'Font binary is empty (0 bytes).',
        });
      } else {
        try {
          inspectTrueTypeFont(options.customFontBytes);
          normalFontBytes = options.customFontBytes;
        } catch (err) {
          failedFonts.push({
            index: failedFonts.length,
            kind: 'format',
            reason: (err as Error)?.message || String(err),
          });
        }
      }
    }

    if (!normalFontBytes && snapshot?.resourceBindings) {
      const fontBinding = Object.values(snapshot.resourceBindings).find(
        (b) => b.type === 'font' && Boolean(b.dataUri)
      );
      if (fontBinding?.dataUri) {
        try {
          const decoded = dataUriToBytes(fontBinding.dataUri);
          if (decoded.byteLength === 0) {
            failedFonts.push({
              index: failedFonts.length,
              ...(fontBinding.name ? { family: fontBinding.name } : {}),
              kind: 'empty',
              reason: 'Font binary is empty (0 bytes).',
            });
          } else {
            inspectTrueTypeFont(decoded);
            normalFontBytes = decoded;
          }
        } catch (err) {
          failedFonts.push({
            index: failedFonts.length,
            ...(fontBinding.name ? { family: fontBinding.name } : {}),
            kind: 'format',
            reason: (err as Error)?.message || String(err),
          });
        }
      }
    }

    if (normalFontBytes && normalFontBytes.byteLength > 0) {
      if (boldFontBytes) {
        try {
          inspectTrueTypeFont(boldFontBytes);
        } catch {
          boldFontBytes = undefined;
        }
      }
      return {
        effectiveMode: 'subset-ttf',
        normalFontBytes,
        boldFontBytes,
        hasExplicitRenderFonts: false,
      };
    }
  }

  const fallbackPolicy: PdfFontFallbackPolicy = renderCfg?.fallback ?? 'error';
  const detailSummary =
    failedFonts.length > 0
      ? failedFonts
          .map(
            (e) =>
              `#${e.index}${e.family ? ` (${e.family})` : ''}${e.weight ? ` [${e.weight}]` : ''}${e.url ? ` [${e.url}]` : ''}: ${e.reason}`
          )
          .join('; ')
      : '未提供可用的 TrueType (.ttf) 字体字节或地址';

  if (fallbackPolicy === 'raster-hd' || fallbackPolicy === 'cid-vector') {
    renderCfg?.onWarning?.({
      code: 'FONT_FALLBACK_ACTIVATED',
      message: `中文字体加载失败，已按显式回退策略切换至 '${fallbackPolicy}'：${detailSummary}`,
      details: { fallback: fallbackPolicy, failedFonts },
    });
    return { effectiveMode: fallbackPolicy, hasExplicitRenderFonts };
  }

  throw new PdfRenderError(
    'FONT_UNAVAILABLE',
    `PDF 子集字体不可用（cjkTextMode='subset-ttf'）：${detailSummary}`,
    { failedFonts }
  );
}

function initVectorCjkEmbedState(
  pdfDoc: PDFDocument,
  snapshot: IPdfUnitData,
  effectiveData: Record<string, unknown> | undefined,
  options?: IPdfExportOptions,
  preResolved?: {
    effectiveMode: PdfCjkTextMode;
    normalFontBytes?: Uint8Array;
    boldFontBytes?: Uint8Array;
    hasExplicitRenderFonts?: boolean;
  }
): IVectorCjkEmbedState | null {
  const requested = preResolved?.effectiveMode ?? options?.render?.cjkTextMode ?? options?.cjkTextMode ?? 'raster-hd';
  if (requested === 'raster-hd') return null;

  const hasExplicitRenderFonts = Boolean(
    preResolved?.hasExplicitRenderFonts ?? Array.isArray(options?.render?.fonts)
  );
  let resolvedFontBytes = preResolved
    ? preResolved.normalFontBytes
    : hasExplicitRenderFonts
      ? undefined
      : options?.customFontBytes;
  if (
    (!resolvedFontBytes || resolvedFontBytes.byteLength === 0) &&
    !preResolved &&
    !hasExplicitRenderFonts &&
    snapshot?.resourceBindings
  ) {
    const fontBinding = Object.values(snapshot.resourceBindings).find(
      (b) => b.type === 'font' && Boolean(b.dataUri)
    );
    if (fontBinding?.dataUri) {
      try {
        resolvedFontBytes = dataUriToBytes(fontBinding.dataUri);
      } catch {
        resolvedFontBytes = undefined;
      }
    }
  }

  if (requested === 'subset-ttf') {
    if (!resolvedFontBytes || resolvedFontBytes.byteLength === 0) {
      throw new PdfRenderError(
        'FONT_UNAVAILABLE',
        "PDF 子集字体不可用（cjkTextMode='subset-ttf'）：未提供有效的 TrueType (.ttf) 字体数据。"
      );
    }
    const usedCodePoints = collectUsedCodePointsFromPdfUnit(snapshot, effectiveData);
    const { type0FontRef, subset } = registerSubsetType0FontInDoc(
      pdfDoc,
      resolvedFontBytes,
      usedCodePoints,
      'UNVPDF+SubsetTTF'
    );

    let boldType0FontRef: PDFRef | undefined;
    let boldSubset: ISubsetFontResult | undefined;
    const boldBytes = preResolved
      ? preResolved.boldFontBytes
      : hasExplicitRenderFonts
        ? undefined
        : options?.customBoldFontBytes;
    if (boldBytes && boldBytes.byteLength > 0) {
      if (boldBytes === resolvedFontBytes) {
        boldType0FontRef = type0FontRef;
        boldSubset = subset;
      } else {
        const regBold = registerSubsetType0FontInDoc(
          pdfDoc,
          boldBytes,
          usedCodePoints,
          'UNVPDF+SubsetTTFBold'
        );
        boldType0FontRef = regBold.type0FontRef;
        boldSubset = regBold.subset;
      }
    }

    // Missing glyph diagnostics (`F5` — defaults to `'error'` when `render.fonts` was explicitly supplied)
    const missingItems = collectMissingGlyphsFromPdfUnit(
      snapshot,
      (cp) => (subset.codePointToGid[cp] ?? 0) > 0,
      effectiveData,
      formatPdfTableCell
    );
    if (missingItems.length > 0) {
      const missingPolicy: PdfMissingGlyphPolicy =
        options?.render?.missingGlyph ?? (hasExplicitRenderFonts ? 'error' : 'warn');
      if (missingPolicy === 'error') {
        const desc = missingItems
          .map(
            (m) =>
              `${m.pageId ? `${m.pageId}/` : ''}${m.elementId}: ${m.chars
                .map((c, idx) => `'${c}' (${m.codePoints[idx]})`)
                .join(', ')}`
          )
          .join('; ');
        throw new PdfRenderError(
          'MISSING_GLYPH',
          `PDF 子集字体缺少文档所需字形：${desc}`,
          { missingGlyphs: missingItems }
        );
      }
      if (options?.render?.onWarning) {
        for (const item of missingItems) {
          options.render.onWarning({
            code: 'MISSING_GLYPH',
            pageId: item.pageId,
            elementId: item.elementId,
            message: `元素 ${item.elementId} 含当前字体缺失的字形：${item.chars
              .map((c, idx) => `'${c}' (${item.codePoints[idx]})`)
              .join(', ')}`,
            details: { chars: item.chars, codePoints: item.codePoints },
          });
        }
      }
    }

    return {
      mode: 'subset-ttf',
      type0FontRef,
      subset,
      pageFontKeys: new WeakMap(),
      ...(boldType0FontRef
        ? { boldType0FontRef, boldSubset, boldPageFontKeys: new WeakMap() }
        : {}),
    };
  }

  // Lightweight 0KB CIDFontType2 /STSong-Light + /UniGB-UTF16-H + /ToUnicode vector mode
  const usedCidCodePoints = collectUsedCodePointsFromPdfUnit(snapshot, effectiveData);
  const cidToUnicodeCmap = buildCidUtf16ToUnicodeCmapString(usedCidCodePoints);
  const cidToUnicodeRef = pdfDoc.context.register(pdfDoc.context.flateStream(cidToUnicodeCmap));

  const fontDescriptorRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'FontDescriptor',
      FontName: 'STSong-Light',
      Flags: 4,
      FontBBox: [-250, -143, 1000, 857],
      ItalicAngle: 0,
      Ascent: 857,
      Descent: -143,
      CapHeight: 857,
      StemV: 80,
    })
  );

  const cidFontRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'Font',
      Subtype: 'CIDFontType2',
      BaseFont: 'STSong-Light',
      CIDSystemInfo: {
        Registry: PDFString.of('Adobe'),
        Ordering: PDFString.of('GB1'),
        Supplement: 4,
      },
      FontDescriptor: fontDescriptorRef,
      DW: 1000,
    })
  );

  const type0FontRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'Font',
      Subtype: 'Type0',
      BaseFont: 'STSong-Light',
      Encoding: 'UniGB-UTF16-H',
      DescendantFonts: [cidFontRef],
      ToUnicode: cidToUnicodeRef,
    })
  );

  return {
    mode: 'cid-vector',
    type0FontRef,
    pageFontKeys: new WeakMap(),
  };
}

function getOrRegisterPageCjkFontKey(
  page: PDFPage,
  state: IVectorCjkEmbedState,
  wantBold = false
): { fontKey: PDFName; activeSubset: ISubsetFontResult | undefined; usedDedicatedBold: boolean } {
  if (wantBold && state.boldType0FontRef && state.boldSubset && state.boldPageFontKeys) {
    const existingBold = state.boldPageFontKeys.get(page);
    if (existingBold) {
      return { fontKey: existingBold, activeSubset: state.boldSubset, usedDedicatedBold: true };
    }
    const boldKey = page.node.newFontDictionary('FSubB', state.boldType0FontRef);
    state.boldPageFontKeys.set(page, boldKey);
    return { fontKey: boldKey, activeSubset: state.boldSubset, usedDedicatedBold: true };
  }
  const existing = state.pageFontKeys.get(page);
  if (existing) {
    return { fontKey: existing, activeSubset: state.subset, usedDedicatedBold: false };
  }
  const key = page.node.newFontDictionary(state.mode === 'subset-ttf' ? 'FSub' : 'FCid', state.type0FontRef);
  state.pageFontKeys.set(page, key);
  return { fontKey: key, activeSubset: state.subset, usedDedicatedBold: false };
}

function isIdeographOrFullwidthCodePoint(cp: number): boolean {
  return (
    (cp >= 0x2e80 && cp <= 0x9fff) ||
    (cp >= 0xac00 && cp <= 0xd7af) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0xfe30 && cp <= 0xfe6f) ||
    (cp >= 0xff00 && cp <= 0xffef) ||
    cp >= 0x1f000
  );
}

/**
 * Canonical line-breaking engine shared across `subset-ttf`, `cid-vector`, `raster-hd`, and Western ASCII paths:
 * - Normalizes `\r\n` / `\r` -> `\n`
 * - Breaks CJK ideographs & fullwidth punctuation per character
 * - Breaks Western runs on whitespace word boundaries (trimming leading spaces on wrapped lines)
 * - Splits overlong single Western words character-by-character so lines never exceed `maxWidthPt`
 */
export function wrapMixedCjkAndLatinLines(
  rawText: string,
  maxWidthPt: number,
  measureFn: (s: string) => number
): Array<{ text: string; isLastInParagraph: boolean }> {
  const normalized = rawText.replace(/\r\n?/g, '\n');
  const limit = Math.max(1, maxWidthPt);
  const out: Array<{ text: string; isLastInParagraph: boolean }> = [];

  const tokenizeParagraph = (para: string): Array<{ kind: 'space' | 'cjk' | 'word'; text: string }> => {
    const tokens: Array<{ kind: 'space' | 'cjk' | 'word'; text: string }> = [];
    let buf = '';
    let bufKind: 'space' | 'word' | null = null;
    for (const ch of para) {
      const cp = ch.codePointAt(0) ?? 0x20;
      if (ch === ' ' || ch === '\t') {
        if (bufKind === 'space') {
          buf += ch;
        } else {
          if (buf) tokens.push({ kind: bufKind!, text: buf });
          buf = ch;
          bufKind = 'space';
        }
      } else if (isIdeographOrFullwidthCodePoint(cp)) {
        if (buf) {
          tokens.push({ kind: bufKind!, text: buf });
          buf = '';
          bufKind = null;
        }
        tokens.push({ kind: 'cjk', text: ch });
      } else {
        if (bufKind === 'word') {
          buf += ch;
        } else {
          if (buf) tokens.push({ kind: bufKind!, text: buf });
          buf = ch;
          bufKind = 'word';
        }
      }
    }
    if (buf && bufKind) {
      tokens.push({ kind: bufKind, text: buf });
    }
    return tokens;
  };

  for (const para of normalized.split('\n')) {
    if (!para) {
      out.push({ text: '', isLastInParagraph: true });
      continue;
    }
    const tokens = tokenizeParagraph(para);
    let current = '';
    for (const tok of tokens) {
      if (tok.kind === 'space') {
        if (!current) continue;
        const candidate = current + tok.text;
        if (measureFn(candidate) <= limit) {
          current = candidate;
        } else {
          out.push({ text: current.replace(/[ \t]+$/g, ''), isLastInParagraph: false });
          current = '';
        }
        continue;
      }

      const candidate = current + tok.text;
      if (measureFn(candidate) <= limit) {
        current = candidate;
        continue;
      }

      if (current) {
        out.push({ text: current.replace(/[ \t]+$/g, ''), isLastInParagraph: false });
        current = '';
      }

      if (measureFn(tok.text) <= limit || Array.from(tok.text).length <= 1) {
        current = tok.text;
      } else {
        let charBuf = '';
        for (const ch of tok.text) {
          const nextBuf = charBuf + ch;
          if (measureFn(nextBuf) > limit && charBuf.length > 0) {
            out.push({ text: charBuf, isLastInParagraph: false });
            charBuf = ch;
          } else {
            charBuf = nextBuf;
          }
        }
        current = charBuf;
      }
    }
    out.push({ text: current.replace(/[ \t]+$/g, ''), isLastInParagraph: true });
  }

  return out;
}

function measureVectorCjkLine(
  line: string,
  fontSize: number,
  state: IVectorCjkEmbedState,
  characterSpacing = 0,
  overrideSubset?: ISubsetFontResult
): number {
  if (!line) return 0;
  const glyphCount = Array.from(line).length;
  const extraTc = glyphCount > 1 ? (glyphCount - 1) * characterSpacing : 0;
  const sub = overrideSubset ?? state.subset;
  if (state.mode === 'subset-ttf' && sub) {
    const upem = sub.unitsPerEm || 1000;
    let totalUnits = 0;
    for (const ch of line) {
      const cp = ch.codePointAt(0) ?? 0x3f;
      const gid = sub.codePointToGid[cp] ?? 0;
      totalUnits += sub.gidAdvanceWidths[gid] ?? upem;
    }
    return (totalUnits * fontSize) / upem + extraTc;
  }
  let width = 0;
  for (const ch of line) {
    const cp = ch.codePointAt(0) ?? 0x20;
    width += cp > 127 ? fontSize : fontSize * 0.55;
  }
  return width + extraTc;
}

function encodeVectorCjkLineHex(
  line: string,
  state: IVectorCjkEmbedState,
  overrideSubset?: ISubsetFontResult
): string {
  const sub = overrideSubset ?? state.subset;
  if (state.mode === 'subset-ttf' && sub) {
    let hex = '';
    for (const ch of line) {
      const cp = ch.codePointAt(0) ?? 0x3f;
      const gid = sub.codePointToGid[cp] ?? 0;
      hex += gid.toString(16).padStart(4, '0').toUpperCase();
    }
    return hex;
  }
  return toUtf16BeHex(line.replace(/\uFEFF/g, ''), false);
}

function drawVectorCjkTextBox(
  page: PDFPage,
  pageHeight: number,
  text: string,
  left: number,
  top: number,
  width: number,
  height: number,
  style: IPdfTextStyle | undefined,
  state: IVectorCjkEmbedState,
  noWrapSingleLine = false,
  colorType?: PdfColorSpaceType,
  overrideCharacterSpacing?: number
): void {
  const wantBold = style?.fontWeight === 'bold';
  const { fontKey, activeSubset, usedDedicatedBold } = getOrRegisterPageCjkFontKey(page, state, wantBold);
  const fontSize = style?.fontSize ?? 12;
  const pad = style?.padding ?? 4;
  const maxWidth = Math.max(1, width - pad * 2);
  const lineHeight = fontSize * (style?.lineHeight ?? 1.38);
  const color = parseHexColor(style?.color) ?? { r: 0.12, g: 0.14, b: 0.16, a: 1 };
  const charSpacing = overrideCharacterSpacing ?? style?.characterSpacing ?? 0;
  const pdfY = pageHeight - top - height;

  const normalized = text.replace(/\r\n?/g, '\n');
  const lines: Array<{ text: string; isLastInParagraph: boolean }> = noWrapSingleLine
    ? normalized.split('\n').map((para) => ({ text: para, isLastInParagraph: true }))
    : wrapMixedCjkAndLatinLines(normalized, maxWidth, (s) =>
        measureVectorCjkLine(s, fontSize, state, charSpacing, activeSubset)
      );

  const totalH = lines.length * lineHeight;
  let firstBaselineFromTop = pad + fontSize * 0.85;
  if (style?.verticalAlign === 'middle') {
    firstBaselineFromTop = Math.max(pad + fontSize * 0.78, (height - totalH) / 2 + fontSize * 0.82);
  } else if (style?.verticalAlign === 'bottom') {
    firstBaselineFromTop = Math.max(pad + fontSize * 0.78, height - pad - totalH + fontSize * 0.85);
  }

  const fillOp =
    colorType === 'cmyk'
      ? (() => {
          const cm = rgbToCmyk(color.r, color.g, color.b);
          return setFillingCmykColor(cm.c, cm.m, cm.y, cm.k);
        })()
      : setFillingRgbColor(color.r, color.g, color.b);
  const syntheticBoldOps: PDFOperator[] =
    wantBold && !usedDedicatedBold
      ? [
          PDFOperator.of('Tr' as any, [PDFNumber.of(2)]),
          setLineWidth(Math.max(0.25, fontSize * 0.032)),
          colorType === 'cmyk'
            ? (() => {
                const cm = rgbToCmyk(color.r, color.g, color.b);
                return setStrokingCmykColor(cm.c, cm.m, cm.y, cm.k);
              })()
            : setStrokingRgbColor(color.r, color.g, color.b),
        ]
      : [];
  const decoCol = toPdfLibColor(color, colorType);
  const decoThickness = Math.max(0.6, fontSize * 0.065);

  const applyClip = !noWrapSingleLine && width > 0 && height > 0;
  if (applyClip) {
    page.pushOperators(
      pushGraphicsState(),
      rectangle(left, pdfY, width, height),
      clip(),
      endPath()
    );
  }

  for (let i = 0; i < lines.length; i++) {
    const { text: line, isLastInParagraph } = lines[i];
    if (!line) continue;
    const drawY = pageHeight - top - (firstBaselineFromTop + i * lineHeight);
    if (!noWrapSingleLine) {
      if (i === 0 && height < fontSize * 0.55) break;
      if (i > 0 && drawY - fontSize * 0.14 < pdfY) break;
    }

    const lineW = measureVectorCjkLine(line, fontSize, state, charSpacing, activeSubset);
    let drawX = left + pad;
    let effectiveLineW = lineW;
    let extraJustifyTc = 0;

    if (style?.textAlign === 'center') {
      drawX = left + Math.max(pad, (width - lineW) / 2);
    } else if (style?.textAlign === 'right') {
      drawX = left + Math.max(pad, width - pad - lineW);
    } else if (style?.textAlign === 'justify' && !isLastInParagraph && lineW < maxWidth) {
      const glyphCount = Array.from(line).length;
      if (glyphCount > 1) {
        extraJustifyTc = (maxWidth - lineW) / (glyphCount - 1);
        effectiveLineW = maxWidth;
      }
    }

    const hexStr = encodeVectorCjkLineHex(line, state, activeSubset);
    const totalTc = charSpacing + extraJustifyTc;
    const posOp = style?.italic
      ? PDFOperator.of('Tm' as any, [
          PDFNumber.of(1),
          PDFNumber.of(0),
          PDFNumber.of(0.2126),
          PDFNumber.of(1),
          PDFNumber.of(drawX),
          PDFNumber.of(drawY),
        ])
      : moveText(drawX, drawY);

    page.pushOperators(
      pushGraphicsState(),
      beginText(),
      fillOp,
      ...syntheticBoldOps,
      setFontAndSize(fontKey, fontSize),
      ...(totalTc !== 0 ? [setCharacterSpacing(totalTc)] : []),
      posOp,
      showText(PDFHexString.of(hexStr)),
      endText(),
      popGraphicsState()
    );

    if (style?.underline) {
      const ulY = drawY - fontSize * 0.12;
      page.drawLine({
        start: { x: drawX, y: ulY },
        end: { x: drawX + effectiveLineW, y: ulY },
        thickness: decoThickness,
        color: decoCol,
        opacity: color.a,
      });
    }
    if (style?.strikethrough) {
      const stY = drawY + fontSize * 0.28;
      page.drawLine({
        start: { x: drawX, y: stY },
        end: { x: drawX + effectiveLineW, y: stY },
        thickness: decoThickness,
        color: decoCol,
        opacity: color.a,
      });
    }
  }

  if (applyClip) {
    page.pushOperators(popGraphicsState());
  }
}

function renderTextToPngBytesInBrowser(
  text: string,
  widthPt: number,
  heightPt: number,
  style?: IPdfTextStyle
): Uint8Array | null {
  if (typeof document === 'undefined') return null;
  const scale = 3;
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.ceil(widthPt * scale));
  canvas.height = Math.max(1, Math.ceil(heightPt * scale));
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;

  ctx.scale(scale, scale);
  const fontSize = style?.fontSize ?? 12;
  const fontWeight = style?.fontWeight ?? 'normal';
  const italic = style?.italic ? 'italic ' : '';
  const fontFamily = style?.fontFamily ?? 'PingFang SC, Microsoft YaHei, sans-serif';
  ctx.font = `${italic}${fontWeight} ${fontSize}px ${fontFamily}`;
  ctx.fillStyle = style?.color ?? '#1f2329';
  ctx.textBaseline = 'top';

  const pad = style?.padding ?? 4;
  const maxWidth = Math.max(1, widthPt - pad * 2);
  const lineHeight = fontSize * (style?.lineHeight ?? 1.38);

  const wrapped = wrapMixedCjkAndLatinLines(text, maxWidth, (s) => ctx.measureText(s).width);
  const lines = wrapped.map((w) => w.text);

  const totalTextHeight = lines.length * lineHeight;
  let startY = pad;
  if (style?.verticalAlign === 'middle') {
    startY = Math.max(pad, (heightPt - totalTextHeight) / 2);
  } else if (style?.verticalAlign === 'bottom') {
    startY = Math.max(pad, heightPt - pad - totalTextHeight);
  }

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!line) continue;
    const y = startY + i * lineHeight;
    if (i === 0 && heightPt < fontSize * 0.55) break;
    if (i > 0 && y + fontSize > heightPt + 1) break;
    const lineWidth = ctx.measureText(line).width;
    let x = pad;
    if (style?.textAlign === 'center') {
      x = Math.max(pad, (widthPt - lineWidth) / 2);
    } else if (style?.textAlign === 'right') {
      x = Math.max(pad, widthPt - pad - lineWidth);
    }
    ctx.fillText(line, x, y);
    if (style?.underline) {
      ctx.beginPath();
      ctx.strokeStyle = style.color ?? '#1f2329';
      ctx.lineWidth = Math.max(0.8, fontSize / 14);
      ctx.moveTo(x, y + fontSize + 1);
      ctx.lineTo(x + lineWidth, y + fontSize + 1);
      ctx.stroke();
    }
    if (style?.strikethrough) {
      ctx.beginPath();
      ctx.strokeStyle = style.color ?? '#1f2329';
      ctx.lineWidth = Math.max(0.8, fontSize / 14);
      ctx.moveTo(x, y + fontSize * 0.56);
      ctx.lineTo(x + lineWidth, y + fontSize * 0.56);
      ctx.stroke();
    }
  }

  return dataUriToBytes(canvas.toDataURL('image/png'));
}

export async function renderQrCodeDataUrl(
  content: string,
  foregroundColor = '#111827',
  backgroundColor = '#ffffff'
): Promise<string> {
  return QRCode.toDataURL(content || 'https://univer.ai', {
    margin: 1,
    width: 200,
    color: {
      dark: foregroundColor,
      light: backgroundColor,
    },
  });
}

export interface IComputeDynamicFontSizeParams {
  text: string;
  widthPt: number;
  heightPt: number;
  min: number;
  max: number;
  fit?: PdfDynamicFontFitMode;
  padding?: number;
  lineHeight?: number;
  characterSpacing?: number;
  fontWeight?: 'normal' | 'bold';
}

/**
 * Computes bidirectional dynamic font size (`0.25pt` binary precision) within `[min, max]`,
 * growing toward `max` when text is short or shrinking toward `min` when text is long.
 * Supports `fit: 'horizontal'` (fitting the widest paragraph onto single lines within `innerWidth`)
 * and `fit: 'vertical'` (wrapping lines within `innerWidth` and fitting total height within `innerHeight`).
 */
export function computeDynamicFontSize(params: IComputeDynamicFontSizeParams): number;
export function computeDynamicFontSize(
  text: string,
  widthPt: number,
  heightPt: number,
  config: IPdfDynamicFontSizeConfig,
  style?: Pick<IPdfTextStyle, 'padding' | 'lineHeight' | 'characterSpacing' | 'fontWeight'>
): number;
export function computeDynamicFontSize(
  textOrParams: string | IComputeDynamicFontSizeParams,
  widthPtArg?: number,
  heightPtArg?: number,
  configArg?: IPdfDynamicFontSizeConfig,
  styleArg?: Pick<IPdfTextStyle, 'padding' | 'lineHeight' | 'characterSpacing' | 'fontWeight'>
): number {
  const opts: IComputeDynamicFontSizeParams =
    typeof textOrParams === 'object' && textOrParams !== null
      ? textOrParams
      : {
          text: textOrParams,
          widthPt: widthPtArg ?? 100,
          heightPt: heightPtArg ?? 30,
          min: configArg?.min ?? 6,
          max: configArg?.max ?? 24,
          fit: configArg?.fit ?? 'vertical',
          padding: styleArg?.padding,
          lineHeight: styleArg?.lineHeight,
          characterSpacing: styleArg?.characterSpacing,
          fontWeight: styleArg?.fontWeight,
        };

  const lo = Math.max(1, Math.min(opts.min, opts.max));
  const hi = Math.max(lo, Math.max(opts.min, opts.max));
  const padding = opts.padding ?? 4;
  const lineHeightRatio = opts.lineHeight ?? 1.4;
  const charSpacing = opts.characterSpacing ?? 0;
  const bold = opts.fontWeight === 'bold';
  const fit: PdfDynamicFontFitMode = opts.fit === 'horizontal' ? 'horizontal' : 'vertical';

  const innerW = Math.max(4, opts.widthPt - padding * 2);
  const innerH = Math.max(4, opts.heightPt - padding * 2);
  if (!opts.text) return Math.round(hi * 4) / 4;

  const measureParaSingleLine = (para: string, fs: number): number => {
    if (!para) return 0;
    const chars = Array.from(para);
    let total = 0;
    for (const ch of chars) {
      const cp = ch.codePointAt(0) ?? 0x20;
      total += cp > 127 ? fs : fs * (bold ? 0.58 : 0.54);
    }
    if (chars.length > 1 && charSpacing !== 0) {
      total += (chars.length - 1) * charSpacing;
    }
    return total;
  };

  const fitsAtSize = (fs: number): boolean => {
    if (fit === 'horizontal') {
      const paragraphs = opts.text.split('\n');
      for (const para of paragraphs) {
        if (measureParaSingleLine(para, fs) > innerW + 0.05) {
          return false;
        }
      }
      const reqH =
        paragraphs.length <= 1
          ? fs
          : (paragraphs.length - 1) * fs * lineHeightRatio + fs;
      return reqH <= innerH + 0.5;
    }

    if (fs * 0.5 > innerW + 0.05) return false;
    const wrapped = wrapPdfTextLines(opts.text, innerW, fs, bold, charSpacing);
    const lineCount = Math.max(1, wrapped.length);
    const reqH =
      lineCount <= 1
        ? fs
        : (lineCount - 1) * fs * lineHeightRatio + fs * Math.min(lineHeightRatio, 1.15);
    return reqH <= innerH + 0.5;
  };

  if (fitsAtSize(hi)) return Math.round(hi * 4) / 4;
  if (!fitsAtSize(lo)) return Math.round(lo * 4) / 4;

  let qLo = Math.ceil(lo * 4);
  let qHi = Math.floor(hi * 4);
  let best = lo;
  while (qLo <= qHi) {
    const qMid = (qLo + qHi) >> 1;
    const fsMid = qMid / 4;
    if (fitsAtSize(fsMid)) {
      best = fsMid;
      qLo = qMid + 1;
    } else {
      qHi = qMid - 1;
    }
  }
  return Math.round(best * 4) / 4;
}

export function computeAutoFitFontSize(
  text: string,
  widthPt: number,
  heightPt: number,
  baseFontSize = 12,
  minFontSize = 6,
  padding = 4,
  lineHeightRatio = 1.4
): number {
  if (!text) return baseFontSize;
  const innerW = Math.max(8, widthPt - padding * 2);
  const innerH = Math.max(8, heightPt - padding * 2);

  for (let fs = baseFontSize; fs >= minFontSize; fs -= 0.5) {
    let totalLines = 0;
    for (const para of text.split('\n')) {
      if (!para) {
        totalLines += 1;
        continue;
      }
      let estWidth = 0;
      for (let i = 0; i < para.length; i++) {
        estWidth += para.charCodeAt(i) > 127 ? fs : fs * 0.58;
      }
      totalLines += Math.max(1, Math.ceil(estWidth / innerW));
    }
    if (totalLines * fs * lineHeightRatio <= innerH + 1) {
      return Math.round(fs * 10) / 10;
    }
  }
  return minFontSize;
}

export function normalizeBarcodePayloadForFormat(raw: string, format: PdfBarcodeFormat): string {
  const canonical = normalizeBarcodeFormatType(format);
  if (canonical === 'gs1-128' || canonical === 'gs1datamatrix') {
    return formatGs1HumanReadable(raw || '(01)06901234567892(17)261231(10)LOT01');
  }
  if (canonical === 'datamatrix') return raw || 'DM-UNIVER-2026';
  if (canonical === 'pdf417') return raw || 'PDF417-UNIVER-2026';
  if (canonical === 'qrcode') return raw || 'https://univer.ai';
  if (canonical === 'nw7') return encodeNw7(raw || 'A12345678A').framedPayload;
  if (canonical === 'japanpost') return (raw || '1000001-1-2').toUpperCase().replace(/[^0-9A-Z-]/g, '') || '1000001';
  const digits = (raw || '').replace(/\D/g, '');
  if (canonical === 'ean13') return (digits || '690123456789').padEnd(12, '0').slice(0, 12);
  if (canonical === 'ean8') return (digits || '6901234').padEnd(7, '0').slice(0, 7);
  if (canonical === 'upca') return (digits || '01234567890').padEnd(11, '0').slice(0, 11);
  if (canonical === 'upce') return (digits || '0123456').padEnd(7, '0').slice(0, 7);
  if (canonical === 'itf14') return (digits || '1001234567890').padEnd(13, '0').slice(0, 13);
  if (canonical === 'code39') return (raw || '').toUpperCase().replace(/[^0-9A-Z\-. $/+%]/g, '') || 'CODE39';
  return raw || '12345678';
}

export function renderBarcodeDataUrl(el: IPdfBarcodeElement, value?: string): string | null {
  const fmt: PdfBarcodeFormat = el.barcodeFormat ?? 'CODE128';
  const rawText = value || el.content || '12345678';
  const barHex = el.barColor ?? el.foregroundColor;
  return renderBarcodeSvgDataUrlByFormat(fmt, rawText, {
    displayValue: el.displayValue ?? true,
    foregroundColor: barHex,
    textColor: el.textColor ?? barHex,
    backgroundColor: el.backgroundColor,
    height: Math.max(32, Math.round(el.transform.height * 1.4)),
  });
}

async function drawUnifiedVectorBarcode(
  pdfDoc: PDFDocument,
  page: PDFPage,
  pageHeight: number,
  el: IPdfBarcodeElement,
  rawContent: string,
  cjkState: IVectorCjkEmbedState | null,
  colorType?: PdfColorSpaceType
): Promise<boolean> {
  const fmt = el.barcodeFormat ?? 'CODE128';
  const unified = encodeBarcodeByFormat(fmt, rawContent);

  const { left, top, width, height } = el.transform;
  const pdfY = pageHeight - top - height;
  const barHex = el.barColor ?? el.foregroundColor;
  const textHex = el.textColor ?? barHex ?? '#111827';
  const fg = parseHexColor(barHex) ?? { r: 0.07, g: 0.09, b: 0.15, a: 1 };
  const bg = parseHexColor(el.backgroundColor ?? '#ffffff');
  const elemOpacity = el.opacity ?? 1;
  if (bg && bg.a > 0) {
    page.drawRectangle({
      x: left,
      y: pdfY,
      width,
      height,
      color: toPdfLibColor(bg, colorType),
      opacity: elemOpacity * bg.a,
    });
  }

  const fgColor = toPdfLibColor(fg, colorType);
  const fgOpacity = elemOpacity * fg.a;

  if (unified.kind === 'matrix') {
    const layout = computeBarcodeLayoutBox(
      { x: left, y: top, width, height },
      fmt,
      { width: unified.intrinsicWidth, height: unified.intrinsicHeight }
    );
    const cellSize = layout.scaleX;
    const offsetX = layout.x + unified.quietZone * cellSize;
    const offsetTop = layout.y + unified.quietZone * cellSize;

    for (let r = 0; r < unified.rows; r++) {
      const row = unified.matrix[r];
      let c = 0;
      while (c < unified.cols) {
        if (!row[c]) {
          c++;
          continue;
        }
        const startC = c;
        while (c < unified.cols && row[c]) c++;
        const cellTop = offsetTop + r * cellSize;
        page.drawRectangle({
          x: offsetX + startC * cellSize,
          y: pageHeight - cellTop - cellSize,
          width: (c - startC) * cellSize,
          height: cellSize,
          color: fgColor,
          opacity: fgOpacity,
        });
      }
    }
    return true;
  }

  if (unified.kind === 'stacked2d') {
    const layout = computeBarcodeLayoutBox(
      { x: left, y: top, width, height },
      fmt,
      { width: unified.intrinsicWidth, height: unified.intrinsicHeight }
    );
    const modW = layout.width / Math.max(1, unified.encoded.widthModules);
    const rowH = layout.height / Math.max(1, unified.encoded.rows);

    for (let r = 0; r < unified.encoded.rows; r++) {
      const rowTop = layout.y + r * rowH;
      const rowPdfY = pageHeight - rowTop - rowH;
      for (const run of unified.encoded.rowRuns[r]) {
        page.drawRectangle({
          x: layout.x + run.x * modW,
          y: rowPdfY,
          width: run.w * modW,
          height: rowH,
          color: fgColor,
          opacity: fgOpacity,
        });
      }
    }
    return true;
  }

  if (unified.kind === '4state') {
    const showText = Boolean(el.displayValue === true);
    const labelH = showText ? Math.min(10, Math.max(7, height * 0.22)) : 0;
    const padY = 1;
    const trackH = Math.max(4, height - labelH - padY * 2);
    const modW = width / Math.max(1, unified.encoded.widthModules);

    for (const bar of unified.encoded.bars) {
      const barTop = top + padY + bar.topRatio * trackH;
      const barH = bar.heightRatio * trackH;
      page.drawRectangle({
        x: left + bar.xModule * modW,
        y: pageHeight - barTop - barH,
        width: bar.widthModules * modW,
        height: barH,
        color: fgColor,
        opacity: fgOpacity,
      });
    }
    if (showText) {
      await drawTextBox(
        pdfDoc,
        page,
        pageHeight,
        unified.encoded.normalizedInput,
        left,
        top + padY + trackH,
        width,
        labelH + padY,
        {
          fontSize: Math.min(8, labelH * 0.78),
          color: textHex,
          textAlign: 'center',
          verticalAlign: 'middle',
          padding: 0,
        },
        cjkState,
        { colorType }
      );
    }
    return true;
  }

  // 1D symbologies (`code128`, `nw7` / `codabar`, `code39`, `ean13`, `ean8`, `upca`, `upce`, `itf14`, `gs1-128`)
  // stretch horizontally across element width (`letterboxed: false`)
  const showText = el.displayValue ?? true;
  const labelH = showText ? Math.min(12, Math.max(8, height * 0.24)) : 0;
  const barAreaH = Math.max(6, height - labelH - 2);
  const modW = width / Math.max(1, unified.widthModules);

  for (const run of unified.runs) {
    page.drawRectangle({
      x: left + run.x * modW,
      y: pdfY + labelH + 1,
      width: run.w * modW,
      height: barAreaH,
      color: fgColor,
      opacity: fgOpacity,
    });
  }
  if (showText) {
    await drawTextBox(
      pdfDoc,
      page,
      pageHeight,
      unified.humanReadable,
      left,
      top + barAreaH + 1,
      width,
      labelH + 1,
      {
        fontSize: Math.min(8.5, labelH * 0.8),
        color: textHex,
        textAlign: 'center',
        verticalAlign: 'middle',
        padding: 0,
      },
      cjkState,
      { colorType }
    );
  }
  return true;
}

interface IEmbeddedImageEntry {
  image: PDFImage;
  exifOrientation: PdfExifOrientation;
}

const EMBEDDED_IMAGE_CACHE = new WeakMap<PDFDocument, Map<string, IEmbeddedImageEntry>>();
const STANDARD_FONT_CACHE = new WeakMap<PDFDocument, Map<string, PDFFont>>();

function resolveStandardPdfFont(
  fontFamily?: string,
  bold?: boolean,
  italic?: boolean
): StandardFonts {
  const fam = (fontFamily ?? '').toLowerCase();
  if (fam.includes('courier') || fam.includes('mono') || fam.includes('consolas')) {
    if (bold && italic) return StandardFonts.CourierBoldOblique;
    if (bold) return StandardFonts.CourierBold;
    if (italic) return StandardFonts.CourierOblique;
    return StandardFonts.Courier;
  }
  if ((fam.includes('times') || fam.includes('serif') || fam.includes('georgia')) && !fam.includes('sans')) {
    if (bold && italic) return StandardFonts.TimesRomanBoldItalic;
    if (bold) return StandardFonts.TimesRomanBold;
    if (italic) return StandardFonts.TimesRomanItalic;
    return StandardFonts.TimesRoman;
  }
  if (bold && italic) return StandardFonts.HelveticaBoldOblique;
  if (bold) return StandardFonts.HelveticaBold;
  if (italic) return StandardFonts.HelveticaOblique;
  return StandardFonts.Helvetica;
}

async function getOrEmbedStandardFont(
  pdfDoc: PDFDocument,
  fontName: StandardFonts
): Promise<PDFFont> {
  let docMap = STANDARD_FONT_CACHE.get(pdfDoc);
  if (!docMap) {
    docMap = new Map();
    STANDARD_FONT_CACHE.set(pdfDoc, docMap);
  }
  const existing = docMap.get(fontName);
  if (existing) return existing;
  const embedded = await pdfDoc.embedFont(fontName);
  docMap.set(fontName, embedded);
  return embedded;
}

async function embedImageWithMetaFromSrc(
  pdfDoc: PDFDocument,
  src: string
): Promise<IEmbeddedImageEntry | null> {
  if (!src) return null;
  let docCache = EMBEDDED_IMAGE_CACHE.get(pdfDoc);
  if (!docCache) {
    docCache = new Map();
    EMBEDDED_IMAGE_CACHE.set(pdfDoc, docCache);
  }
  const cached = docCache.get(src);
  if (cached) return cached;

  try {
    let bytes: Uint8Array;
    const isPng = src.startsWith('data:image/png') || src.toLowerCase().endsWith('.png');
    if (src.startsWith('data:')) {
      if (src.startsWith('data:image/svg+xml')) return null;
      bytes = dataUriToBytes(src);
    } else if (typeof fetch !== 'undefined') {
      const resp = await fetch(src);
      bytes = new Uint8Array(await resp.arrayBuffer());
    } else {
      return null;
    }
    const exifOrientation: PdfExifOrientation = isPng ? 1 : readJpegExifOrientation(bytes);
    const embedded = isPng ? await pdfDoc.embedPng(bytes) : await pdfDoc.embedJpg(bytes);
    const entry: IEmbeddedImageEntry = { image: embedded, exifOrientation };
    docCache.set(src, entry);
    return entry;
  } catch {
    return null;
  }
}

async function drawTextBox(
  pdfDoc: PDFDocument,
  page: PDFPage,
  pageHeight: number,
  text: string,
  left: number,
  top: number,
  width: number,
  height: number,
  style?: IPdfTextStyle,
  cjkState?: IVectorCjkEmbedState | null,
  extraOpts?: { noWrapSingleLine?: boolean; characterSpacing?: number; colorType?: PdfColorSpaceType }
) {
  const colorType = extraOpts?.colorType;
  const charSpacing = extraOpts?.characterSpacing ?? style?.characterSpacing ?? 0;
  const bg = parseHexColor(style?.backgroundColor);
  const border = parseHexColor(style?.borderColor);
  const pdfY = pageHeight - top - height;
  const fontSizeEst = style?.fontSize ?? 12;
  const bgWidth =
    extraOpts?.noWrapSingleLine && text
      ? Math.max(width, text.length * (hasNonAscii(text) ? fontSizeEst : fontSizeEst * 0.58) + 4)
      : width;

  if (bg || (border && (style?.borderWidth ?? 0) > 0)) {
    page.drawRectangle({
      x: left,
      y: pdfY,
      width: bgWidth,
      height,
      color: bg ? toPdfLibColor(bg, colorType) : undefined,
      opacity: bg ? bg.a : undefined,
      borderColor: border ? toPdfLibColor(border, colorType) : undefined,
      borderOpacity: border ? border.a : undefined,
      borderWidth: border ? (style?.borderWidth ?? 1) : 0,
    });
  }

  if (!text) return;

  if (hasNonAscii(text)) {
    if (cjkState) {
      drawVectorCjkTextBox(
        page,
        pageHeight,
        text,
        left,
        top,
        bgWidth,
        height,
        style,
        cjkState,
        extraOpts?.noWrapSingleLine,
        colorType,
        charSpacing
      );
      return;
    }
    const pngBytes = renderTextToPngBytesInBrowser(text, bgWidth, height, style);
    if (pngBytes) {
      const img = await pdfDoc.embedPng(pngBytes);
      page.drawImage(img, { x: left, y: pdfY, width: bgWidth, height });
      return;
    }
    // Safe ASCII fallback in headless Node environments when cjkTextMode === 'raster-hd'
    text = text.replace(/[^\x20-\x7E\n]/g, '?');
  } else if (cjkState?.mode === 'subset-ttf') {
    // When subset-ttf is active, render pure ASCII with the embedded subset font too for uniform metrics
    drawVectorCjkTextBox(
      page,
      pageHeight,
      text,
      left,
      top,
      bgWidth,
      height,
      style,
      cjkState,
      extraOpts?.noWrapSingleLine,
      colorType,
      charSpacing
    );
    return;
  }

  const stdFontEnum = resolveStandardPdfFont(
    style?.fontFamily,
    style?.fontWeight === 'bold',
    Boolean(style?.italic)
  );
  const font = await getOrEmbedStandardFont(pdfDoc, stdFontEnum);
  const fontSize = style?.fontSize ?? 12;
  const pad = style?.padding ?? 4;
  const color = parseHexColor(style?.color) ?? { r: 0.12, g: 0.14, b: 0.16, a: 1 };
  const pdfCol = toPdfLibColor(color, colorType);
  const maxLineW = Math.max(1, bgWidth - pad * 2);
  const lineHeight = fontSize * (style?.lineHeight ?? 1.38);
  const normalizedText = text.replace(/\r\n?/g, '\n');

  const measureAscii = (s: string): number => {
    if (!s) return 0;
    return font.widthOfTextAtSize(s, fontSize) + (s.length > 1 ? (s.length - 1) * charSpacing : 0);
  };

  const wrappedLines: Array<{ text: string; isLastInParagraph: boolean }> = extraOpts?.noWrapSingleLine
    ? normalizedText.split('\n').map((para) => ({ text: para, isLastInParagraph: true }))
    : wrapMixedCjkAndLatinLines(normalizedText, maxLineW, measureAscii);

  let singleLineDrawY = pageHeight - top - pad - fontSize * 0.85;
  if (style?.verticalAlign === 'middle') {
    singleLineDrawY = pdfY + (height - fontSize * 0.75) / 2;
  } else if (style?.verticalAlign === 'bottom') {
    singleLineDrawY = pdfY + pad;
  }

  const totalH = wrappedLines.length * lineHeight;
  let firstBaselineFromTop = pad + fontSize * 0.85;
  if (style?.verticalAlign === 'middle') {
    firstBaselineFromTop = Math.max(pad + fontSize * 0.78, (height - totalH) / 2 + fontSize * 0.82);
  } else if (style?.verticalAlign === 'bottom') {
    firstBaselineFromTop = Math.max(pad + fontSize * 0.78, height - pad - totalH + fontSize * 0.85);
  }

  const decoThickness = Math.max(0.6, fontSize * 0.065);
  const applyAsciiClip = !extraOpts?.noWrapSingleLine && bgWidth > 0 && height > 0;
  if (applyAsciiClip) {
    page.pushOperators(
      pushGraphicsState(),
      rectangle(left, pdfY, bgWidth, height),
      clip(),
      endPath()
    );
  }

  for (let i = 0; i < wrappedLines.length; i++) {
    const { text: lineText, isLastInParagraph } = wrappedLines[i];
    if (!lineText) continue;

    const baselineY =
      wrappedLines.length === 1
        ? singleLineDrawY
        : pageHeight - top - (firstBaselineFromTop + i * lineHeight);
    if (!extraOpts?.noWrapSingleLine) {
      if (i === 0 && height < fontSize * 0.55) break;
      if (i > 0 && baselineY - fontSize * 0.14 < pdfY) break;
    }

    const rawLineW = measureAscii(lineText);
    let drawX = left + pad;
    let effectiveLineW = rawLineW;
    let extraWordSpacing = 0;
    let extraJustifyTc = 0;

    if (style?.textAlign === 'center') {
      drawX = left + Math.max(pad, (bgWidth - rawLineW) / 2);
    } else if (style?.textAlign === 'right') {
      drawX = left + Math.max(pad, bgWidth - pad - rawLineW);
    } else if (
      style?.textAlign === 'justify' &&
      !isLastInParagraph &&
      rawLineW < maxLineW &&
      lineText.trim().length > 1
    ) {
      const slack = maxLineW - rawLineW;
      const spaceCount = (lineText.match(/ /g) || []).length;
      if (spaceCount > 0) {
        extraWordSpacing = slack / spaceCount;
        effectiveLineW = maxLineW;
      } else if (lineText.length > 1) {
        extraJustifyTc = slack / (lineText.length - 1);
        effectiveLineW = maxLineW;
      }
    }

    const totalTc = charSpacing + extraJustifyTc;
    if (totalTc !== 0 || extraWordSpacing !== 0) {
      const ops: PDFOperator[] = [pushGraphicsState()];
      if (totalTc !== 0) ops.push(setCharacterSpacing(totalTc));
      if (extraWordSpacing !== 0) {
        ops.push(PDFOperator.of('Tw' as any, [PDFNumber.of(extraWordSpacing)]));
      }
      page.pushOperators(...ops);
      page.drawText(lineText, {
        x: drawX,
        y: baselineY,
        size: fontSize,
        font,
        color: pdfCol,
        opacity: color.a,
      });
      page.pushOperators(popGraphicsState());
    } else {
      page.drawText(lineText, {
        x: drawX,
        y: baselineY,
        size: fontSize,
        font,
        color: pdfCol,
        opacity: color.a,
      });
    }

    if (style?.underline) {
      const ulY = baselineY - fontSize * 0.12;
      page.drawLine({
        start: { x: drawX, y: ulY },
        end: { x: drawX + effectiveLineW, y: ulY },
        thickness: decoThickness,
        color: pdfCol,
        opacity: color.a,
      });
    }
    if (style?.strikethrough) {
      const stY = baselineY + fontSize * 0.28;
      page.drawLine({
        start: { x: drawX, y: stY },
        end: { x: drawX + effectiveLineW, y: stY },
        thickness: decoThickness,
        color: pdfCol,
        opacity: color.a,
      });
    }
  }

  if (applyAsciiClip) {
    page.pushOperators(popGraphicsState());
  }
}

function parseNumericCellValue(rawValue: unknown): number | null {
  if (typeof rawValue === 'number') {
    return Number.isFinite(rawValue) ? rawValue : null;
  }
  if (typeof rawValue === 'string') {
    const trimmed = rawValue.trim();
    if (!trimmed) return null;
    const withoutPct = trimmed.endsWith('%') ? trimmed.slice(0, -1).trim() : trimmed;
    const cleaned = withoutPct.replace(/[¥$€£,\s]/g, '');
    if (/^[+-]?(\d+\.?\d*|\.\d+)$/.test(cleaned)) {
      const n = Number(cleaned);
      return Number.isFinite(n) ? n : null;
    }
  }
  return null;
}

function formatNumberWithCommas(val: number, decimals?: number): string {
  const sign = val < 0 ? '-' : '';
  const abs = Math.abs(val);
  const fixed =
    decimals !== undefined
      ? abs.toFixed(Math.max(0, Math.min(8, decimals)))
      : Number.isInteger(abs)
        ? String(abs)
        : String(Math.round(abs * 10000) / 10000);
  const [intPart, decPart] = fixed.split('.');
  const withCommas = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return decPart !== undefined ? `${sign}${withCommas}.${decPart}` : `${sign}${withCommas}`;
}

/**
 * Formats a raw cell value according to an `IPdfTableColumn` specification (`text`, `number`, `currency`, `percent`).
 */
export function formatPdfTableCell(rawValue: unknown, col: IPdfTableColumn): string {
  if (rawValue === undefined || rawValue === null) return '';
  const fmt = col.format ?? 'text';
  if (fmt === 'text') {
    return String(rawValue);
  }
  const strRaw = String(rawValue).trim();
  if (!strRaw) return '';
  const parsed = parseNumericCellValue(rawValue);
  if (parsed === null) {
    return String(rawValue);
  }
  if (fmt === 'number') {
    return formatNumberWithCommas(parsed, col.decimals);
  }
  if (fmt === 'currency') {
    const symbol = col.currencySymbol ?? '¥';
    const dec = col.decimals ?? 2;
    const sign = parsed < 0 ? '-' : '';
    return `${sign}${symbol}${formatNumberWithCommas(Math.abs(parsed), dec)}`;
  }
  if (fmt === 'percent') {
    const isAlreadyPctString = typeof rawValue === 'string' && strRaw.endsWith('%');
    const pctVal = isAlreadyPctString ? parsed : parsed * 100;
    const dec = col.decimals ?? 2;
    return `${pctVal.toFixed(Math.max(0, Math.min(8, dec)))}%`;
  }
  return String(rawValue);
}

/**
 * Computes an aggregated summary row (`sum`, `avg`, `count`, `none`) across a set of raw rows.
 */
export function computePdfTableSummaryRow(
  rawRows: unknown[][],
  columns: IPdfTableColumn[],
  label: string
): string[] {
  return columns.map((col, colIdx) => {
    const summaryType = col.summaryType ?? 'none';
    if (summaryType === 'none') {
      return colIdx === 0 ? label : '';
    }
    if (summaryType === 'count') {
      const count = rawRows.filter((row) => {
        const v = row[colIdx];
        return v !== undefined && v !== null && String(v).trim() !== '';
      }).length;
      const formattedCount = String(count);
      return colIdx === 0 ? `${label}: ${formattedCount}` : formattedCount;
    }

    const nums: number[] = [];
    for (const row of rawRows) {
      const rawCell = row[colIdx];
      const parsed = parseNumericCellValue(rawCell);
      if (parsed !== null) {
        const normalized =
          col.format === 'percent' && typeof rawCell === 'string' && rawCell.trim().endsWith('%')
            ? parsed / 100
            : parsed;
        nums.push(normalized);
      }
    }

    const agg =
      nums.length === 0
        ? 0
        : summaryType === 'sum'
          ? nums.reduce((acc, v) => acc + v, 0)
          : nums.reduce((acc, v) => acc + v, 0) / nums.length;

    const effectiveCol: IPdfTableColumn = col.format
      ? col
      : {
          ...col,
          format: 'number',
          decimals: col.decimals ?? (Number.isInteger(Math.round(agg * 100) / 100) ? undefined : 2),
        };
    const formatted = formatPdfTableCell(Math.round(agg * 1000000) / 1000000, effectiveCol);
    return colIdx === 0 ? `${label}: ${formatted}` : formatted;
  });
}

export function resolveDynamicTableRawRows(
  el: IPdfTableElement,
  data?: Record<string, unknown>
): unknown[][] {
  if (data && el.bindingField) {
    const bound = getByPath(data, el.bindingField);
    if (Array.isArray(bound)) {
      return bound.map((rowObj) => {
        if (Array.isArray(rowObj)) return rowObj;
        if (rowObj && typeof rowObj === 'object') {
          return el.columns.map((col) => (rowObj as Record<string, unknown>)[col.field]);
        }
        return [rowObj];
      });
    }
  }
  return el.rows ?? [];
}

export interface IPdfTablePageChunk {
  chunkIndex: number;
  totalChunks: number;
  startRowIndex: number;
  rows: unknown[][];
  formattedRows: string[][];
  subtotalRow?: string[];
  grandTotalRow?: string[];
  deferredOrphanHeader?: boolean;
}

/**
 * Calculates multi-page dynamic table pagination chunks, reserving exact vertical row budget
 * for `showPageSubtotal` (on every page) and `showGrandTotal` (on the final page), and protecting
 * against orphan headers when `avoidOrphanHeader` is active.
 */
export interface IPdfTableRowCapacity {
  /** Single-page body row capacity (alias of `firstPageRows`) */
  capacityRows: number;
  firstPageRows: number;
  continuationPageRows: number;
  headerHeight: number;
  rowHeight: number;
  availableFirstPageHeight: number;
}

export interface IPdfTablePaginationOptions {
  marginTopPt?: number;
  marginBottomPt?: number;
  tablePagination?: PdfTablePaginationMode;
  repeatHeader?: boolean;
  onOverflow?: (info: {
    capacityRows: number;
    actualRows: number;
    overflowRows: number;
  }) => void;
}

/**
 * Pure helper computing single-page and continuation-page body row capacity for an `IPdfTableElement`,
 * allowing hosts to validate table row counts before saving or exporting (`T9`).
 */
export function calculatePdfTableRowCapacity(
  el: IPdfTableElement,
  pageHeight: number,
  marginsPt?: { top?: number; bottom?: number }
): IPdfTableRowCapacity {
  const showHead = el.showHead !== false;
  const repeatHeader = el.repeatHeader !== false;
  const headerH = showHead ? (el.headerHeight ?? 26) : 0;
  const rowH = el.rowHeight ?? 24;
  const subtotalSlot = el.showPageSubtotal ? 1 : 0;
  const grandTotalSlot = el.showGrandTotal ? 1 : 0;
  const bottomGuard = Math.max(8, marginsPt?.bottom ?? 0);
  const maxPageSpan = Math.max(headerH + rowH, pageHeight - el.transform.top - bottomGuard);
  const availableFirstPageHeight =
    el.transform.height > 0 ? Math.min(el.transform.height, maxPageSpan) : maxPageSpan;
  const firstBodySlots = Math.max(
    1 + subtotalSlot + grandTotalSlot,
    Math.floor((availableFirstPageHeight - headerH + 1e-4) / rowH)
  );
  const firstPageRows = Math.max(1, firstBodySlots - subtotalSlot - grandTotalSlot);
  const contHeaderH = showHead && repeatHeader ? headerH : 0;
  const contBodySlots = Math.max(
    1 + subtotalSlot,
    Math.floor((availableFirstPageHeight - contHeaderH + 1e-4) / rowH)
  );
  const continuationPageRows = Math.max(1, contBodySlots - subtotalSlot);
  return {
    capacityRows: firstPageRows,
    firstPageRows,
    continuationPageRows,
    headerHeight: headerH,
    rowHeight: rowH,
    availableFirstPageHeight,
  };
}

export function paginatePdfTableRows(
  el: IPdfTableElement,
  rawRows: unknown[][],
  pageHeight: number,
  paginationOpts?: IPdfTablePaginationOptions
): IPdfTablePageChunk[] {
  const showHead = el.showHead !== false;
  const repeatHeader = paginationOpts?.repeatHeader ?? el.repeatHeader ?? true;
  const tablePagination: PdfTablePaginationMode =
    paginationOpts?.tablePagination ?? el.pagination ?? 'auto';
  const headerH = showHead ? (el.headerHeight ?? 26) : 0;
  const rowH = el.rowHeight ?? 24;
  const subtotalLabel = el.pageSubtotalLabel || '本页小计';
  const grandTotalLabel = el.grandTotalLabel || '总计';
  const subtotalSlot = el.showPageSubtotal ? 1 : 0;
  const grandTotalSlot = el.showGrandTotal ? 1 : 0;
  const marginTopGuard = Math.max(36, paginationOpts?.marginTopPt ?? 0);
  const bottomGuard = Math.max(8, paginationOpts?.marginBottomPt ?? 0);

  const remainingOnStartPage = pageHeight - el.transform.top - Math.max(4, paginationOpts?.marginBottomPt ?? 0);
  const minRequiredForHeaderPlusOneRow = headerH + rowH * (1 + subtotalSlot);
  const shouldDeferOrphanHeader =
    tablePagination !== 'none' &&
    showHead &&
    el.avoidOrphanHeader !== false &&
    rawRows.length > 0 &&
    el.transform.top > marginTopGuard &&
    (remainingOnStartPage < headerH + rowH ||
      (el.avoidOrphanHeader === true && remainingOnStartPage < minRequiredForHeaderPlusOneRow));

  const effectiveTop = shouldDeferOrphanHeader ? marginTopGuard : el.transform.top;
  const maxPageSpan = Math.max(headerH + rowH, pageHeight - effectiveTop - bottomGuard);
  const availableHeight =
    !shouldDeferOrphanHeader && el.transform.height > 0
      ? Math.min(el.transform.height, maxPageSpan)
      : maxPageSpan;
  const totalBodySlots = Math.max(
    1 + subtotalSlot + grandTotalSlot,
    Math.floor((availableHeight - headerH + 1e-4) / rowH)
  );

  const maxDataRegular = Math.max(1, totalBodySlots - subtotalSlot);
  const maxDataFinal = Math.max(1, totalBodySlots - subtotalSlot - grandTotalSlot);

  const contHeaderH = showHead && repeatHeader ? headerH : 0;
  const contBodySlots = Math.max(
    totalBodySlots,
    Math.floor((availableHeight - contHeaderH + 1e-4) / rowH)
  );
  const maxContRegular = Math.max(1, contBodySlots - subtotalSlot);
  const maxContFinal = Math.max(1, contBodySlots - subtotalSlot - grandTotalSlot);

  const slices: Array<{ startRowIndex: number; rows: unknown[][]; deferred?: boolean }> = [];
  if (tablePagination === 'none') {
    const cap = maxDataFinal;
    if (rawRows.length > cap) {
      paginationOpts?.onOverflow?.({
        capacityRows: cap,
        actualRows: rawRows.length,
        overflowRows: rawRows.length - cap,
      });
    }
    slices.push({ startRowIndex: 0, rows: rawRows.slice(0, cap) });
  } else {
    if (shouldDeferOrphanHeader) {
      slices.push({ startRowIndex: 0, rows: [], deferred: true });
    }
    if (rawRows.length === 0) {
      slices.push({ startRowIndex: 0, rows: [] });
    } else {
      let cursor = 0;
      let isFirstDataChunk = true;
      while (cursor < rawRows.length) {
        const remaining = rawRows.length - cursor;
        const activeFinalCap = isFirstDataChunk ? maxDataFinal : maxContFinal;
        const activeRegularCap = isFirstDataChunk ? maxDataRegular : maxContRegular;
        if (remaining <= activeFinalCap) {
          slices.push({ startRowIndex: cursor, rows: rawRows.slice(cursor) });
          break;
        }
        const takeCount =
          remaining <= activeRegularCap
            ? Math.max(1, Math.min(activeRegularCap, remaining - 1))
            : activeRegularCap;
        slices.push({ startRowIndex: cursor, rows: rawRows.slice(cursor, cursor + takeCount) });
        cursor += takeCount;
        isFirstDataChunk = false;
      }
    }
  }

  const grandTotalRow = el.showGrandTotal
    ? computePdfTableSummaryRow(rawRows, el.columns, grandTotalLabel)
    : undefined;

  return slices.map((slice, idx) => {
    if (slice.deferred) {
      return {
        chunkIndex: idx,
        totalChunks: slices.length,
        startRowIndex: 0,
        rows: [],
        formattedRows: [],
        deferredOrphanHeader: true,
      };
    }
    const isFinal = idx === slices.length - 1;
    const formattedRows = slice.rows.map((r) =>
      el.columns.map((col, cIdx) => formatPdfTableCell(r[cIdx], col))
    );
    const subtotalRow = el.showPageSubtotal
      ? computePdfTableSummaryRow(slice.rows, el.columns, subtotalLabel)
      : undefined;

    return {
      chunkIndex: idx,
      totalChunks: slices.length,
      startRowIndex: slice.startRowIndex,
      rows: slice.rows,
      formattedRows,
      subtotalRow,
      grandTotalRow: isFinal ? grandTotalRow : undefined,
    };
  });
}

function resolveBorderDashArray(
  borderStyle: PdfTableBorderStyle | undefined,
  thickness: number
): number[] | undefined {
  if (borderStyle === 'dashed') {
    return [Math.max(2.5, thickness * 3.2), Math.max(1.8, thickness * 2.1)];
  }
  if (borderStyle === 'dotted') {
    return [Math.max(0.8, thickness), Math.max(1.4, thickness * 1.8)];
  }
  return undefined;
}

function computeShrunkCellFontSize(
  text: string,
  width: number,
  height: number,
  baseStyle: IPdfTextStyle,
  minFontSizePt: number,
  cjkState?: IVectorCjkEmbedState | null
): number {
  const maxFs = baseStyle.fontSize ?? 9.5;
  const minFs = Math.max(4, Math.min(maxFs, minFontSizePt));
  if (!text || maxFs <= minFs) return maxFs;
  const pad = baseStyle.padding ?? 5;
  const innerW = Math.max(1, width - pad * 2);
  const innerH = Math.max(1, height - pad * 2);
  const lhMul = baseStyle.lineHeight ?? 1.38;
  const charSp = baseStyle.characterSpacing ?? 0;

  let candidate = maxFs;
  while (candidate > minFs) {
    const measureFn = (s: string): number => {
      if (cjkState) {
        return measureVectorCjkLine(s, candidate, cjkState, charSp);
      }
      let w = 0;
      for (const ch of s) {
        const cp = ch.codePointAt(0) ?? 0x20;
        w += cp > 127 ? candidate : candidate * 0.56;
      }
      const len = Array.from(s).length;
      return w + (len > 1 ? (len - 1) * charSp : 0);
    };
    const wrapped = wrapMixedCjkAndLatinLines(text, innerW, measureFn);
    const totalH = wrapped.length * candidate * lhMul;
    const anyWider = wrapped.some((ln) => ln.text.length > 0 && measureFn(ln.text) > innerW + 0.5);
    if (totalH <= innerH + 1.5 && !anyWider) {
      return Math.round(candidate * 100) / 100;
    }
    candidate = Math.max(minFs, Math.round((candidate - 0.5) * 100) / 100);
  }
  return minFs;
}

async function drawTableCellWithBorders(
  pdfDoc: PDFDocument,
  page: PDFPage,
  pageHeight: number,
  text: string,
  left: number,
  top: number,
  width: number,
  height: number,
  style: IPdfTextStyle,
  borderOpts: {
    borderColor?: string;
    defaultBorderWidth: number;
    borderWidths?: Partial<IPdfTableBorderWidths>;
    borderStyle?: PdfTableBorderStyle;
    borders?: IPdfTableBorders;
  },
  cjkState?: IVectorCjkEmbedState | null,
  colorType?: PdfColorSpaceType,
  autoFitOpts?: { enabled?: boolean; minFontSize?: number },
  boxPadding?: IPdfTablePadding
): Promise<void> {
  const pdfY = pageHeight - top - height;
  const bg = parseHexColor(style.backgroundColor);
  if (bg && bg.a > 0) {
    page.drawRectangle({
      x: left,
      y: pdfY,
      width,
      height,
      color: toPdfLibColor(bg, colorType),
      opacity: bg.a,
      borderWidth: 0,
    });
  }

  const effectiveFontSize = autoFitOpts?.enabled
    ? computeShrunkCellFontSize(text, width, height, style, autoFitOpts.minFontSize ?? 6, cjkState)
    : style.fontSize;

  const textLeft = boxPadding ? left + Math.max(0, boxPadding.left ?? 5) : left;
  const textTop = boxPadding ? top + Math.max(0, boxPadding.top ?? 5) : top;
  const textWidth = boxPadding
    ? Math.max(4, width - Math.max(0, boxPadding.left ?? 5) - Math.max(0, boxPadding.right ?? 5))
    : width;
  const textHeight = boxPadding
    ? Math.max(4, height - Math.max(0, boxPadding.top ?? 5) - Math.max(0, boxPadding.bottom ?? 5))
    : height;

  await drawTextBox(
    pdfDoc,
    page,
    pageHeight,
    text,
    textLeft,
    textTop,
    textWidth,
    textHeight,
    {
      ...style,
      ...(boxPadding ? { padding: 0 } : {}),
      fontSize: effectiveFontSize,
      backgroundColor: undefined,
      borderWidth: 0,
      borderColor: undefined,
    },
    cjkState,
    { colorType }
  );

  const defW = Math.max(0, borderOpts.defaultBorderWidth);
  const bw = borderOpts.borderWidths;
  const sideSpecs = borderOpts.borders;
  const defaultColorStr = borderOpts.borderColor ?? '#cbd5e1';
  const defaultBStyle = borderOpts.borderStyle ?? 'solid';

  const topY = pdfY + height;
  const rightX = left + width;

  const drawSide = (
    side: 'top' | 'right' | 'bottom' | 'left',
    sx: number,
    sy: number,
    ex: number,
    ey: number
  ) => {
    const spec = sideSpecs?.[side];
    const sideW =
      spec === null
        ? 0
        : Math.max(0, spec?.width ?? bw?.[side] ?? defW);
    if (sideW <= 0) return;
    const colParsed = parseHexColor(spec?.color ?? defaultColorStr);
    if (!colParsed || colParsed.a <= 0) return;
    const dash = resolveBorderDashArray(spec?.style ?? defaultBStyle, sideW);
    page.drawLine({
      start: { x: sx, y: sy },
      end: { x: ex, y: ey },
      thickness: sideW,
      color: toPdfLibColor(colParsed, colorType),
      opacity: colParsed.a,
      ...(dash ? { dashArray: dash } : {}),
    });
  };

  drawSide('top', left, topY, rightX, topY);
  drawSide('right', rightX, topY, rightX, pdfY);
  drawSide('bottom', left, pdfY, rightX, pdfY);
  drawSide('left', left, topY, left, pdfY);
}

async function drawTableChunk(
  pdfDoc: PDFDocument,
  page: PDFPage,
  pageHeight: number,
  el: IPdfTableElement,
  chunk: IPdfTablePageChunk,
  cjkState?: IVectorCjkEmbedState | null,
  colorType?: PdfColorSpaceType,
  tableRenderOpts?: {
    repeatHeader?: boolean;
    zebraParity?: PdfZebraParityMode;
  }
) {
  if (chunk.deferredOrphanHeader) return;
  const { left, top, width } = el.transform;
  const repeatHeader = tableRenderOpts?.repeatHeader ?? el.repeatHeader ?? true;
  const showHeadOnThisChunk =
    el.showHead !== false && (chunk.chunkIndex === 0 || repeatHeader);
  const headerH = showHeadOnThisChunk ? (el.headerHeight ?? 26) : 0;
  const rowH = el.rowHeight ?? 24;
  const colCount = el.columns.length;
  const totalRatio = el.columns.reduce((s, c) => s + (c.widthRatio || 1), 0) || 1;
  const colWidths = el.columns.map((c) => ((c.widthRatio || 1) / totalRatio) * width);
  const colLeftOffsets: number[] = [];
  {
    let acc = left;
    for (let c = 0; c < colCount; c++) {
      colLeftOffsets.push(acc);
      acc += colWidths[c];
    }
  }
  const stripeBg = el.zebraStripeColor ?? el.stripedColor;
  const zebraParity: PdfZebraParityMode =
    tableRenderOpts?.zebraParity ?? el.zebraParity ?? 'continuous';
  const defaultBorderW = el.borderWidth ?? 0.75;
  const defaultBorderCol = el.borderColor ?? '#cbd5e1';

  // Draw Header Row when active on this chunk
  if (showHeadOnThisChunk && headerH > 0) {
    for (let c = 0; c < colCount; c++) {
      const col = el.columns[c];
      const cw = colWidths[c];
      await drawTableCellWithBorders(
        pdfDoc,
        page,
        pageHeight,
        col.header,
        colLeftOffsets[c],
        top,
        cw,
        headerH,
        {
          fontSize: 10,
          fontWeight: 'bold',
          backgroundColor: '#f1f5f9',
          textAlign: col.align ?? 'left',
          verticalAlign: 'middle',
          padding: 5,
          ...el.headerStyle,
        },
        {
          borderColor: el.headerStyle?.borderColor ?? defaultBorderCol,
          defaultBorderWidth: el.headerStyle?.borderWidth ?? defaultBorderW,
          borderWidths: el.borderWidths,
          borderStyle: el.borderStyle,
        },
        cjkState,
        colorType
      );
    }
  }

  // Determine how many body rows fit on this page
  let visibleBodyRows = 0;
  for (let r = 0; r < chunk.formattedRows.length; r++) {
    const rowY = top + headerH + r * rowH;
    if (rowY + rowH > pageHeight) break;
    visibleBodyRows++;
  }

  // Resolve cell merges within this chunk (`colSpan` / `rowSpan`)
  const anchorMerges = new Map<string, { rowSpan: number; colSpan: number; sourceGlobalRow: number }>();
  const coveredCells = new Set<string>();
  if (el.merges?.length && visibleBodyRows > 0 && colCount > 0) {
    const chunkStartGlobal = chunk.startRowIndex;
    const chunkEndGlobal = chunkStartGlobal + visibleBodyRows - 1;
    for (const m of el.merges) {
      const rawRow = Math.max(0, Math.floor(m.row));
      const rawCol = Math.max(0, Math.floor(m.col));
      const rSpan = Math.max(1, Math.floor(m.rowSpan || 1));
      const cSpan = Math.max(1, Math.floor(m.colSpan || 1));
      if (rSpan <= 1 && cSpan <= 1) continue;
      if (rawCol >= colCount) continue;
      const mergeEndGlobal = rawRow + rSpan - 1;
      if (mergeEndGlobal < chunkStartGlobal || rawRow > chunkEndGlobal) continue;

      const localStartR = Math.max(0, rawRow - chunkStartGlobal);
      const localEndR = Math.min(visibleBodyRows - 1, mergeEndGlobal - chunkStartGlobal);
      const effectiveRowSpan = localEndR - localStartR + 1;
      const effectiveColSpan = Math.min(colCount - rawCol, cSpan);

      let hasOverlap = false;
      for (let rr = localStartR; rr <= localEndR && !hasOverlap; rr++) {
        for (let cc = rawCol; cc < rawCol + effectiveColSpan; cc++) {
          const key = `${rr}:${cc}`;
          if (coveredCells.has(key) || anchorMerges.has(key)) {
            hasOverlap = true;
            break;
          }
        }
      }
      if (hasOverlap) continue;

      anchorMerges.set(`${localStartR}:${rawCol}`, {
        rowSpan: effectiveRowSpan,
        colSpan: effectiveColSpan,
        sourceGlobalRow: rawRow,
      });
      for (let rr = localStartR; rr <= localEndR; rr++) {
        for (let cc = rawCol; cc < rawCol + effectiveColSpan; cc++) {
          if (rr === localStartR && cc === rawCol) continue;
          coveredCells.add(`${rr}:${cc}`);
        }
      }
    }
  }

  const metaVertAligns = (el.metadata?.cellVerticalAligns ?? {}) as Record<
    string,
    'top' | 'middle' | 'bottom'
  >;
  const tableTheme = el.metadata?.tableTheme as IPdfTableTheme | undefined;
  const themePreset = el.metadata?.tableThemePreset as IPdfTableThemePreset | undefined;
  const totalTableRowCount = (el.rows ?? []).length;

  // Draw Body Rows
  let currentRowSlot = 0;
  for (let r = 0; r < visibleBodyRows; r++) {
    const rowY = top + headerH + r * rowH;
    const rowCells = chunk.formattedRows[r];
    const globalR = chunk.startRowIndex + r;
    const isUnifiedFirstRowHeader =
      el.showHead === false && Boolean(tableTheme?.options?.firstRow) && globalR === 0;
    const isUnifiedLastRow =
      Boolean(tableTheme?.options?.lastRow) &&
      totalTableRowCount > 1 &&
      globalR === totalTableRowCount - 1;
    const bandParityIdx =
      el.showHead === false && tableTheme?.options?.firstRow
        ? Math.max(0, globalR - 1)
        : zebraParity === 'chunk'
          ? r
          : globalR;
    const isZebra = !isUnifiedFirstRowHeader && bandParityIdx % 2 === 1;

    for (let c = 0; c < colCount; c++) {
      const localKey = `${r}:${c}`;
      if (coveredCells.has(localKey)) continue;

      const mergeInfo = anchorMerges.get(localKey);
      const spanRows = mergeInfo ? mergeInfo.rowSpan : 1;
      const spanCols = mergeInfo ? mergeInfo.colSpan : 1;
      let mergedW = 0;
      for (let sc = c; sc < c + spanCols; sc++) {
        mergedW += colWidths[sc] ?? 0;
      }
      const mergedH = spanRows * rowH;

      const styleRowIdx = mergeInfo ? mergeInfo.sourceGlobalRow : globalR;
      const globalCellKey = `${styleRowIdx}:${c}`;
      const cellStyle: IPdfTableCellStyle | undefined =
        el.cellStyles?.[globalCellKey] ?? el.cellStyles?.[localKey];
      const col = el.columns[c];
      const vAlign =
        cellStyle?.verticalAlign ??
        metaVertAligns[globalCellKey] ??
        metaVertAligns[localKey] ??
        col.verticalAlign ??
        el.bodyStyle?.verticalAlign ??
        'middle';

      let explicitCellAlign = cellStyle?.textAlign;
      if (!explicitCellAlign && cellStyle?.horizontalAlignment !== undefined) {
        const ha = cellStyle.horizontalAlignment;
        if (ha === 2 || String(ha).toLowerCase() === 'center') explicitCellAlign = 'center';
        else if (ha === 3 || String(ha).toLowerCase() === 'right') explicitCellAlign = 'right';
        else if (ha === 4 || ha === 5 || ha === 6 || String(ha).toLowerCase().startsWith('justif')) {
          explicitCellAlign = 'justify';
        } else if (ha === 1 || String(ha).toLowerCase() === 'left') explicitCellAlign = 'left';
      }
      const hAlign = explicitCellAlign ?? col.align ?? el.bodyStyle?.textAlign ?? 'left';

      const cellText =
        mergeInfo && mergeInfo.sourceGlobalRow < chunk.startRowIndex
          ? ''
          : (rowCells[c] ?? '');

      const isFirstColAccent = Boolean(tableTheme?.options?.firstColumn) && c === 0;
      const isLastColAccent = Boolean(tableTheme?.options?.lastColumn) && c === colCount - 1;
      const isBandedCol = Boolean(tableTheme?.options?.bandedColumns) && c % 2 === 1;

      let themeRegionBg: string | undefined;
      let themeRegionTextColor: string | undefined;
      let themeRegionBold = false;

      if (isUnifiedFirstRowHeader) {
        themeRegionBg =
          themePreset?.headerBackgroundColor ?? el.headerStyle?.backgroundColor ?? '#f1f5f9';
        themeRegionTextColor =
          themePreset?.headerTextColor ?? el.headerStyle?.color ?? '#182433';
        themeRegionBold = true;
      } else if (isUnifiedLastRow) {
        themeRegionBg =
          themePreset?.lastRowBackgroundColor ?? themePreset?.zebraStripeColor ?? stripeBg;
        themeRegionBold = true;
      } else if (isFirstColAccent) {
        themeRegionBg =
          themePreset?.firstColumnBackgroundColor ?? themePreset?.zebraStripeColor ?? stripeBg;
        themeRegionBold = true;
      } else if (isLastColAccent) {
        themeRegionBold = true;
      } else if (isZebra && stripeBg) {
        themeRegionBg = stripeBg;
      } else if (isBandedCol && stripeBg) {
        themeRegionBg = stripeBg;
      }

      const explicitFillBg =
        cellStyle?.fill === null
          ? undefined
          : typeof cellStyle?.fill === 'string'
            ? cellStyle.fill
            : cellStyle?.fill && typeof cellStyle.fill === 'object'
              ? cellStyle.fill.color
              : undefined;

      const resolvedCellBg =
        cellStyle?.fill === null
          ? undefined
          : (cellStyle?.backgroundColor ??
            explicitFillBg ??
            themeRegionBg ??
            el.bodyStyle?.backgroundColor ??
            '#ffffff');

      const resolvedCellTextColor =
        cellStyle?.color ??
        cellStyle?.fontColor ??
        themeRegionTextColor ??
        el.bodyStyle?.color;

      const resolvedFontWeight: 'normal' | 'bold' | undefined =
        cellStyle?.fontWeight ??
        (cellStyle?.bold !== undefined
          ? cellStyle.bold
            ? 'bold'
            : 'normal'
          : themeRegionBold
            ? 'bold'
            : el.bodyStyle?.fontWeight);

      const numericPadding =
        typeof cellStyle?.padding === 'number' ? cellStyle.padding : undefined;
      const objectPadding =
        cellStyle?.padding && typeof cellStyle.padding === 'object'
          ? cellStyle.padding
          : undefined;

      const autoFitEnabled = Boolean(col.autoFitFontSize ?? el.autoFitFontSize);
      const autoFitMinFs = col.minFontSize ?? el.minFontSize ?? 6;

      const {
        fill: _ignoredFill,
        fontColor: _ignoredFontColor,
        horizontalAlignment: _ignoredHa,
        borders: cellBorders,
        padding: _ignoredPad,
        borderStyle: cellBorderStyle,
        borderWidths: cellBorderWidths,
        ...restCellTextStyle
      } = cellStyle ?? {};

      await drawTableCellWithBorders(
        pdfDoc,
        page,
        pageHeight,
        cellText,
        colLeftOffsets[c],
        rowY,
        mergedW,
        mergedH,
        {
          fontSize: 9.5,
          padding: numericPadding ?? el.bodyStyle?.padding ?? 5,
          ...el.bodyStyle,
          ...restCellTextStyle,
          ...(resolvedCellTextColor ? { color: resolvedCellTextColor } : {}),
          ...(resolvedFontWeight ? { fontWeight: resolvedFontWeight } : {}),
          backgroundColor: resolvedCellBg,
          textAlign: hAlign,
          verticalAlign: vAlign,
        },
        {
          borderColor: cellStyle?.borderColor ?? el.bodyStyle?.borderColor ?? defaultBorderCol,
          defaultBorderWidth: cellStyle?.borderWidth ?? el.bodyStyle?.borderWidth ?? defaultBorderW,
          borderWidths: cellBorderWidths ?? el.borderWidths,
          borderStyle: cellBorderStyle ?? el.borderStyle,
          borders: cellBorders,
        },
        cjkState,
        colorType,
        autoFitEnabled ? { enabled: true, minFontSize: autoFitMinFs } : undefined,
        objectPadding
      );
    }
    currentRowSlot += 1;
  }

  // Draw Per-Page Subtotal Row (`本页小计`)
  if (chunk.subtotalRow) {
    const rowY = top + headerH + currentRowSlot * rowH;
    if (rowY + rowH <= pageHeight + 2) {
      for (let c = 0; c < colCount; c++) {
        const col = el.columns[c];
        await drawTableCellWithBorders(
          pdfDoc,
          page,
          pageHeight,
          chunk.subtotalRow[c] ?? '',
          colLeftOffsets[c],
          rowY,
          colWidths[c],
          rowH,
          {
            fontSize: 9.5,
            fontWeight: 'bold',
            color: '#0f172a',
            backgroundColor: '#f8fafc',
            textAlign: c === 0 ? 'left' : (col.align ?? 'right'),
            verticalAlign: 'middle',
            padding: 5,
          },
          {
            borderColor: defaultBorderCol,
            defaultBorderWidth: el.borderWidth ?? 0.85,
            borderWidths: el.borderWidths,
            borderStyle: el.borderStyle,
          },
          cjkState,
          colorType
        );
      }
      currentRowSlot += 1;
    }
  }

  // Draw Final-Page Grand Total Row (`总计`)
  if (chunk.grandTotalRow) {
    const rowY = top + headerH + currentRowSlot * rowH;
    if (rowY + rowH <= pageHeight + 2) {
      for (let c = 0; c < colCount; c++) {
        const col = el.columns[c];
        await drawTableCellWithBorders(
          pdfDoc,
          page,
          pageHeight,
          chunk.grandTotalRow[c] ?? '',
          colLeftOffsets[c],
          rowY,
          colWidths[c],
          rowH,
          {
            fontSize: 10,
            fontWeight: 'bold',
            color: '#1e3a8a',
            backgroundColor: '#eef2ff',
            textAlign: c === 0 ? 'left' : (col.align ?? 'right'),
            verticalAlign: 'middle',
            padding: 5,
          },
          {
            borderColor: el.borderColor ?? '#94a3b8',
            defaultBorderWidth: Math.max(0.9, el.borderWidth ?? 0.9),
            borderWidths: el.borderWidths,
            borderStyle: el.borderStyle,
          },
          cjkState,
          colorType
        );
      }
    }
  }
}

function drawVectorLineWithArrows(
  pdfPage: PDFPage,
  pageHeight: number,
  left: number,
  top: number,
  width: number,
  height: number,
  opts: {
    strokeColor?: string;
    strokeWidth?: number;
    opacity?: number;
    dashArray?: number[];
    startArrow?: boolean;
    endArrow?: boolean;
    colorType?: PdfColorSpaceType;
  }
): void {
  const stroke = parseHexColor(opts.strokeColor) ?? { r: 0.15, g: 0.39, b: 0.92, a: 1 };
  const strokeCol = toPdfLibColor(stroke, opts.colorType);
  const thickness = Math.max(0.5, opts.strokeWidth ?? 1.5);
  const op = (opts.opacity ?? 1) * stroke.a;
  const midSvgY = height / 2;
  const pdfMidY = pageHeight - top - midSvgY;
  const arrowLen = Math.min(width * 0.35, Math.max(6, thickness * 3.8));
  const arrowHalfW = arrowLen * 0.56;

  const lineStartX = opts.startArrow ? left + arrowLen * 0.68 : left;
  const lineEndX = opts.endArrow ? left + width - arrowLen * 0.68 : left + width;

  if (lineEndX > lineStartX) {
    pdfPage.drawLine({
      start: { x: lineStartX, y: pdfMidY },
      end: { x: lineEndX, y: pdfMidY },
      thickness,
      color: strokeCol,
      opacity: op,
      ...(opts.dashArray?.length ? { dashArray: opts.dashArray } : {}),
    });
  }

  if (opts.startArrow) {
    const startPath = `M 0,${midSvgY} L ${arrowLen},${midSvgY - arrowHalfW} L ${arrowLen},${midSvgY + arrowHalfW} Z`;
    pdfPage.drawSvgPath(startPath, {
      x: left,
      y: pageHeight - top,
      color: strokeCol,
      opacity: op,
    });
  }

  if (opts.endArrow) {
    const endPath = `M ${width},${midSvgY} L ${width - arrowLen},${midSvgY - arrowHalfW} L ${width - arrowLen},${midSvgY + arrowHalfW} Z`;
    pdfPage.drawSvgPath(endPath, {
      x: left,
      y: pageHeight - top,
      color: strokeCol,
      opacity: op,
    });
  }
}

interface IStyledSpanSegment {
  text: string;
  fontFamily?: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  charSpacing: number;
  code: boolean;
  backgroundColorHex?: string;
  linkUrl?: string;
  linkDest?: string;
  linkPageIndex?: number;
  colorHex: string;
  fontSize: number;
  widthPt: number;
}

function estimateCharWidthPt(
  ch: string,
  fontSize: number,
  bold: boolean,
  cjkState?: IVectorCjkEmbedState | null,
  code = false
): number {
  const cp = ch.codePointAt(0) ?? 0x20;
  if (cjkState?.mode === 'subset-ttf' && cjkState.subset) {
    const upem = cjkState.subset.unitsPerEm || 1000;
    const gid = cjkState.subset.codePointToGid[cp] ?? 0;
    return ((cjkState.subset.gidAdvanceWidths[gid] ?? upem) * fontSize) / upem;
  }
  if (cp > 127) return fontSize;
  if (code) return fontSize * 0.6;
  return fontSize * (bold ? 0.58 : 0.54);
}

async function drawRichOrColumnTextBox(
  pdfDoc: PDFDocument,
  page: PDFPage,
  pageHeight: number,
  spans: IPdfRichTextSpan[],
  left: number,
  top: number,
  width: number,
  height: number,
  style: IPdfTextStyle | undefined,
  columns: number,
  columnGapPt: number,
  cjkState?: IVectorCjkEmbedState | null,
  extraOpts?: {
    colorType?: PdfColorSpaceType;
    onInlineLink?: (link: {
      left: number;
      pdfY: number;
      width: number;
      height: number;
      linkUrl?: string;
      linkDest?: string;
      linkPageIndex?: number;
    }) => void;
  }
): Promise<void> {
  const colorType = extraOpts?.colorType;
  const bg = parseHexColor(style?.backgroundColor);
  const border = parseHexColor(style?.borderColor);
  const pdfY = pageHeight - top - height;

  if (bg || (border && (style?.borderWidth ?? 0) > 0)) {
    page.drawRectangle({
      x: left,
      y: pdfY,
      width,
      height,
      color: bg ? toPdfLibColor(bg, colorType) : undefined,
      opacity: bg ? bg.a : undefined,
      borderColor: border ? toPdfLibColor(border, colorType) : undefined,
      borderOpacity: border ? border.a : undefined,
      borderWidth: border ? (style?.borderWidth ?? 1) : 0,
    });
  }

  const colCount = Math.min(3, Math.max(1, Math.floor(columns || 1)));
  const gap = Math.max(0, columnGapPt ?? 12);
  const pad = style?.padding ?? 4;
  const innerW = Math.max(12, width - pad * 2);
  const innerH = Math.max(10, height - pad * 2);
  const colWidth = Math.max(8, (innerW - (colCount - 1) * gap) / colCount);
  const baseFontSize = style?.fontSize ?? 12;
  const lineHeightRatio = style?.lineHeight ?? 1.4;
  const baseLineHeight = baseFontSize * lineHeightRatio;

  const wrappedLines: IStyledSpanSegment[][] = [];
  let currentLine: IStyledSpanSegment[] = [];
  let currentLineWidth = 0;

  const pushCurrentLine = () => {
    wrappedLines.push(currentLine);
    currentLine = [];
    currentLineWidth = 0;
  };

  for (const span of spans) {
    if (!span.text) continue;
    const bold = span.bold ?? (style?.bold ?? style?.fontWeight === 'bold');
    const italic = span.italic ?? Boolean(style?.italic);
    const underline = span.underline ?? Boolean(style?.underline);
    const strikethrough = Boolean(
      span.strikeout ?? span.strikethrough ?? style?.strikeout ?? style?.strikethrough
    );
    const code = Boolean(span.code);
    const fontFamily = span.fontFamily ?? style?.fontFamily;
    const charSpacing =
      span.charSpacing ?? span.characterSpacing ?? style?.charSpacing ?? style?.characterSpacing ?? 0;
    const colorHex = span.fill ?? span.color ?? style?.fill ?? style?.color ?? '#1f2329';
    const fontSize = span.fontSize ?? (code ? Math.max(7, baseFontSize * 0.92) : baseFontSize);

    const parts = span.text.split('\n');
    for (let pIdx = 0; pIdx < parts.length; pIdx++) {
      if (pIdx > 0) {
        pushCurrentLine();
      }
      const part = parts[pIdx];
      if (!part) continue;

      let buf = '';
      let bufW = 0;
      const flushBuf = () => {
        if (!buf) return;
        currentLine.push({
          text: buf,
          fontFamily,
          bold,
          italic,
          underline,
          strikethrough,
          charSpacing,
          code,
          backgroundColorHex: span.backgroundColor,
          linkUrl: span.linkUrl,
          linkDest: span.linkDest,
          linkPageIndex: span.linkPageIndex,
          colorHex,
          fontSize,
          widthPt: bufW,
        });
        buf = '';
        bufW = 0;
      };

      for (const ch of part) {
        const chW = estimateCharWidthPt(ch, fontSize, bold, cjkState, code) + Math.max(0, charSpacing);
        if (currentLineWidth + chW > colWidth && (currentLine.length > 0 || buf.length > 0)) {
          flushBuf();
          pushCurrentLine();
        }
        buf += ch;
        bufW += chW;
        currentLineWidth += chW;
      }
      flushBuf();
    }
  }
  if (currentLine.length > 0 || wrappedLines.length === 0) {
    wrappedLines.push(currentLine);
  }

  const maxLinesPerCol = Math.max(1, Math.floor(innerH / baseLineHeight));
  const linesPerCol =
    colCount > 1
      ? Math.max(1, Math.min(maxLinesPerCol, Math.ceil(wrappedLines.length / colCount)))
      : maxLinesPerCol;

  const fontCache = new Map<string, PDFFont>();
  const getStdFont = async (
    bold: boolean,
    italic: boolean,
    code = false,
    fontFamily?: string
  ): Promise<PDFFont> => {
    const key = `${code ? 'C' : (fontFamily || 'S')}-${bold ? 'B' : 'N'}-${italic ? 'I' : 'R'}`;
    const existing = fontCache.get(key);
    if (existing) return existing;
    const stdName = code
      ? bold && italic
        ? StandardFonts.CourierBoldOblique
        : bold
          ? StandardFonts.CourierBold
          : italic
            ? StandardFonts.CourierOblique
            : StandardFonts.Courier
      : resolveStandardPdfFont(fontFamily, bold, italic);
    const embedded = await pdfDoc.embedFont(stdName);
    fontCache.set(key, embedded);
    return embedded;
  };

  for (let colIdx = 0; colIdx < colCount; colIdx++) {
    const colLines = wrappedLines.slice(colIdx * linesPerCol, (colIdx + 1) * linesPerCol);
    if (colLines.length === 0) break;
    const colLeft = left + pad + colIdx * (colWidth + gap);

    const colTextH = colLines.length * baseLineHeight;
    let firstBaselineFromTop = pad + baseFontSize * 0.85;
    if (style?.verticalAlign === 'middle' && colCount === 1) {
      firstBaselineFromTop = Math.max(pad + baseFontSize * 0.78, (height - colTextH) / 2 + baseFontSize * 0.82);
    } else if (style?.verticalAlign === 'bottom' && colCount === 1) {
      firstBaselineFromTop = Math.max(pad + baseFontSize * 0.78, height - pad - colTextH + baseFontSize * 0.85);
    }

    for (let lIdx = 0; lIdx < colLines.length; lIdx++) {
      const segs = colLines[lIdx];
      if (!segs.length) continue;
      const totalSegW = segs.reduce((s, seg) => s + seg.widthPt, 0);
      let segX = colLeft;
      if (style?.textAlign === 'center') {
        segX = colLeft + Math.max(0, (colWidth - totalSegW) / 2);
      } else if (style?.textAlign === 'right') {
        segX = colLeft + Math.max(0, colWidth - totalSegW);
      }
      const baselineY = pageHeight - top - (firstBaselineFromTop + lIdx * baseLineHeight);
      if (baselineY < pdfY - 2) break;

      for (const seg of segs) {
        if (seg.code || seg.backgroundColorHex) {
          const pillBg = parseHexColor(seg.backgroundColorHex ?? '#F3F5FF');
          if (pillBg) {
            page.drawRectangle({
              x: segX - 1,
              y: baselineY - seg.fontSize * 0.22,
              width: Math.max(2, seg.widthPt + 2),
              height: seg.fontSize * 1.15,
              color: toPdfLibColor(pillBg, colorType),
              opacity: pillBg.a,
            });
          }
        }

        const col = parseHexColor(seg.colorHex) ?? { r: 0.12, g: 0.14, b: 0.16, a: 1 };
        const pdfCol = toPdfLibColor(col, colorType);

        if ((hasNonAscii(seg.text) && cjkState) || cjkState?.mode === 'subset-ttf') {
          const { fontKey, activeSubset, usedDedicatedBold } = getOrRegisterPageCjkFontKey(
            page,
            cjkState,
            Boolean(seg.bold)
          );
          const hexStr = encodeVectorCjkLineHex(seg.text, cjkState, activeSubset);
          const fillOp =
            colorType === 'cmyk'
              ? (() => {
                  const cm = rgbToCmyk(col.r, col.g, col.b);
                  return setFillingCmykColor(cm.c, cm.m, cm.y, cm.k);
                })()
              : setFillingRgbColor(col.r, col.g, col.b);
          const boldOps: PDFOperator[] =
            seg.bold && !usedDedicatedBold
              ? [
                  PDFOperator.of('Tr' as any, [PDFNumber.of(2)]),
                  setLineWidth(Math.max(0.25, seg.fontSize * 0.032)),
                  colorType === 'cmyk'
                    ? (() => {
                        const cm = rgbToCmyk(col.r, col.g, col.b);
                        return setStrokingCmykColor(cm.c, cm.m, cm.y, cm.k);
                      })()
                    : setStrokingRgbColor(col.r, col.g, col.b),
                ]
              : [];
          const posOp = seg.italic
            ? PDFOperator.of('Tm' as any, [
                PDFNumber.of(1),
                PDFNumber.of(0),
                PDFNumber.of(0.2126),
                PDFNumber.of(1),
                PDFNumber.of(segX),
                PDFNumber.of(baselineY),
              ])
            : moveText(segX, baselineY);
          page.pushOperators(
            pushGraphicsState(),
            beginText(),
            ...(seg.charSpacing !== 0 ? [setCharacterSpacing(seg.charSpacing)] : []),
            fillOp,
            ...boldOps,
            setFontAndSize(fontKey, seg.fontSize),
            posOp,
            showText(PDFHexString.of(hexStr)),
            endText(),
            popGraphicsState()
          );
        } else if (hasNonAscii(seg.text)) {
          const pngBytes = renderTextToPngBytesInBrowser(seg.text, Math.max(8, seg.widthPt + 4), seg.fontSize * 1.35, {
            fontSize: seg.fontSize,
            fontFamily: seg.fontFamily,
            fontWeight: seg.bold ? 'bold' : 'normal',
            italic: seg.italic,
            color: seg.colorHex,
            padding: 0,
            lineHeight: 1.2,
          });
          if (pngBytes) {
            const img = await pdfDoc.embedPng(pngBytes);
            page.drawImage(img, {
              x: segX,
              y: baselineY - seg.fontSize * 0.2,
              width: Math.max(8, seg.widthPt + 4),
              height: seg.fontSize * 1.3,
            });
          } else {
            const stdFont = await getStdFont(seg.bold, seg.italic, seg.code, seg.fontFamily);
            page.drawText(seg.text.replace(/[^\x20-\x7E]/g, '?'), {
              x: segX,
              y: baselineY,
              size: seg.fontSize,
              font: stdFont,
              color: pdfCol,
              opacity: col.a,
            });
          }
        } else {
          const stdFont = await getStdFont(seg.bold, seg.italic, seg.code, seg.fontFamily);
          if (seg.charSpacing !== 0) {
            page.pushOperators(pushGraphicsState(), setCharacterSpacing(seg.charSpacing));
            page.drawText(seg.text, {
              x: segX,
              y: baselineY,
              size: seg.fontSize,
              font: stdFont,
              color: pdfCol,
              opacity: col.a,
            });
            page.pushOperators(popGraphicsState());
          } else {
            page.drawText(seg.text, {
              x: segX,
              y: baselineY,
              size: seg.fontSize,
              font: stdFont,
              color: pdfCol,
              opacity: col.a,
            });
          }
        }

        if (seg.underline) {
          page.drawLine({
            start: { x: segX, y: baselineY - 1.5 },
            end: { x: segX + seg.widthPt, y: baselineY - 1.5 },
            thickness: Math.max(0.6, seg.fontSize * 0.06),
            color: pdfCol,
            opacity: col.a,
          });
        }

        if (seg.strikethrough) {
          page.drawLine({
            start: { x: segX, y: baselineY + seg.fontSize * 0.28 },
            end: { x: segX + seg.widthPt, y: baselineY + seg.fontSize * 0.28 },
            thickness: Math.max(0.6, seg.fontSize * 0.06),
            color: pdfCol,
            opacity: col.a,
          });
        }

        if (seg.linkUrl || seg.linkDest || typeof seg.linkPageIndex === 'number') {
          extraOpts?.onInlineLink?.({
            left: segX,
            pdfY: baselineY - seg.fontSize * 0.22,
            width: Math.max(4, seg.widthPt),
            height: seg.fontSize * 1.18,
            linkUrl: seg.linkUrl,
            linkDest: seg.linkDest,
            linkPageIndex: seg.linkPageIndex,
          });
        }

        segX += seg.widthPt;
      }
    }
  }
}

function allocateUniqueAcroFieldName(rawKey: string, usedNames: Set<string>): string {
  const cleaned = (rawKey || 'field').trim().replace(/[\r\n\t]+/g, '_') || 'field';
  if (!usedNames.has(cleaned)) {
    usedNames.add(cleaned);
    return cleaned;
  }
  let suffix = 2;
  while (usedNames.has(`${cleaned}_${suffix}`)) {
    suffix++;
  }
  const disambiguated = `${cleaned}_${suffix}`;
  usedNames.add(disambiguated);
  return disambiguated;
}

/**
 * Formats a Bates legal stamp string for a 0-based page index (e.g. `YD-DOC-000001`).
 */
export function formatBatesNumber(batesConfig: IPdfBatesConfig, pageZeroIndex: number): string {
  const start = Math.max(0, Math.floor(batesConfig.startNumber ?? 1));
  const digits = Math.max(1, Math.min(16, Math.floor(batesConfig.digits ?? 6)));
  const seq = String(start + pageZeroIndex).padStart(digits, '0');
  return `${batesConfig.prefix ?? ''}${seq}${batesConfig.suffix ?? ''}`;
}

function maskRedactedTextContent(
  resolvedText: string,
  left: number,
  top: number,
  width: number,
  height: number,
  fontSize: number,
  pad: number,
  redactionRects: Array<{ left: number; top: number; width: number; height: number }>
): string {
  if (!resolvedText || redactionRects.length === 0) return resolvedText;
  const intersecting = redactionRects.filter((r) => rectsIntersect({ left, top, width, height }, r));
  if (intersecting.length === 0) return resolvedText;

  // Full horizontal coverage over the text box strips all text
  for (const r of intersecting) {
    if (r.left <= left + 4 && r.left + r.width >= left + width - 4 && r.top <= top + 4 && r.top + r.height >= top + height - 4) {
      return '';
    }
  }

  const lines = resolvedText.split('\n');
  const lineH = fontSize * 1.35;
  const maskedLines = lines.map((line, lIdx) => {
    if (!line) return '';
    const lineTop = top + pad + lIdx * lineH;
    const lineRect = { left, top: lineTop, width, height: Math.max(lineH, height / Math.max(1, lines.length)) };
    const lineHits = intersecting.filter((r) => rectsIntersect(lineRect, r));
    if (lineHits.length === 0) return line;

    let cursorX = left + pad;
    let kept = '';
    for (const ch of line) {
      const cp = ch.codePointAt(0) ?? 0x20;
      const charW = cp > 127 ? fontSize : fontSize * 0.54;
      const covered = lineHits.some((r) => !(cursorX + charW <= r.left || cursorX >= r.left + r.width));
      if (!covered) {
        kept += ch;
      }
      cursorX += charW;
    }
    return kept.trimEnd();
  });

  const joined = maskedLines.join('\n');
  return joined.trim() ? joined : '';
}

function attachPdfOutlinesTree(pdfDoc: PDFDocument, bookmarks: IPdfBookmarkItem[]): void {
  const allPages = pdfDoc.getPages();
  if (!bookmarks.length || allPages.length === 0) return;

  const outlinesRef = pdfDoc.context.nextRef();

  const buildSiblingChain = (
    items: IPdfBookmarkItem[],
    parentRef: PDFRef
  ): { firstRef: PDFRef; lastRef: PDFRef; totalCount: number } => {
    const itemRefs = items.map(() => pdfDoc.context.nextRef());
    let totalCount = 0;

    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      const selfRef = itemRefs[i];
      const clampedPageIdx = Math.max(0, Math.min(allPages.length - 1, Math.floor(item.pageIndex || 0)));
      const targetPage = allPages[clampedPageIdx];
      const effectiveTopOffset = item.topPt ?? item.topOffsetPt;
      const destY =
        effectiveTopOffset !== undefined
          ? Math.round(Math.max(0, targetPage.getHeight() - effectiveTopOffset) * 100) / 100
          : null;

      const destArray = pdfDoc.context.obj([targetPage.ref, PDFName.of('XYZ'), null, destY, null]);
      const dictObj: Record<string, any> = {
        Title: PDFHexString.fromText(item.title || 'Bookmark'),
        Parent: parentRef,
        Dest: destArray,
      };

      if (i > 0) dictObj.Prev = itemRefs[i - 1];
      if (i < items.length - 1) dictObj.Next = itemRefs[i + 1];

      let childCount = 0;
      if (item.children && item.children.length > 0) {
        const childChain = buildSiblingChain(item.children, selfRef);
        dictObj.First = childChain.firstRef;
        dictObj.Last = childChain.lastRef;
        dictObj.Count = childChain.totalCount;
        childCount = childChain.totalCount;
      }

      pdfDoc.context.assign(selfRef, pdfDoc.context.obj(dictObj));
      totalCount += 1 + childCount;
    }

    return {
      firstRef: itemRefs[0],
      lastRef: itemRefs[itemRefs.length - 1],
      totalCount,
    };
  };

  const rootChain = buildSiblingChain(bookmarks, outlinesRef);
  pdfDoc.context.assign(
    outlinesRef,
    pdfDoc.context.obj({
      Type: 'Outlines',
      First: rootChain.firstRef,
      Last: rootChain.lastRef,
      Count: rootChain.totalCount,
    })
  );
  pdfDoc.catalog.set(PDFName.of('Outlines'), outlinesRef);
}

interface IOcgLayerExportState {
  layer: IPdfLayer;
  ocgRef: PDFRef;
  propName: string;
}

interface ITaggedStructItem {
  pageRef: PDFRef;
  pageIndex: number;
  mcid: number;
  role: string;
  altText?: string;
  title?: string;
  elementId?: string;
}

function ensurePagePropertiesDict(pdfDoc: PDFDocument, pdfPage: PDFPage): PDFDict {
  pdfPage.node.normalize();
  const res = pdfPage.node.Resources()!;
  let props = pdfDoc.context.lookupMaybe(res.get(PDFName.of('Properties')), PDFDict);
  if (!props) {
    props = pdfDoc.context.obj({});
    res.set(PDFName.of('Properties'), props);
  }
  return props;
}

function attachOptionalContentLayers(
  pdfDoc: PDFDocument,
  layers: IPdfLayer[]
): Map<string, IOcgLayerExportState> {
  const map = new Map<string, IOcgLayerExportState>();
  if (!layers.length) return map;

  const allRefs: PDFRef[] = [];
  const onRefs: PDFRef[] = [];
  const offRefs: PDFRef[] = [];
  const lockedRefs: PDFRef[] = [];

  layers.forEach((layer, idx) => {
    const isVis = layer.visible !== false;
    const isPrint = layer.printable !== false;
    const ocgDict = pdfDoc.context.obj({
      Type: 'OCG',
      Name: PDFHexString.fromText(layer.name || layer.id),
      Intent: [PDFName.of('View'), PDFName.of('Design')],
      Usage: {
        View: { ViewState: PDFName.of(isVis ? 'ON' : 'OFF') },
        Print: { PrintState: PDFName.of(isPrint ? 'ON' : 'OFF') },
      },
    });
    const ocgRef = pdfDoc.context.register(ocgDict);
    allRefs.push(ocgRef);
    if (isVis) onRefs.push(ocgRef);
    else offRefs.push(ocgRef);
    if (layer.locked) lockedRefs.push(ocgRef);

    map.set(layer.id, {
      layer,
      ocgRef,
      propName: `OC_${idx}`,
    });
  });

  pdfDoc.catalog.set(
    PDFName.of('OCProperties'),
    pdfDoc.context.obj({
      OCGs: allRefs,
      D: {
        BaseState: PDFName.of('ON'),
        ON: onRefs,
        OFF: offRefs,
        Order: allRefs,
        Locked: lockedRefs,
      },
    })
  );

  return map;
}

function attachEmbeddedFileAttachments(pdfDoc: PDFDocument, attachments: IPdfAttachment[]): void {
  if (!attachments.length) return;
  const sorted = [...attachments].sort((a, b) => (a.fileName || '').localeCompare(b.fileName || ''));
  const namesArr: Array<PDFHexString | PDFRef> = [];

  for (const att of sorted) {
    const fileBytes = dataUriToBytes(att.dataBase64 || '');
    const subtypeSafe = (att.mimeType || 'application/octet-stream').replace(/\//g, '#2F');
    const efStream = pdfDoc.context.flateStream(fileBytes, {
      Type: 'EmbeddedFile',
      Subtype: PDFName.of(subtypeSafe),
      Params: {
        Size: fileBytes.byteLength,
      },
    });
    const efRef = pdfDoc.context.register(efStream);

    const filespecObj: Record<string, any> = {
      Type: 'Filespec',
      F: PDFString.of((att.fileName || 'attachment.bin').replace(/[^\x20-\x7E]/g, '_')),
      UF: PDFHexString.fromText(att.fileName || 'attachment.bin'),
      EF: {
        F: efRef,
        UF: efRef,
      },
    };
    if (att.description) {
      filespecObj.Desc = PDFHexString.fromText(att.description);
    }
    const filespecRef = pdfDoc.context.register(pdfDoc.context.obj(filespecObj));
    namesArr.push(PDFHexString.fromText(att.fileName || 'attachment.bin'), filespecRef);
  }

  const efTreeRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Names: namesArr,
    })
  );

  const existingNames = pdfDoc.context.lookupMaybe(pdfDoc.catalog.get(PDFName.of('Names')), PDFDict);
  if (existingNames) {
    existingNames.set(PDFName.of('EmbeddedFiles'), efTreeRef);
  } else {
    pdfDoc.catalog.set(
      PDFName.of('Names'),
      pdfDoc.context.obj({
        EmbeddedFiles: efTreeRef,
      })
    );
  }
}

function escapeXmlChars(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function attachPdfAComplianceMetadata(
  pdfDoc: PDFDocument,
  snapshot: IPdfUnitData,
  includePdfUa: boolean
): void {
  const isoNow = new Date().toISOString();
  const docTitle = escapeXmlChars(snapshot.name || 'Untitled PDF');
  const creator = snapshot.metadata?.sanitized ? '' : 'Univer PDFs';
  const uaNs = includePdfUa ? '\n      xmlns:pdfuaid="http://www.aiim.org/pdfua/ns/id/"' : '';
  const uaBody = includePdfUa ? '\n      <pdfuaid:part>1</pdfuaid:part>' : '';

  const xmpXml = [
    '<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>',
    '<x:xmpmeta xmlns:x="adobe:ns:meta/">',
    '  <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">',
    '    <rdf:Description rdf:about=""',
    '      xmlns:dc="http://purl.org/dc/elements/1.1/"',
    '      xmlns:xmp="http://ns.adobe.com/xap/1.0/"',
    `      xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/"${uaNs}>`,
    '      <dc:format>application/pdf</dc:format>',
    `      <dc:title><rdf:Alt><rdf:li xml:lang="x-default">${docTitle}</rdf:li></rdf:Alt></dc:title>`,
    ...(creator ? [`      <dc:creator><rdf:Seq><rdf:li>${escapeXmlChars(creator)}</rdf:li></rdf:Seq></dc:creator>`] : []),
    `      <xmp:CreateDate>${isoNow}</xmp:CreateDate>`,
    `      <xmp:ModifyDate>${isoNow}</xmp:ModifyDate>`,
    ...(creator ? [`      <xmp:CreatorTool>${escapeXmlChars(creator)}</xmp:CreatorTool>`] : []),
    '      <pdfaid:part>1</pdfaid:part>',
    `      <pdfaid:conformance>B</pdfaid:conformance>${uaBody}`,
    '    </rdf:Description>',
    '  </rdf:RDF>',
    '</x:xmpmeta>',
    '<?xpacket end="w"?>',
  ].join('\n');

  const xmpBytes = new TextEncoder().encode(xmpXml);
  const metadataStream = pdfDoc.context.stream(xmpBytes, {
    Type: 'Metadata',
    Subtype: 'XML',
    Length: xmpBytes.byteLength,
  });
  const metadataRef = pdfDoc.context.register(metadataStream);
  pdfDoc.catalog.set(PDFName.of('Metadata'), metadataRef);

  // Minimal sRGB ICC profile header descriptor stream for PDF/A-1b GTS_PDFA1 OutputIntent
  const srgbHeaderBytes = new TextEncoder().encode('sRGB IEC61966-2.1 ICC Output Profile');
  const iccStream = pdfDoc.context.flateStream(srgbHeaderBytes, {
    N: 3,
    Alternate: 'DeviceRGB',
  });
  const iccRef = pdfDoc.context.register(iccStream);
  const outputIntentRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'OutputIntent',
      S: 'GTS_PDFA1',
      OutputConditionIdentifier: PDFString.of('sRGB IEC61966-2.1'),
      RegistryName: PDFString.of('http://www.color.org'),
      Info: PDFString.of('sRGB IEC61966-2.1'),
      DestOutputProfile: iccRef,
    })
  );
  pdfDoc.catalog.set(PDFName.of('OutputIntents'), pdfDoc.context.obj([outputIntentRef]));
}

function resolveElementStructRole(el: IPdfPageElement): string {
  if (isInteractiveFormElement(el)) {
    return 'Form';
  }
  switch (el.type) {
    case PdfElementType.IMAGE:
    case PdfElementType.SVG:
    case PdfElementType.QRCODE:
    case PdfElementType.BARCODE:
    case PdfElementType.STAMP:
      return 'Figure';
    case PdfElementType.TABLE:
      return 'Table';
    case PdfElementType.LIST:
      return 'L';
    case PdfElementType.TEXT: {
      const fs = el.style?.fontSize ?? 12;
      const isBold = el.style?.fontWeight === 'bold';
      const hLevel = resolveHeadingLevelForText(fs, isBold, el.metadata);
      return hLevel ? `H${hLevel}` : 'P';
    }
    case PdfElementType.ANNOTATION:
      return 'Annot';
    default:
      return 'Div';
  }
}

function buildNestedChildStructElems(
  pdfDoc: PDFDocument,
  parentRef: PDFRef,
  pageRef: PDFRef | undefined,
  children: IPdfStructureTagNode[]
): PDFRef[] {
  const childRefs: PDFRef[] = [];
  for (const child of children) {
    const cRef = pdfDoc.context.nextRef();
    const nestedKids =
      child.children && child.children.length > 0
        ? buildNestedChildStructElems(pdfDoc, cRef, pageRef, child.children)
        : [];
    const cDict: Record<string, any> = {
      Type: 'StructElem',
      S: PDFName.of(child.role),
      P: parentRef,
      ...(pageRef ? { Pg: pageRef } : {}),
      ...(nestedKids.length > 0 ? { K: nestedKids } : {}),
    };
    if (child.altText) {
      cDict.Alt = PDFHexString.fromText(child.altText);
    }
    if (child.title) {
      cDict.T = PDFHexString.fromText(child.title);
    }
    if (child.text && nestedKids.length === 0) {
      cDict.ActualText = PDFHexString.fromText(child.text);
    }
    pdfDoc.context.assign(cRef, pdfDoc.context.obj(cDict));
    childRefs.push(cRef);
  }
  return childRefs;
}

function attachTaggedStructTreeRoot(
  pdfDoc: PDFDocument,
  snapshot: IPdfUnitData,
  items: ITaggedStructItem[],
  totalPages: number,
  explicitLang?: string
): void {
  const resolvedLang =
    normalizePdfBcp47Lang(
      explicitLang ??
        snapshot.document?.metadata?.lang ??
        snapshot.metadata?.lang ??
        snapshot.locale
    ) ?? 'zh-CN';

  pdfDoc.catalog.set(PDFName.of('Lang'), PDFString.of(resolvedLang));
  pdfDoc.catalog.set(PDFName.of('MarkInfo'), pdfDoc.context.obj({ Marked: PDFBool.True }));
  pdfDoc.catalog.set(PDFName.of('ViewerPreferences'), pdfDoc.context.obj({ DisplayDocTitle: PDFBool.True }));
  if (!snapshot.metadata?.sanitized && snapshot.name) {
    pdfDoc.setTitle(snapshot.name);
  }

  const readingOrderTree = buildPdfReadingOrderTree(snapshot);
  const readingOrderByElementKey = new Map<string, { orderIdx: number; node: IPdfStructureTagNode }>();
  readingOrderTree.forEach((node, idx) => {
    if (node.elementId) {
      readingOrderByElementKey.set(`${node.pageIndex}:${node.elementId}`, { orderIdx: idx, node });
    }
  });

  // Sort items on the same page according to reading order while keeping MCID -> ParentTree exact
  const sortedItems = [...items].sort((a, b) => {
    if (a.pageIndex !== b.pageIndex) return a.pageIndex - b.pageIndex;
    const ordA = a.elementId
      ? (readingOrderByElementKey.get(`${a.pageIndex}:${a.elementId}`)?.orderIdx ?? 1e6 + a.mcid)
      : 1e6 + a.mcid;
    const ordB = b.elementId
      ? (readingOrderByElementKey.get(`${b.pageIndex}:${b.elementId}`)?.orderIdx ?? 1e6 + b.mcid)
      : 1e6 + b.mcid;
    return ordA - ordB;
  });

  const structTreeRootRef = pdfDoc.context.nextRef();
  const docElemRef = pdfDoc.context.nextRef();
  const childElemRefs: PDFRef[] = [];
  const byPageMcid = new Map<number, PDFRef[]>();

  for (const item of sortedItems) {
    const elemRef = pdfDoc.context.nextRef();
    const treeNode = item.elementId
      ? readingOrderByElementKey.get(`${item.pageIndex}:${item.elementId}`)?.node
      : undefined;
    const nestedChildRefs =
      treeNode?.children && treeNode.children.length > 0
        ? buildNestedChildStructElems(pdfDoc, elemRef, item.pageRef, treeNode.children)
        : [];

    const elemDict: Record<string, any> = {
      Type: 'StructElem',
      S: PDFName.of(item.role),
      P: docElemRef,
      Pg: item.pageRef,
      K:
        nestedChildRefs.length > 0
          ? [PDFNumber.of(item.mcid), ...nestedChildRefs]
          : PDFNumber.of(item.mcid),
    };
    const effAltText = item.altText ?? treeNode?.altText;
    if (effAltText) {
      elemDict.Alt = PDFHexString.fromText(effAltText);
    }
    if (item.title) {
      elemDict.T = PDFHexString.fromText(item.title);
    }
    pdfDoc.context.assign(elemRef, pdfDoc.context.obj(elemDict));
    childElemRefs.push(elemRef);

    let pageArr = byPageMcid.get(item.pageIndex);
    if (!pageArr) {
      pageArr = [];
      byPageMcid.set(item.pageIndex, pageArr);
    }
    pageArr[item.mcid] = elemRef;
  }

  // Also include native-span reading-order nodes when no MCID overlay elements were emitted
  if (childElemRefs.length === 0 && readingOrderTree.length > 0) {
    const pdfPages = pdfDoc.getPages();
    for (const node of readingOrderTree) {
      const spRef = pdfDoc.context.nextRef();
      const pgRef = pdfPages[Math.min(Math.max(0, node.pageIndex), Math.max(0, pdfPages.length - 1))]?.ref;
      const nestedKids =
        node.children && node.children.length > 0
          ? buildNestedChildStructElems(pdfDoc, spRef, pgRef, node.children)
          : [];
      const spDict: Record<string, any> = {
        Type: 'StructElem',
        S: PDFName.of(node.role),
        P: docElemRef,
        ...(pgRef ? { Pg: pgRef } : {}),
        ...(nestedKids.length > 0 ? { K: nestedKids } : {}),
        ...(node.altText ? { Alt: PDFHexString.fromText(node.altText) } : {}),
        ...(node.title ? { T: PDFHexString.fromText(node.title) } : {}),
        ...(node.text ? { ActualText: PDFHexString.fromText(node.text) } : {}),
      };
      pdfDoc.context.assign(spRef, pdfDoc.context.obj(spDict));
      childElemRefs.push(spRef);
    }
  }

  pdfDoc.context.assign(
    docElemRef,
    pdfDoc.context.obj({
      Type: 'StructElem',
      S: PDFName.of('Document'),
      P: structTreeRootRef,
      Lang: PDFString.of(resolvedLang),
      K: childElemRefs,
    })
  );

  const numsList: Array<PDFNumber | PDFArray> = [];
  for (let p = 0; p < totalPages; p++) {
    const refsForPage = (byPageMcid.get(p) ?? []).filter(Boolean);
    numsList.push(PDFNumber.of(p), pdfDoc.context.obj(refsForPage));
  }
  const parentTreeRef = pdfDoc.context.register(pdfDoc.context.obj({ Nums: numsList }));
  const roleMapRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Document: PDFName.of('Document'),
      H1: PDFName.of('H1'),
      H2: PDFName.of('H2'),
      H3: PDFName.of('H3'),
      H4: PDFName.of('H4'),
      P: PDFName.of('P'),
      Table: PDFName.of('Table'),
      TR: PDFName.of('TR'),
      TH: PDFName.of('TH'),
      TD: PDFName.of('TD'),
      L: PDFName.of('L'),
      LI: PDFName.of('LI'),
      Figure: PDFName.of('Figure'),
      Form: PDFName.of('Form'),
    })
  );

  pdfDoc.context.assign(
    structTreeRootRef,
    pdfDoc.context.obj({
      Type: 'StructTreeRoot',
      K: [docElemRef],
      ParentTree: parentTreeRef,
      ParentTreeNextKey: totalPages,
      RoleMap: roleMapRef,
    })
  );
  pdfDoc.catalog.set(PDFName.of('StructTreeRoot'), structTreeRootRef);
}

function pruneUnreferencedObjectsAndCompressStreams(pdfDoc: PDFDocument): void {
  // Compress any uncompressed non-Metadata PDFStream objects with FlateDecode
  for (const [ref, obj] of pdfDoc.context.enumerateIndirectObjects()) {
    if (obj instanceof PDFRawStream) {
      const typeName = obj.dict.get(PDFName.of('Type'));
      const isMetadata = typeName instanceof PDFName && typeName.decodeText() === 'Metadata';
      const hasFilter = Boolean(obj.dict.get(PDFName.of('Filter')));
      if (!isMetadata && !hasFilter && obj.contents.byteLength > 64) {
        const compressed = pdfDoc.context.flateStream(obj.contents);
        for (const [k, v] of obj.dict.entries()) {
          const keyStr = k.decodeText();
          if (keyStr !== 'Length' && keyStr !== 'Filter') {
            compressed.dict.set(k, v);
          }
        }
        pdfDoc.context.assign(ref, compressed);
      }
    }
  }

  // Mark-and-sweep reachable PDFRef graph starting from trailer roots
  const reachable = new Set<string>();
  const refToString = (r: PDFRef) => `${r.objectNumber}:${r.generationNumber}`;

  const visit = (node: unknown) => {
    if (!node) return;
    if (node instanceof PDFRef) {
      const key = refToString(node);
      if (reachable.has(key)) return;
      reachable.add(key);
      visit(pdfDoc.context.lookup(node));
      return;
    }
    if (node instanceof PDFDict) {
      for (const [, val] of node.entries()) {
        visit(val);
      }
      return;
    }
    if (node instanceof PDFArray) {
      for (let i = 0; i < node.size(); i++) {
        visit(node.get(i));
      }
      return;
    }
    if (node instanceof PDFRawStream || node instanceof PDFStream) {
      visit(node.dict);
    }
  };

  visit(pdfDoc.context.trailerInfo.Root);
  visit(pdfDoc.context.trailerInfo.Info);
  visit(pdfDoc.context.trailerInfo.Encrypt);

  for (const [ref] of pdfDoc.context.enumerateIndirectObjects()) {
    if (!reachable.has(refToString(ref))) {
      pdfDoc.context.delete(ref);
    }
  }
}

async function drawInvisibleSearchableOcrSpans(
  pdfDoc: PDFDocument,
  pdfPage: PDFPage,
  pageHeight: number,
  spans: IPdfNativeTextSpan[],
  cjkState: IVectorCjkEmbedState | null
): Promise<void> {
  if (!spans.length) return;
  let helvFont: PDFFont | null = null;
  let localCjkState = cjkState;

  for (const span of spans) {
    const txt = (span.text || '').trim();
    if (!txt) continue;
    const fs = Math.max(4, span.fontSize || span.height * 0.8 || 10);
    const baselineY = Math.max(2, pageHeight - span.top - fs * 0.85);

    if (hasNonAscii(txt)) {
      if (!localCjkState) {
        localCjkState = initVectorCjkEmbedState(pdfDoc, {} as IPdfUnitData, undefined, {
          cjkTextMode: 'cid-vector',
        });
      }
      const { fontKey } = getOrRegisterPageCjkFontKey(pdfPage, localCjkState!);
      const hexStr = encodeVectorCjkLineHex(txt, localCjkState!);
      pdfPage.pushOperators(
        pushGraphicsState(),
        beginText(),
        PDFOperator.of('Tr' as any, [PDFNumber.of(3)]),
        setFontAndSize(fontKey, fs),
        moveText(span.left, baselineY),
        showText(PDFHexString.of(hexStr)),
        endText(),
        popGraphicsState()
      );
    } else {
      if (!helvFont) {
        helvFont = await pdfDoc.embedFont(StandardFonts.Helvetica);
      }
      const fontKey = pdfPage.node.newFontDictionary('FOcr', helvFont.ref);
      const asciiHex = Array.from(txt)
        .map((c) => (c.charCodeAt(0) & 0xff).toString(16).padStart(2, '0').toUpperCase())
        .join('');
      pdfPage.pushOperators(
        pushGraphicsState(),
        beginText(),
        PDFOperator.of('Tr' as any, [PDFNumber.of(3)]),
        setFontAndSize(fontKey, fs),
        moveText(span.left, baselineY),
        showText(PDFHexString.of(asciiHex)),
        endText(),
        popGraphicsState()
      );
    }
  }
}

async function drawPageHeaderAndFooter(
  pdfDoc: PDFDocument,
  pdfPage: PDFPage,
  pageWidth: number,
  pageHeight: number,
  cfg: IPdfHeaderFooterConfig,
  pageCtx: { pageNumber: number; totalPages: number },
  docTitle: string,
  effectiveData: Record<string, unknown> | undefined,
  cjkState: IVectorCjkEmbedState | null
): Promise<void> {
  const margin = Math.max(12, cfg.marginPt ?? 20);
  const fs = Math.max(6, Math.min(18, cfg.fontSize ?? 9));
  const color = cfg.color ?? '#4E5565';
  const dateStr = new Date().toISOString().slice(0, 10);
  const expandHf = (raw?: string) => {
    if (!raw) return '';
    return resolveTemplateString(raw, undefined, effectiveData, pageCtx)
      .replace(/\{\{\s*title\s*\}\}/gi, docTitle)
      .replace(/\{\{\s*date\s*\}\}/gi, dateStr);
  };

  const slots: Array<{ text: string; top: number; align: 'left' | 'center' | 'right' }> = [
    { text: expandHf(cfg.headerLeft), top: margin * 0.45, align: 'left' },
    { text: expandHf(cfg.headerCenter), top: margin * 0.45, align: 'center' },
    { text: expandHf(cfg.headerRight), top: margin * 0.45, align: 'right' },
    { text: expandHf(cfg.footerLeft), top: Math.max(4, pageHeight - margin - fs * 0.6), align: 'left' },
    { text: expandHf(cfg.footerCenter), top: Math.max(4, pageHeight - margin - fs * 0.6), align: 'center' },
    { text: expandHf(cfg.footerRight), top: Math.max(4, pageHeight - margin - fs * 0.6), align: 'right' },
  ];

  const usableW = Math.max(40, pageWidth - margin * 2);
  for (const s of slots) {
    if (!s.text.trim()) continue;
    await drawTextBox(
      pdfDoc,
      pdfPage,
      pageHeight,
      s.text,
      margin,
      s.top,
      usableW,
      fs + 6,
      {
        fontSize: fs,
        color,
        textAlign: s.align,
        verticalAlign: 'middle',
        padding: 0,
      },
      cjkState,
      { noWrapSingleLine: true }
    );
  }
}

/**
 * Compiles a Univer `IPdfUnitData` snapshot (plus optional dataset values & export options) into standard PDF bytes.
 */
export async function exportPdfBytes(
  snapshot: IPdfUnitData,
  runtimeData?: Record<string, unknown>,
  options?: IPdfExportOptions
): Promise<Uint8Array> {
  const throwIfExportAborted = () => {
    if (options?.signal?.aborted) {
      throw typeof DOMException === 'function'
        ? new DOMException('The operation was aborted.', 'AbortError')
        : Object.assign(new Error('The operation was aborted.'), { name: 'AbortError' });
    }
  };
  throwIfExportAborted();

  const effectiveData = runtimeData ?? snapshot.metadata?.sampleData;
  const excludeBasePdf = Boolean(snapshot.metadata?.excludeBasePdfOnExport);
  const wmCfg: IPdfWatermarkConfig | undefined = snapshot.metadata?.watermarkConfig;
  const watermarkText =
    wmCfg?.enabled === false
      ? ''
      : String(wmCfg?.text ?? snapshot.metadata?.watermarkText ?? '').trim();
  const headerFooterConfig: IPdfHeaderFooterConfig | undefined = snapshot.metadata?.headerFooterConfig;
  const startPageOffset = Math.max(1, Number(snapshot.metadata?.startPageNumber ?? 1) || 1);
  const interactiveForm = Boolean(options?.interactiveForm ?? options?.exportAcroForm);
  const pdfACompliant = Boolean(
    options?.pdfACompliant ?? snapshot.pdfACompliant ?? snapshot.metadata?.pdfACompliant
  );
  const accessibilityTagged = Boolean(
    options?.taggedPdf ??
      options?.accessibilityTagged ??
      snapshot.accessibilityTagged ??
      snapshot.document?.metadata?.taggedPdf ??
      snapshot.metadata?.taggedPdf ??
      snapshot.metadata?.accessibilityTagged
  );
  const optimizeSize = Boolean(options?.optimizeSize);

  const preResolvedFonts = await resolveRenderFontsForExport(snapshot, effectiveData, options);
  throwIfExportAborted();

  const pdfDoc = await PDFDocument.create();
  if (snapshot.metadata?.sanitized) {
    pdfDoc.setTitle('');
    pdfDoc.setAuthor('');
    pdfDoc.setSubject('');
    pdfDoc.setKeywords([]);
    pdfDoc.setCreator('');
    pdfDoc.setProducer('');
  } else {
    pdfDoc.setProducer('Univer PDF Engine (@yudaocode/univer-pdfs)');
    pdfDoc.setCreator('Univer PDF Engine (@yudaocode/univer-pdfs)');
  }
  const fixedDateRaw = options?.render?.creationDate;
  if (fixedDateRaw !== undefined) {
    const fixedDate = fixedDateRaw instanceof Date ? fixedDateRaw : new Date(fixedDateRaw);
    if (!Number.isNaN(fixedDate.getTime())) {
      pdfDoc.setCreationDate(fixedDate);
      pdfDoc.setModificationDate(fixedDate);
    }
  }
  const cjkState = initVectorCjkEmbedState(pdfDoc, snapshot, effectiveData, options, preResolvedFonts);
  const ocgLayerMap = attachOptionalContentLayers(pdfDoc, snapshot.layers ?? []);
  const taggedStructItems: ITaggedStructItem[] = [];
  const usedAcroFieldNames = new Set<string>();
  let acroHelveticaFont: PDFFont | null = null;
  let acroCjkState: IVectorCjkEmbedState | null = cjkState;
  let hasAnyAcroWidget = false;

  const snapTo90 = (angle?: number): 0 | 90 | 180 | 270 => {
    if (!angle || !Number.isFinite(angle)) return 0;
    const norm = (((Math.round(angle / 90) * 90) % 360) + 360) % 360;
    if (norm === 90 || norm === 180 || norm === 270) return norm;
    return 0;
  };

  const fmtPdfNum = (n: number): string => {
    const r = Math.round(n * 1000) / 1000;
    return Object.is(r, -0) ? '0' : String(r);
  };

  const ensureAcroHelvetica = async (): Promise<PDFFont> => {
    if (!acroHelveticaFont) {
      acroHelveticaFont = await getOrEmbedStandardFont(pdfDoc, StandardFonts.Helvetica);
    }
    return acroHelveticaFont;
  };

  const ensureAcroCjkState = (): IVectorCjkEmbedState => {
    if (!acroCjkState) {
      const hasCustomFont =
        Boolean(options?.customFontBytes && options.customFontBytes.byteLength > 0) ||
        Boolean(
          snapshot?.resourceBindings &&
            Object.values(snapshot.resourceBindings).some((b) => b.type === 'font' && Boolean(b.dataUri))
        );
      acroCjkState = initVectorCjkEmbedState(pdfDoc, snapshot, effectiveData, {
        ...options,
        cjkTextMode: hasCustomFont ? 'subset-ttf' : 'cid-vector',
      })!;
    }
    return acroCjkState;
  };

  const buildCjkWidgetAppearanceRef = (
    wPt: number,
    hPt: number,
    rotDeg: 0 | 90 | 180 | 270,
    valueText: string,
    opts: {
      fontSize: number;
      multiline?: boolean;
      isDropdown?: boolean;
      align?: 'left' | 'center' | 'right' | 'justify';
      characterSpacing?: number;
      bg: { r: number; g: number; b: number };
      border: { r: number; g: number; b: number };
      borderWidth: number;
      txtCol: { r: number; g: number; b: number };
    }
  ): PDFRef => {
    const state = ensureAcroCjkState();
    const swapped = rotDeg === 90 || rotDeg === 270;
    const boxW = Math.max(4, swapped ? hPt : wPt);
    const boxH = Math.max(4, swapped ? wPt : hPt);
    const matrix =
      rotDeg === 90
        ? [0, 1, -1, 0, wPt, 0]
        : rotDeg === 180
          ? [-1, 0, 0, -1, wPt, hPt]
          : rotDeg === 270
            ? [0, -1, 1, 0, 0, hPt]
            : [1, 0, 0, 1, 0, 0];

    const cmds: string[] = [];
    cmds.push(
      `q ${fmtPdfNum(opts.bg.r)} ${fmtPdfNum(opts.bg.g)} ${fmtPdfNum(opts.bg.b)} rg 0 0 ${fmtPdfNum(boxW)} ${fmtPdfNum(boxH)} re f Q`
    );
    const bw = Math.max(0, opts.borderWidth);
    if (bw > 0) {
      const half = bw / 2;
      cmds.push(
        `q ${fmtPdfNum(bw)} w ${fmtPdfNum(opts.border.r)} ${fmtPdfNum(opts.border.g)} ${fmtPdfNum(opts.border.b)} RG ${fmtPdfNum(half)} ${fmtPdfNum(half)} ${fmtPdfNum(Math.max(1, boxW - bw))} ${fmtPdfNum(Math.max(1, boxH - bw))} re S Q`
      );
    }
    if (opts.isDropdown && boxW > 18) {
      const cx = boxW - 9;
      const cy = boxH / 2;
      cmds.push(
        `q 0.35 0.41 0.5 rg ${fmtPdfNum(cx - 3)} ${fmtPdfNum(cy + 1.6)} m ${fmtPdfNum(cx + 3)} ${fmtPdfNum(cy + 1.6)} l ${fmtPdfNum(cx)} ${fmtPdfNum(cy - 2)} l h f Q`
      );
    }

    cmds.push('/Tx BMC');
    if (valueText) {
      const pad = 3;
      const rightPad = opts.isDropdown ? 14 : pad;
      const innerW = Math.max(4, boxW - pad - rightPad);
      const fs = Math.max(6, Math.min(opts.fontSize, boxH - 3));
      const tc = opts.characterSpacing ?? 0;
      const lineH = fs * 1.32;

      const lines: string[] = [];
      if (!opts.multiline) {
        lines.push(valueText.replace(/\r?\n/g, ' '));
      } else {
        for (const para of valueText.split('\n')) {
          if (!para) {
            lines.push('');
            continue;
          }
          let cur = '';
          for (const ch of para) {
            const next = cur + ch;
            if (measureVectorCjkLine(next, fs, state, tc) > innerW && cur.length > 0) {
              lines.push(cur);
              cur = ch;
            } else {
              cur = next;
            }
          }
          if (cur) lines.push(cur);
        }
      }

      cmds.push(
        `q ${fmtPdfNum(Math.max(0, pad - 1))} 1 ${fmtPdfNum(Math.max(2, boxW - pad - rightPad + 2))} ${fmtPdfNum(Math.max(2, boxH - 2))} re W n`
      );
      const firstBaseFromTop = opts.multiline
        ? pad + fs * 0.85
        : Math.max(pad + fs * 0.72, (boxH - fs * 0.78) / 2 + fs * 0.74);

      for (let i = 0; i < lines.length; i++) {
        const ln = lines[i];
        if (!ln) continue;
        const lw = measureVectorCjkLine(ln, fs, state, tc);
        let dx = pad;
        if (opts.align === 'center') {
          dx = pad + Math.max(0, (innerW - lw) / 2);
        } else if (opts.align === 'right') {
          dx = pad + Math.max(0, innerW - lw);
        }
        const dy = opts.multiline
          ? boxH - (firstBaseFromTop + i * lineH)
          : Math.max(2, (boxH - fs * 0.76) / 2);
        if (opts.multiline && dy < 1) break;
        const hexStr = encodeVectorCjkLineHex(ln, state);
        cmds.push(
          `BT ${fmtPdfNum(opts.txtCol.r)} ${fmtPdfNum(opts.txtCol.g)} ${fmtPdfNum(opts.txtCol.b)} rg /FCjk ${fmtPdfNum(fs)} Tf ${tc !== 0 ? `${fmtPdfNum(tc)} Tc ` : ''}${fmtPdfNum(dx)} ${fmtPdfNum(dy)} Td <${hexStr}> Tj ET`
        );
      }
      cmds.push('Q');
    }
    cmds.push('EMC');

    const stream = pdfDoc.context.flateStream(cmds.join('\n'), {
      Type: 'XObject',
      Subtype: 'Form',
      FormType: 1,
      BBox: [0, 0, boxW, boxH],
      Matrix: matrix,
      Resources: {
        Font: {
          FCjk: state.type0FontRef,
        },
      },
    });
    return pdfDoc.context.register(stream);
  };

  const buildSignatureWidgetAppearanceRef = async (
    sigEl: IPdfSignatureElement,
    wPt: number,
    hPt: number,
    rotDeg: 0 | 90 | 180 | 270
  ): Promise<PDFRef> => {
    const swapped = rotDeg === 90 || rotDeg === 270;
    const boxW = Math.max(8, swapped ? hPt : wPt);
    const boxH = Math.max(8, swapped ? wPt : hPt);
    const matrix =
      rotDeg === 90
        ? [0, 1, -1, 0, wPt, 0]
        : rotDeg === 180
          ? [-1, 0, 0, -1, wPt, hPt]
          : rotDeg === 270
            ? [0, -1, 1, 0, 0, hPt]
            : [1, 0, 0, 1, 0, 0];

    const isSigned = Boolean(sigEl.signerName || sigEl.signatureDataUri);
    const cmds: string[] = [
      `q 0.98 0.985 0.995 rg 0 0 ${fmtPdfNum(boxW)} ${fmtPdfNum(boxH)} re f Q`,
      `q 0.9 w 0.55 0.62 0.72 RG ${isSigned ? '[] 0 d' : '[3 2] 0 d'} 0.45 0.45 ${fmtPdfNum(Math.max(1, boxW - 0.9))} ${fmtPdfNum(Math.max(1, boxH - 0.9))} re S Q`,
      `q 0.65 w 0.45 0.52 0.62 RG 6 8 m ${fmtPdfNum(Math.max(12, boxW - 6))} 8 l S Q`,
    ];

    const resourcesObj: Record<string, any> = {};
    const sigImgEntry = sigEl.signatureDataUri
      ? await embedImageWithMetaFromSrc(pdfDoc, sigEl.signatureDataUri)
      : null;

    if (sigImgEntry) {
      resourcesObj.XObject = { ImSig: sigImgEntry.image.ref };
      const imgW = Math.max(12, boxW - 8);
      const imgH = Math.max(10, boxH - 12);
      cmds.push(`q ${fmtPdfNum(imgW)} 0 0 ${fmtPdfNum(imgH)} 4 9 cm /ImSig Do Q`);
    } else {
      const sigLabel = sigEl.signerName
        ? `Signed: ${sigEl.signerName}${sigEl.signedAt ? ` (${sigEl.signedAt.slice(0, 10)})` : ''}`
        : (sigEl.label || 'Signature');
      const fs = Math.min(9.5, Math.max(6.5, (boxH - 10) * 0.45));
      const col = sigEl.signerName
        ? { r: 0.106, g: 0.11, b: 0.122 }
        : { r: 0.306, g: 0.333, b: 0.396 };
      const dy = Math.max(10, (boxH + 4) / 2 - fs * 0.35);

      if (hasNonAscii(sigLabel)) {
        const state = ensureAcroCjkState();
        resourcesObj.Font = { FCjk: state.type0FontRef };
        const hexStr = encodeVectorCjkLineHex(sigLabel, state);
        cmds.push(
          `BT ${fmtPdfNum(col.r)} ${fmtPdfNum(col.g)} ${fmtPdfNum(col.b)} rg /FCjk ${fmtPdfNum(fs)} Tf 6 ${fmtPdfNum(dy)} Td <${hexStr}> Tj ET`
        );
      } else {
        const helv = await ensureAcroHelvetica();
        resourcesObj.Font = { Helv: helv.ref };
        const asciiHex = Array.from(sigLabel)
          .map((c) => (c.charCodeAt(0) & 0xff).toString(16).padStart(2, '0').toUpperCase())
          .join('');
        cmds.push(
          `BT ${fmtPdfNum(col.r)} ${fmtPdfNum(col.g)} ${fmtPdfNum(col.b)} rg /Helv ${fmtPdfNum(fs)} Tf 6 ${fmtPdfNum(dy)} Td <${asciiHex}> Tj ET`
        );
      }
    }

    const stream = pdfDoc.context.flateStream(cmds.join('\n'), {
      Type: 'XObject',
      Subtype: 'Form',
      FormType: 1,
      BBox: [0, 0, boxW, boxH],
      Matrix: matrix,
      Resources: resourcesObj,
    });
    return pdfDoc.context.register(stream);
  };

  let sourcePdfDoc: PDFDocument | null = null;
  if (!excludeBasePdf && snapshot.sourceDocumentRef?.dataUri) {
    try {
      const srcBytes = dataUriToBytes(snapshot.sourceDocumentRef.dataUri);
      sourcePdfDoc = await PDFDocument.load(srcBytes);
    } catch {
      sourcePdfDoc = null;
    }
  }

  const offsetXPt = options?.printerOffsetXMm ? mmToPt(options.printerOffsetXMm) : 0;
  const offsetYPt = options?.printerOffsetYMm ? mmToPt(options.printerOffsetYMm) : 0;

  interface ITableFlowPagePlan {
    aboveOnceIds: Set<string>;
    trailingIds: Set<string>;
    trailingTargetChunk: number;
    topOverrides: Record<string, number>;
    continuationTableTop: number;
  }

  interface IPhysicalPagePlan {
    pageId: string;
    chunkIndex: number;
    tableChunksByElementId: Record<string, IPdfTablePageChunk[]>;
    listChunksByElementId: Record<string, IPdfListPageChunk[]>;
    dynamicSplitRanges?: IDynamicLayoutSplitRange[];
    tableFlowPlan?: ITableFlowPagePlan;
  }

  const docMarginsPt = snapshot.document.margins;
  const marginTopPt = docMarginsPt ? Math.max(0, docMarginsPt[0] || 0) : 0;
  const marginBottomPt = docMarginsPt ? Math.max(0, docMarginsPt[2] || 0) : 0;
  const staticSchemaElements: IPdfPageElement[] =
    snapshot.document.metadata?.staticSchemaElements ??
    snapshot.metadata?.staticSchemaElements ??
    [];

  const physicalPlan: IPhysicalPagePlan[] = [];
  for (const pageId of snapshot.document.pageOrder) {
    const pageMeta = snapshot.document.pages[pageId];
    if (!pageMeta) continue;
    const estSize = pageMeta.pageSize ?? snapshot.document.pageSize;
    const map = snapshot.editState.elementsByPage[pageId] ?? {};
    const order = snapshot.editState.elementOrderByPage[pageId] ?? Object.keys(map);
    const tableChunksByElementId: Record<string, IPdfTablePageChunk[]> = {};
    const listChunksByElementId: Record<string, IPdfListPageChunk[]> = {};
    let maxChunksOnPage = 1;
    let primaryPaginatedTable: IPdfTableElement | null = null;

    const visibleElements: IPdfPageElement[] = [];
    let hasExpandText = false;

    for (const elementId of order) {
      const el = map[elementId];
      if (!el || el.hidden) continue;
      visibleElements.push(el);
      if (el.type === PdfElementType.TEXT && el.overflow === 'expand') {
        hasExpandText = true;
      }
      if (el.type === PdfElementType.TABLE) {
        const rawRows = resolveDynamicTableRawRows(el, effectiveData);
        const chunks = paginatePdfTableRows(el, rawRows, estSize.height, {
          marginTopPt,
          marginBottomPt,
          tablePagination: options?.render?.tablePagination ?? el.pagination,
          repeatHeader: options?.render?.repeatHeader ?? el.repeatHeader,
          onOverflow: ({ capacityRows, actualRows, overflowRows }) => {
            options?.render?.onWarning?.({
              code: 'TABLE_OVERFLOW',
              pageId,
              elementId,
              message: `表格 ${elementId} 数据行数（${actualRows}）超出单页可容纳行数（${capacityRows}），已截断超出 ${overflowRows} 行`,
              details: {
                pageId,
                elementId,
                capacityRows,
                actualRows,
                overflowRows,
              },
            });
          },
        });
        tableChunksByElementId[elementId] = chunks;
        if (chunks.length > maxChunksOnPage) {
          maxChunksOnPage = chunks.length;
        }
        if (chunks.length > 1 && !primaryPaginatedTable) {
          primaryPaginatedTable = el;
        }
      }
      if (el.type === PdfElementType.LIST && el.overflow !== 'clip') {
        const preResolvedItems = (el.items ?? []).map((item) =>
          resolveTemplateString(item, undefined, effectiveData)
        );
        const listChunks = paginatePdfListItems(
          el,
          preResolvedItems,
          estSize.height,
          marginTopPt || 36,
          marginBottomPt || 24
        );
        listChunksByElementId[elementId] = listChunks;
        if (listChunks.length > maxChunksOnPage) {
          maxChunksOnPage = listChunks.length;
        }
      }
    }

    let dynamicSplitRanges: IDynamicLayoutSplitRange[] | undefined;
    if (hasExpandText) {
      const resolvedTextsById: Record<string, string> = {};
      for (const el of visibleElements) {
        if (el.type === PdfElementType.TEXT) {
          const formKey = el.formFieldName || el.fieldKey || el.bindingField;
          resolvedTextsById[el.id] = resolveTemplateString(el.content, formKey, effectiveData);
        }
      }
      dynamicSplitRanges = computeDynamicLayoutSplitRanges(visibleElements, ptToMm(estSize.height), {
        marginTopMm: ptToMm(marginTopPt),
        marginBottomMm: ptToMm(marginBottomPt),
        resolvedTextsById,
      });
      if (dynamicSplitRanges.length > maxChunksOnPage) {
        maxChunksOnPage = dynamicSplitRanges.length;
      }
    }

    let tableFlowPlan: ITableFlowPagePlan | undefined;
    if (primaryPaginatedTable && !hasExpandText) {
      const tChunks = tableChunksByElementId[primaryPaginatedTable.id] ?? [];
      if (tChunks.length > 1) {
        const origTop = primaryPaginatedTable.transform.top;
        const origBot = origTop + primaryPaginatedTable.transform.height;
        const aboveOnceIds = new Set<string>();
        const trailingEls: IPdfPageElement[] = [];
        let hasRepeatingAbove = false;

        for (const other of visibleElements) {
          if (other.id === primaryPaginatedTable.id) continue;
          if (other.type === PdfElementType.TABLE || other.type === PdfElementType.LIST) continue;
          const isPageTokenBanner =
            other.type === PdfElementType.TEXT &&
            /\{\{\s*(?:page|totalPages)\s*\}\}/.test(other.content || '');
          if (isPageTokenBanner) {
            if (other.transform.top < origTop) {
              hasRepeatingAbove = true;
            }
            continue;
          }
          if (other.transform.top < origTop) {
            aboveOnceIds.add(other.id);
          } else {
            trailingEls.push(other);
          }
        }

        const continuationTableTop = hasRepeatingAbove
          ? origTop
          : Math.max(24, marginTopPt || 36);
        const lastTableChunkIdx = tChunks.length - 1;
        const lastChunk = tChunks[lastTableChunkIdx];
        const effRepeatHdr = options?.render?.repeatHeader ?? primaryPaginatedTable.repeatHeader ?? true;
        const lastShowHead =
          primaryPaginatedTable.showHead !== false && (lastTableChunkIdx === 0 || effRepeatHdr);
        const lastHdrH = lastShowHead ? (primaryPaginatedTable.headerHeight ?? 26) : 0;
        const lastSlots =
          lastChunk.formattedRows.length +
          (lastChunk.subtotalRow ? 1 : 0) +
          (lastChunk.grandTotalRow ? 1 : 0);
        const lastTableStart = lastTableChunkIdx === 0 ? origTop : continuationTableTop;
        const lastTableBottom =
          lastTableStart + lastHdrH + lastSlots * (primaryPaginatedTable.rowHeight ?? 24);

        const trailingIds = new Set<string>();
        const topOverrides: Record<string, number> = {};
        let trailingTargetChunk = lastTableChunkIdx;

        if (trailingEls.length > 0) {
          const gapFor = (o: IPdfPageElement) =>
            o.transform.top >= origBot
              ? o.transform.top - origBot
              : Math.max(12, o.transform.top - origTop);
          const bottomLimit = estSize.height - Math.max(8, marginBottomPt);
          const fitsOnLastTablePage = trailingEls.every(
            (o) => lastTableBottom + gapFor(o) + o.transform.height <= bottomLimit
          );
          if (fitsOnLastTablePage) {
            for (const o of trailingEls) {
              trailingIds.add(o.id);
              topOverrides[o.id] = lastTableBottom + gapFor(o);
            }
          } else {
            trailingTargetChunk = maxChunksOnPage;
            maxChunksOnPage += 1;
            const minTop = Math.min(...trailingEls.map((o) => o.transform.top));
            const baseStart = Math.max(24, marginTopPt || 36);
            for (const o of trailingEls) {
              trailingIds.add(o.id);
              topOverrides[o.id] = baseStart + (o.transform.top - minTop);
            }
          }
        }

        tableFlowPlan = {
          aboveOnceIds,
          trailingIds,
          trailingTargetChunk,
          topOverrides,
          continuationTableTop,
        };
      }
    }

    for (let cIdx = 0; cIdx < maxChunksOnPage; cIdx++) {
      physicalPlan.push({
        pageId,
        chunkIndex: cIdx,
        tableChunksByElementId,
        listChunksByElementId,
        dynamicSplitRanges,
        tableFlowPlan,
      });
    }
  }

  const totalPhysicalPages = physicalPlan.length;
  const deferredLinkAnnotations: Array<{
    hostPageIndex: number;
    left: number;
    pdfY: number;
    width: number;
    height: number;
    linkUrl?: string;
    linkDest?: string;
    linkPageIndex?: number;
  }> = [];
  const elementDestinations = new Map<string, { pageIndex: number; x: number; topY: number }>();

  const suppressedSourceSet = new Set(snapshot.editState.suppressedSourceIds ?? []);
  const allNativeSpansByPage =
    snapshot.metadata?.nativeTextSpansByPage ?? snapshot.editState.nativeTextSpansByPage ?? {};
  const batesConfig = snapshot.metadata?.batesConfig;

  for (let pIndex = 0; pIndex < totalPhysicalPages; pIndex++) {
    const planItem = physicalPlan[pIndex];
    const { pageId, chunkIndex, tableChunksByElementId, listChunksByElementId } = planItem;
    const pageMeta = snapshot.document.pages[pageId];
    if (!pageMeta) continue;
    const pageCtx = {
      pageNumber: startPageOffset + pIndex,
      totalPages: startPageOffset + totalPhysicalPages - 1,
      includeSystemDates: true,
    };

    const map = snapshot.editState.elementsByPage[pageId] ?? {};
    const order = snapshot.editState.elementOrderByPage[pageId] ?? Object.keys(map);

    const redactionRects = order
      .map((id) => map[id])
      .filter((el): el is IPdfRedactionElement => Boolean(el && !el.hidden && el.type === PdfElementType.REDACTION))
      .map((el) => ({
        left: el.transform.left + offsetXPt,
        top: el.transform.top + offsetYPt,
        width: el.transform.width,
        height: el.transform.height,
      }));

    const suppressedNativeRects = (allNativeSpansByPage[pageId] ?? [])
      .filter((s) => s.suppressed || suppressedSourceSet.has(s.id))
      .map((s) => ({
        left: s.left,
        top: s.top,
        width: s.width,
        height: s.height,
      }));

    let pdfPage: PDFPage;
    const isCopiedBasePage = Boolean(
      sourcePdfDoc && pageMeta.sourcePageNumber && pageMeta.sourcePageNumber <= sourcePdfDoc.getPageCount()
    );
    if (isCopiedBasePage && sourcePdfDoc && pageMeta.sourcePageNumber) {
      const [copied] = await pdfDoc.copyPages(sourcePdfDoc, [pageMeta.sourcePageNumber - 1]);
      pdfPage = pdfDoc.addPage(copied);
      if (snapshot.metadata?.importedAcroFormBase) {
        const existingAnnots = pdfDoc.context.lookupMaybe(pdfPage.node.get(PDFName.of('Annots')), PDFArray);
        if (existingAnnots) {
          const filtered: any[] = [];
          for (let ai = 0; ai < existingAnnots.size(); ai++) {
            const aRef = existingAnnots.get(ai);
            const aDict = pdfDoc.context.lookupMaybe(aRef, PDFDict);
            const sub = aDict?.get(PDFName.of('Subtype'));
            if (!(sub instanceof PDFName && sub.decodeText() === 'Widget')) {
              filtered.push(aRef);
            }
          }
          if (filtered.length > 0) {
            pdfPage.node.set(PDFName.of('Annots'), pdfDoc.context.obj(filtered));
          } else {
            pdfPage.node.delete(PDFName.of('Annots'));
          }
        }
      }
      if (redactionRects.length > 0 || suppressedNativeRects.length > 0) {
        stripPdfPageNativeTextInRects(pdfDoc, pdfPage, [...redactionRects, ...suppressedNativeRects]);
      }
    } else {
      let size = pageMeta.pageSize ?? snapshot.document.pageSize;
      if (excludeBasePdf && snapshot.sourceDocumentRef?.dataUri && !pageMeta.pageSize) {
        try {
          const tempSrc = await PDFDocument.load(dataUriToBytes(snapshot.sourceDocumentRef.dataUri));
          const pIdx0 = Math.max(0, (pageMeta.sourcePageNumber ?? 1) - 1);
          if (pIdx0 < tempSrc.getPageCount()) {
            const refSz = tempSrc.getPage(pIdx0).getSize();
            size = { width: refSz.width, height: refSz.height };
          }
        } catch {
          // Fallback to document.pageSize
        }
      }
      pdfPage = pdfDoc.addPage([size.width, size.height]);
      const bgColor = parseHexColor(pageMeta.backgroundColor);
      if (!excludeBasePdf && bgColor && pageMeta.backgroundColor !== '#ffffff') {
        pdfPage.drawRectangle({
          x: 0,
          y: 0,
          width: size.width,
          height: size.height,
          color: rgb(bgColor.r, bgColor.g, bgColor.b),
        });
      }
    }

    const pageHeight = pdfPage.getHeight();
    const pageWidth = pdfPage.getWidth();

    if (pageMeta.rotation !== undefined) {
      pdfPage.setRotation(degrees(pageMeta.rotation));
    }
    if (pageMeta.cropBox) {
      const cb = resolvePdfCropBoxPt(pageMeta.cropBox);
      if (cb) {
        const cropY = Math.max(0, pageHeight - cb.top - cb.height);
        pdfPage.setCropBox(cb.left, cropY, cb.width, cb.height);
      }
    }

    if (isCopiedBasePage && suppressedNativeRects.length > 0) {
      for (const sRect of suppressedNativeRects) {
        pdfPage.drawRectangle({
          x: sRect.left,
          y: pageHeight - sRect.top - sRect.height,
          width: sRect.width,
          height: sRect.height,
          color: rgb(1, 1, 1),
          borderWidth: 0,
        });
      }
    }

    if (accessibilityTagged) {
      pdfPage.node.set(PDFName.of('StructParents'), PDFNumber.of(pIndex));
      pdfPage.node.set(PDFName.of('Tabs'), PDFName.of('S'));
    }
    let nextPageMcid = 0;

    const activeDynamicRange = planItem.dynamicSplitRanges
      ? planItem.dynamicSplitRanges[chunkIndex]
      : undefined;

    const renderQueue: Array<{ elementId: string; el: IPdfPageElement; isStaticSchema: boolean }> = [];
    for (const elementId of order) {
      const candidate = map[elementId];
      if (candidate && !candidate.hidden) {
        renderQueue.push({ elementId, el: candidate, isStaticSchema: false });
      }
    }
    for (const staticEl of staticSchemaElements) {
      if (staticEl && !staticEl.hidden) {
        renderQueue.push({ elementId: staticEl.id, el: staticEl, isStaticSchema: true });
      }
    }

    for (const { elementId, el, isStaticSchema } of renderQueue) {
      if (
        !isStaticSchema &&
        planItem.tableFlowPlan &&
        el.type !== PdfElementType.TABLE &&
        el.type !== PdfElementType.LIST
      ) {
        if (planItem.tableFlowPlan.aboveOnceIds.has(elementId) && chunkIndex !== 0) {
          continue;
        }
        if (
          planItem.tableFlowPlan.trailingIds.has(elementId) &&
          chunkIndex !== planItem.tableFlowPlan.trailingTargetChunk
        ) {
          continue;
        }
      }

      if (!isStaticSchema && el.type === PdfElementType.TABLE && tableChunksByElementId[elementId]) {
        const tChunk = tableChunksByElementId[elementId][chunkIndex];
        if (!tChunk || tChunk.deferredOrphanHeader) {
          continue;
        }
      }

      if (
        !isStaticSchema &&
        planItem.dynamicSplitRanges &&
        planItem.dynamicSplitRanges.length > 1 &&
        el.type !== PdfElementType.TABLE &&
        el.type !== PdfElementType.LIST &&
        (!activeDynamicRange || !activeDynamicRange.elementIds.includes(elementId))
      ) {
        continue;
      }

      if (!isStaticSchema && el.type === PdfElementType.LIST && listChunksByElementId[elementId]) {
        const chunkForPage = listChunksByElementId[elementId][chunkIndex];
        if (!chunkForPage || chunkForPage.items.length === 0) {
          continue;
        }
      }

      if (el.type === PdfElementType.CIRCLE_MARK) {
        const cmKey = el.formFieldName || el.fieldKey || el.bindingField;
        const cmBound = cmKey && effectiveData ? getByPath(effectiveData, cmKey) : undefined;
        if (!isCircleMarkChecked(el, cmBound)) {
          continue;
        }
      }

      const ocgEntry = el.layerId ? ocgLayerMap.get(el.layerId) : undefined;
      if (ocgEntry && ocgEntry.layer.visible === false && ocgEntry.layer.printable === false) {
        continue;
      }

      let openBdcCount = 0;
      let hasOpenCenterTransform = false;
      if (ocgEntry) {
        const propsDict = ensurePagePropertiesDict(pdfDoc, pdfPage);
        propsDict.set(PDFName.of(ocgEntry.propName), ocgEntry.ocgRef);
        pdfPage.pushOperators(
          PDFOperator.of('BDC' as any, [PDFName.of('OC'), PDFName.of(ocgEntry.propName)])
        );
        openBdcCount++;
      }

      if (accessibilityTagged && el.type !== PdfElementType.REDACTION) {
        const mcid = nextPageMcid++;
        const mcPropName = `MC_${mcid}`;
        const propsDict = ensurePagePropertiesDict(pdfDoc, pdfPage);
        propsDict.set(PDFName.of(mcPropName), pdfDoc.context.obj({ MCID: PDFNumber.of(mcid) }));
        const role = resolveElementStructRole(el);
        pdfPage.pushOperators(
          PDFOperator.of('BDC' as any, [PDFName.of(role), PDFName.of(mcPropName)])
        );
        openBdcCount++;
        taggedStructItems.push({
          pageRef: pdfPage.ref,
          pageIndex: pIndex,
          mcid,
          role,
          altText: el.altText || (el.type === PdfElementType.IMAGE ? el.name || 'Image' : undefined),
          title: el.name,
          elementId,
        });
      }

      try {
        const elColorType: PdfColorSpaceType | undefined =
          options?.colorType ?? el.colorType ?? (snapshot.metadata?.colorType as PdfColorSpaceType | undefined);
        const placement = !isStaticSchema
          ? activeDynamicRange?.placements.find((p) => p.id === elementId)
          : undefined;
        let top =
          (!isStaticSchema &&
          planItem.tableFlowPlan &&
          planItem.tableFlowPlan.topOverrides[elementId] !== undefined &&
          chunkIndex === planItem.tableFlowPlan.trailingTargetChunk
            ? planItem.tableFlowPlan.topOverrides[elementId]
            : el.transform.top) + offsetYPt;
        let height = el.transform.height;
        const left = el.transform.left + offsetXPt;
        const width = el.transform.width;

        if (!isStaticSchema && planItem.dynamicSplitRanges && placement) {
          if (planItem.dynamicSplitRanges.length === 1) {
            top = el.transform.top + mmToPt(placement.shiftYMm) + offsetYPt;
            if (el.type === PdfElementType.TEXT && el.overflow === 'expand') {
              height = mmToPt(placement.layoutHeightMm);
            }
          } else if (activeDynamicRange) {
            const visStartMm = Math.max(placement.layoutTopMm, activeDynamicRange.startYMm);
            const visEndMm = Math.min(placement.layoutBottomMm, activeDynamicRange.endYMm);
            top =
              (chunkIndex === 0
                ? mmToPt(visStartMm)
                : marginTopPt + mmToPt(visStartMm - activeDynamicRange.startYMm)) + offsetYPt;
            height = Math.max(8, mmToPt(visEndMm - visStartMm));
          }
        } else if (el.type === PdfElementType.TEXT && el.overflow === 'expand') {
          const preKey = el.formFieldName || el.fieldKey || el.bindingField;
          const preText = resolveTemplateString(el.content, preKey, effectiveData, pageCtx);
          height = computeExpandedTextHeightPt(el, preText);
        }

        const pdfY = pageHeight - top - height;

        const isAcroWidgetElement =
          interactiveForm &&
          (el.type === PdfElementType.CHECKBOX ||
            el.type === PdfElementType.RADIO_GROUP ||
            el.type === PdfElementType.SELECT ||
            el.type === PdfElementType.DATE_TIME ||
            el.type === PdfElementType.SIGNATURE ||
            (el.type === PdfElementType.TEXT && Boolean(el.formFieldName || el.fieldKey)));
        const elemAngle = el.transform.angle ?? 0;
        const elemFlipX = Boolean(el.transform.flipX ?? el.flipX);
        const elemFlipY = Boolean(el.transform.flipY ?? el.flipY);
        const centerMatrix = !isAcroWidgetElement
          ? computeElementCenterTransformMatrix(
              { x: left, y: pdfY, width, height },
              elemAngle,
              elemFlipX,
              elemFlipY
            )
          : null;
        if (centerMatrix) {
          pdfPage.pushOperators(
            pushGraphicsState(),
            concatTransformationMatrix(
              centerMatrix[0],
              centerMatrix[1],
              centerMatrix[2],
              centerMatrix[3],
              centerMatrix[4],
              centerMatrix[5]
            )
          );
          hasOpenCenterTransform = true;
        }

        const destInfo = {
          pageIndex: pIndex,
          x: Math.round(left * 100) / 100,
          topY: Math.round(Math.max(0, pageHeight - top) * 100) / 100,
        };
        for (const candidateKey of [
          el.id,
          el.name,
          el.formFieldName,
          el.fieldKey,
          el.bindingField,
        ]) {
          const normKey = candidateKey ? String(candidateKey).trim().toLowerCase() : '';
          if (normKey && !elementDestinations.has(normKey)) {
            elementDestinations.set(normKey, destInfo);
          }
        }

        if (el.linkUrl || el.linkDest || typeof el.linkPageIndex === 'number') {
          deferredLinkAnnotations.push({
            hostPageIndex: pIndex,
            left,
            pdfY,
            width,
            height,
            linkUrl: el.linkUrl,
            linkDest: el.linkDest,
            linkPageIndex: el.linkPageIndex,
          });
        }

      if (el.type === PdfElementType.SHAPE) {
        const fill = parseHexColor(el.fillColor);
        const stroke = parseHexColor(el.strokeColor);
        const op = el.shapeType === 'highlight' ? (el.opacity ?? 0.38) : (el.opacity ?? 1);
        if (el.shapeType === 'line') {
          drawVectorLineWithArrows(pdfPage, pageHeight, left, top, width, height, {
            strokeColor: el.strokeColor,
            strokeWidth: el.strokeWidth ?? 1,
            opacity: op,
            dashArray: el.dashArray,
            startArrow: el.startArrow,
            endArrow: el.endArrow,
            colorType: elColorType,
          });
        } else if (el.shapeType === 'ellipse') {
          pdfPage.drawEllipse({
            x: left + width / 2,
            y: pdfY + height / 2,
            xScale: width / 2,
            yScale: height / 2,
            color: fill ? toPdfLibColor(fill, elColorType) : undefined,
            borderColor: stroke ? toPdfLibColor(stroke, elColorType) : undefined,
            borderWidth: el.strokeWidth ?? 1,
            borderDashArray: el.dashArray,
            opacity: fill ? op * fill.a : op,
            borderOpacity: stroke ? op * stroke.a : op,
          });
        } else {
          pdfPage.drawRectangle({
            x: left,
            y: pdfY,
            width,
            height,
            color: fill
              ? toPdfLibColor(fill, elColorType)
              : el.shapeType === 'highlight'
                ? toPdfLibColor({ r: 0.99, g: 0.88, b: 0.28, a: 1 }, elColorType)
                : undefined,
            borderColor: stroke ? toPdfLibColor(stroke, elColorType) : undefined,
            borderWidth: el.shapeType === 'highlight' ? 0 : (el.strokeWidth ?? 1),
            borderDashArray: el.dashArray,
            opacity: fill ? op * fill.a : op,
            borderOpacity: stroke ? op * stroke.a : op,
          });
        }
      } else if (el.type === PdfElementType.LINE) {
        const lineEl = el as IPdfLineElement;
        drawVectorLineWithArrows(pdfPage, pageHeight, left, top, width, height, {
          strokeColor: lineEl.strokeColor,
          strokeWidth: lineEl.strokeWidth ?? 1.5,
          opacity: lineEl.opacity ?? 1,
          dashArray: lineEl.dashArray,
          startArrow: lineEl.startArrow,
          endArrow: lineEl.endArrow,
          colorType: elColorType,
        });
      } else if (el.type === PdfElementType.ELLIPSE) {
        const ellipseEl = el as IPdfEllipseElement;
        const fill = parseHexColor(ellipseEl.fillColor);
        const stroke = parseHexColor(ellipseEl.strokeColor);
        const op = ellipseEl.opacity ?? 1;
        const sw = ellipseEl.strokeWidth ?? 1.5;
        pdfPage.drawEllipse({
          x: left + width / 2,
          y: pdfY + height / 2,
          xScale: width / 2,
          yScale: height / 2,
          color: fill ? toPdfLibColor(fill, elColorType) : undefined,
          borderColor: stroke && sw > 0 ? toPdfLibColor(stroke, elColorType) : undefined,
          borderWidth: stroke && sw > 0 ? sw : 0,
          borderDashArray: ellipseEl.dashArray,
          opacity: fill ? op * fill.a : op,
          borderOpacity: stroke ? op * stroke.a : op,
        });
      } else if (el.type === PdfElementType.POLYGON) {
        const polyEl = el as IPdfPolygonElement;
        const pts = resolvePolygonNormalizedPoints(polyEl.points, polyEl.sides, polyEl.innerRadiusRatio);
        if (pts.length >= 3) {
          const fill = parseHexColor(polyEl.fillColor);
          const stroke = parseHexColor(polyEl.strokeColor);
          const sw = polyEl.strokeWidth ?? 1.5;
          const op = polyEl.opacity ?? 1;
          const svgPath = `${pts
            .map(
              (pt, idx) =>
                `${idx === 0 ? 'M' : 'L'} ${Math.round(pt.x * width * 100) / 100},${Math.round(pt.y * height * 100) / 100}`
            )
            .join(' ')} Z`;
          pdfPage.drawSvgPath(svgPath, {
            x: left,
            y: pageHeight - top,
            color: fill ? toPdfLibColor(fill, elColorType) : undefined,
            borderColor: stroke && sw > 0 ? toPdfLibColor(stroke, elColorType) : undefined,
            borderWidth: stroke && sw > 0 ? sw : undefined,
            borderDashArray: polyEl.dashArray,
            opacity: fill ? op * fill.a : op,
            borderOpacity: stroke ? op * stroke.a : op,
          });
        }
      } else if (el.type === PdfElementType.LIST) {
        const listEl = el as IPdfListElement;
        const activeListChunk = !isStaticSchema
          ? listChunksByElementId[elementId]?.[chunkIndex]
          : undefined;
        const chunkItems = activeListChunk ? activeListChunk.items : listEl.items;
        const startNumberBase = activeListChunk ? activeListChunk.startIndex : 0;
        const baseStartNum = Math.max(1, Math.floor(listEl.startNumber ?? 1));
        const itemLevels = listEl.itemLevels ?? [];
        const listTop =
          activeListChunk && chunkIndex > 0
            ? Math.max(24, marginTopPt || 36) + offsetYPt
            : top;
        const listHeight =
          activeListChunk &&
          ((listChunksByElementId[elementId]?.length ?? 1) > 1 || listEl.overflow === 'expand')
            ? Math.max(height, pageHeight - listTop - Math.max(18, marginBottomPt || 24))
            : height;
        const toAlphaLabel = (n: number, upper: boolean): string => {
          let rem = Math.max(1, n);
          let out = '';
          while (rem > 0) {
            const mod = (rem - 1) % 26;
            out = String.fromCharCode((upper ? 65 : 97) + mod) + out;
            rem = Math.floor((rem - 1) / 26);
          }
          return out;
        };
        const toRomanLabel = (n: number, upper: boolean): string => {
          const table: Array<[number, string]> = [
            [1000, 'M'],
            [900, 'CM'],
            [500, 'D'],
            [400, 'CD'],
            [100, 'C'],
            [90, 'XC'],
            [50, 'L'],
            [40, 'XL'],
            [10, 'X'],
            [9, 'IX'],
            [5, 'V'],
            [4, 'IV'],
            [1, 'I'],
          ];
          let rem = Math.max(1, Math.min(3999, Math.floor(n)));
          let res = '';
          for (const [val, sym] of table) {
            while (rem >= val) {
              res += sym;
              rem -= val;
            }
          }
          return upper ? res : res.toLowerCase();
        };

        const levelCounters = new Array<number>(9).fill(0);
        for (let preIdx = 0; preIdx < startNumberBase; preIdx++) {
          const preLvl = Math.max(0, Math.min(8, Math.floor(itemLevels[preIdx] ?? 0)));
          if (preLvl === 0 && levelCounters[0] === 0) {
            levelCounters[0] = baseStartNum;
          } else {
            levelCounters[preLvl] += 1;
          }
          for (let deeper = preLvl + 1; deeper < 9; deeper++) {
            levelCounters[deeper] = 0;
          }
        }

        const preset = listEl.presetId;
        const formattedLines = chunkItems
          .map((item, idx) => {
            const globalIdx = startNumberBase + idx;
            const lvl = Math.max(0, Math.min(8, Math.floor(itemLevels[globalIdx] ?? 0)));
            if (lvl === 0 && levelCounters[0] === 0) {
              levelCounters[0] = baseStartNum;
            } else {
              levelCounters[lvl] = (levelCounters[lvl] || 0) + 1;
            }
            for (let deeper = lvl + 1; deeper < 9; deeper++) {
              levelCounters[deeper] = 0;
            }
            const ord = lvl === 0 ? levelCounters[0] : Math.max(1, levelCounters[lvl]);
            const indent = lvl > 0 ? '   '.repeat(lvl) : '';

            let prefix: string;
            if (listEl.listType === 'ordered' || preset?.startsWith('ordered-')) {
              switch (preset) {
                case 'ordered-decimal-paren':
                  prefix = `${ord}) `;
                  break;
                case 'ordered-decimal-zero':
                  prefix = `${String(ord).padStart(2, '0')}. `;
                  break;
                case 'ordered-alpha':
                case 'lower-alpha':
                  prefix = `${toAlphaLabel(ord, false)}. `;
                  break;
                case 'upper-alpha':
                  prefix = `${toAlphaLabel(ord, true)}. `;
                  break;
                case 'upper-roman':
                  prefix = `${toRomanLabel(ord, true)}. `;
                  break;
                case 'lower-roman':
                  prefix = `${toRomanLabel(ord, false)}. `;
                  break;
                case 'ordered-number-alpha':
                  prefix = lvl % 2 === 1 ? `${toAlphaLabel(ord, false)}. ` : `${ord}. `;
                  break;
                case 'ordered-multilevel': {
                  const chain: number[] = [];
                  for (let k = 0; k <= lvl; k++) {
                    chain.push(Math.max(1, levelCounters[k] || (k === 0 ? baseStartNum : 1)));
                  }
                  prefix = `${chain.join('.')}. `;
                  break;
                }
                default:
                  prefix = `${ord}. `;
                  break;
              }
            } else if (listEl.listType === 'check' || preset === 'checklist' || preset === 'unordered-check') {
              prefix = '[x] ';
            } else {
              switch (preset) {
                case 'unordered-circle':
                case 'bullet-circle':
                  prefix = '◦ ';
                  break;
                case 'unordered-square':
                case 'bullet-square':
                  prefix = '▪ ';
                  break;
                case 'unordered-diamond':
                  prefix = '◆ ';
                  break;
                case 'unordered-arrow':
                  prefix = '▸ ';
                  break;
                case 'unordered-disc':
                case 'bullet-disc':
                  prefix = '• ';
                  break;
                default:
                  prefix = lvl % 2 === 1 ? '◦ ' : '• ';
                  break;
              }
            }
            return `${indent}${prefix}${resolveTemplateString(item, undefined, effectiveData, pageCtx)}`;
          })
          .join('\n');
        await drawTextBox(
          pdfDoc,
          pdfPage,
          pageHeight,
          formattedLines,
          left,
          listTop,
          width,
          listHeight,
          {
            fontSize: 10.5,
            verticalAlign: 'top',
            ...listEl.style,
          },
          cjkState,
          { colorType: elColorType }
        );
      } else if (el.type === PdfElementType.STAMP) {
        if (el.svgContent) {
          drawVectorSvgOnPdfPage(
            pdfPage,
            pageHeight,
            left,
            top,
            width,
            height,
            el.svgContent,
            el.opacity ?? 0.9,
            elColorType
          );
          const stampTexts = extractSvgTextDescriptors(el.svgContent, width, height);
          for (const td of stampTexts) {
            try {
              await drawTextBox(
                pdfDoc,
                pdfPage,
                pageHeight,
                td.text,
                left + td.leftPt,
                top + td.topPt,
                td.widthPt,
                td.heightPt,
                {
                  fontSize: td.fontSizePt,
                  fontWeight: td.bold ? 'bold' : 'normal',
                  color: td.color,
                  textAlign: td.align,
                  verticalAlign: 'middle',
                  padding: 0,
                },
                cjkState,
                { noWrapSingleLine: true, colorType: elColorType }
              );
            } catch {
              await drawTextBox(
                pdfDoc,
                pdfPage,
                pageHeight,
                td.text,
                left + td.leftPt,
                top + td.topPt,
                td.widthPt,
                td.heightPt,
                {
                  fontSize: td.fontSizePt,
                  fontWeight: td.bold ? 'bold' : 'normal',
                  color: td.color,
                  textAlign: td.align,
                  verticalAlign: 'middle',
                  padding: 0,
                },
                null,
                { noWrapSingleLine: true, colorType: elColorType }
              );
            }
          }
        } else {
          const sealColor = parseHexColor(el.color) ?? { r: 0.86, g: 0.15, b: 0.15, a: 1 };
          const sealPdfCol = toPdfLibColor(sealColor, elColorType);
          if (el.stampShape === 'rect' || el.stampShape === 'pill') {
            pdfPage.drawRectangle({
              x: left,
              y: pdfY,
              width,
              height,
              borderColor: sealPdfCol,
              borderWidth: 2,
              opacity: (el.opacity ?? 0.85) * sealColor.a,
            });
          } else {
            pdfPage.drawEllipse({
              x: left + width / 2,
              y: pdfY + height / 2,
              xScale: width / 2,
              yScale: height / 2,
              borderColor: sealPdfCol,
              borderWidth: 2,
              opacity: (el.opacity ?? 0.85) * sealColor.a,
            });
            pdfPage.drawEllipse({
              x: left + width / 2,
              y: pdfY + height / 2,
              xScale: Math.max(4, width / 2 - 3.5),
              yScale: Math.max(4, height / 2 - 3.5),
              borderColor: sealPdfCol,
              borderWidth: 0.75,
              opacity: (el.opacity ?? 0.85) * sealColor.a,
            });
          }
          const signerFooter = [el.signer, el.dateText].filter(Boolean).join(' · ');
          const baseStampText = el.secondaryText ? `${el.primaryText}\n★ ${el.secondaryText}` : el.primaryText;
          const stampText = signerFooter ? `${baseStampText}\n${signerFooter}` : baseStampText;
          await drawTextBox(
            pdfDoc,
            pdfPage,
            pageHeight,
            stampText,
            left + 6,
            top + 6,
            width - 12,
            height - 12,
            {
              fontSize: 10,
              fontWeight: 'bold',
              color: el.color ?? '#dc2626',
              textAlign: 'center',
              verticalAlign: 'middle',
              lineHeight: 1.35,
            },
            cjkState,
            { colorType: elColorType }
          );
        }
      } else if (el.type === PdfElementType.INK) {
        const stroke = parseHexColor(el.strokeColor) ?? { r: 0.94, g: 0.27, b: 0.27, a: 1 };
        const strokeCol = toPdfLibColor(stroke, elColorType);
        for (const strokePath of el.paths) {
          for (let pIdx = 1; pIdx < strokePath.length; pIdx++) {
            const p0 = strokePath[pIdx - 1];
            const p1 = strokePath[pIdx];
            pdfPage.drawLine({
              start: { x: left + p0.x, y: pageHeight - (top + p0.y) },
              end: { x: left + p1.x, y: pageHeight - (top + p1.y) },
              thickness: el.strokeWidth ?? 2,
              color: strokeCol,
              opacity: (el.opacity ?? 0.95) * stroke.a,
            });
          }
        }
      } else if (el.type === PdfElementType.TEXT) {
        const textEl = el as IPdfTextElement;
        const formKey = textEl.formFieldName || textEl.fieldKey || textEl.bindingField;
        let rawResolved = resolveTemplateString(textEl.content, formKey, effectiveData, pageCtx);

        if (
          !isStaticSchema &&
          textEl.overflow === 'expand' &&
          planItem.dynamicSplitRanges &&
          planItem.dynamicSplitRanges.length > 1 &&
          activeDynamicRange &&
          placement &&
          (placement.layoutTopMm < activeDynamicRange.startYMm - 0.02 ||
            placement.layoutBottomMm > activeDynamicRange.endYMm + 0.02)
        ) {
          const fsPt = textEl.style?.fontSize ?? 12;
          const padPt = textEl.style?.padding ?? 4;
          const lhMm = Math.max(0.5, ptToMm(fsPt * (textEl.style?.lineHeight ?? 1.4)));
          const allWrapped = wrapPdfTextLines(
            rawResolved,
            Math.max(8, width - padPt * 2),
            fsPt,
            textEl.style?.fontWeight === 'bold',
            textEl.style?.characterSpacing ?? 0
          );
          const relStartMm = Math.max(0, activeDynamicRange.startYMm - placement.layoutTopMm);
          const relEndMm = Math.max(relStartMm + lhMm, Math.min(placement.layoutHeightMm, activeDynamicRange.endYMm - placement.layoutTopMm));
          const firstLine = Math.max(0, Math.floor((relStartMm + 0.05) / lhMm));
          const lastLine = Math.min(allWrapped.length, Math.max(firstLine + 1, Math.ceil((relEndMm - 0.05) / lhMm)));
          rawResolved = allWrapped.slice(firstLine, lastLine).join('\n');
        }

        const resolved = maskRedactedTextContent(
          rawResolved,
          left,
          top,
          width,
          height,
          textEl.style?.fontSize ?? 12,
          textEl.style?.padding ?? 4,
          redactionRects
        );
        if (!resolved && redactionRects.length > 0 && rawResolved) {
          continue;
        }

        const interactiveTextKey = textEl.formFieldName || textEl.fieldKey;
        if (interactiveForm && interactiveTextKey) {
          hasAnyAcroWidget = true;
          const form = pdfDoc.getForm();
          const fieldName = allocateUniqueAcroFieldName(interactiveTextKey, usedAcroFieldNames);
          const tf = form.createTextField(fieldName);
          const isMultiline = resolved.includes('\n') || height >= 38;
          if (isMultiline) {
            tf.enableMultiline();
          }
          if (textEl.style?.textAlign === 'center') tf.setAlignment(TextAlignment.Center);
          else if (textEl.style?.textAlign === 'right') tf.setAlignment(TextAlignment.Right);
          else tf.setAlignment(TextAlignment.Left);

          const bg = parseHexColor(textEl.style?.backgroundColor) ?? { r: 1, g: 1, b: 1, a: 1 };
          const border = parseHexColor(textEl.style?.borderColor) ?? { r: 0.75, g: 0.82, b: 0.9, a: 1 };
          const txtCol = parseHexColor(textEl.style?.color) ?? { r: 0.12, g: 0.14, b: 0.16, a: 1 };
          const rotDeg = snapTo90(textEl.transform.angle);
          const fsVal = textEl.style?.fontSize ?? 11;

          tf.addToPage(pdfPage, {
            x: left,
            y: pdfY,
            width,
            height,
            rotate: degrees(rotDeg),
            borderWidth: textEl.style?.borderWidth ?? 1,
            borderColor: rgb(border.r, border.g, border.b),
            backgroundColor: rgb(bg.r, bg.g, bg.b),
            textColor: rgb(txtCol.r, txtCol.g, txtCol.b),
          });
          if (resolved) {
            tf.setText(resolved);
          }
          if (textEl.locked) tf.enableReadOnly();
          if (textEl.required) tf.enableRequired();

          tf.acroField.dict.set(
            PDFName.of('YudaoMeta'),
            pdfDoc.context.obj({
              ElementType: PDFName.of('text'),
              Left: left,
              Top: top,
              Width: width,
              Height: height,
              Angle: rotDeg,
            })
          );

          if (hasNonAscii(resolved)) {
            const apRef = buildCjkWidgetAppearanceRef(width, height, rotDeg, resolved, {
              fontSize: fsVal,
              multiline: isMultiline,
              align: textEl.style?.textAlign ?? 'left',
              characterSpacing: textEl.style?.characterSpacing,
              bg,
              border,
              borderWidth: textEl.style?.borderWidth ?? 1,
              txtCol,
            });
            const daStr = `/FCjk ${fmtPdfNum(fsVal)} Tf ${fmtPdfNum(txtCol.r)} ${fmtPdfNum(txtCol.g)} ${fmtPdfNum(txtCol.b)} rg`;
            tf.acroField.dict.set(PDFName.of('DA'), PDFString.of(daStr));
            for (const w of tf.acroField.getWidgets()) {
              w.dict.set(PDFName.of('AP'), pdfDoc.context.obj({ N: apRef }));
              w.dict.set(PDFName.of('DA'), PDFString.of(daStr));
            }
          } else {
            tf.defaultUpdateAppearances(await ensureAcroHelvetica());
          }
        } else {
          const hasDynFontSize = Boolean(
            textEl.dynamicFontSize &&
              Number.isFinite(textEl.dynamicFontSize.min) &&
              Number.isFinite(textEl.dynamicFontSize.max)
          );
          const shouldShrinkFont =
            !hasDynFontSize &&
            (textEl.overflow === 'shrink' || (textEl.autoFitFontSize && textEl.overflow !== 'expand'));
          const effectiveStyle: IPdfTextStyle | undefined = hasDynFontSize
            ? {
                ...textEl.style,
                fontSize: computeDynamicFontSize(
                  resolved,
                  width,
                  height,
                  textEl.dynamicFontSize!,
                  textEl.style
                ),
              }
            : shouldShrinkFont
              ? {
                  ...textEl.style,
                  fontSize: computeAutoFitFontSize(
                    resolved,
                    width,
                    height,
                    textEl.style?.fontSize ?? 12,
                    textEl.minFontSize ?? 6,
                    textEl.style?.padding ?? 4,
                    textEl.style?.lineHeight ?? 1.4
                  ),
                }
              : textEl.style;

          const hasRichSpans = Boolean(textEl.richSpans && textEl.richSpans.length > 0);
          const isInlineMarkdown = textEl.textFormat === 'inline-markdown';
          const colCount = Math.min(3, Math.max(1, Math.floor(textEl.columns ?? 1)));

          if (hasRichSpans || isInlineMarkdown || colCount > 1) {
            const resolvedSpans: IPdfRichTextSpan[] = hasRichSpans
              ? textEl.richSpans!.map((sp) => {
                  const spText = resolveTemplateString(sp.text, undefined, effectiveData, pageCtx);
                  return {
                    ...sp,
                    text: maskRedactedTextContent(
                      spText,
                      left,
                      top,
                      width,
                      height,
                      sp.fontSize ?? effectiveStyle?.fontSize ?? 12,
                      effectiveStyle?.padding ?? 4,
                      redactionRects
                    ),
                  };
                })
              : isInlineMarkdown
                ? parseInlineMarkdownToSpans(resolved)
                : [
                    {
                      text: resolved,
                      bold: effectiveStyle?.fontWeight === 'bold',
                      italic: effectiveStyle?.italic,
                      underline: effectiveStyle?.underline,
                      strikethrough: effectiveStyle?.strikethrough,
                      color: effectiveStyle?.color,
                      fontSize: effectiveStyle?.fontSize,
                    },
                  ];
            await drawRichOrColumnTextBox(
              pdfDoc,
              pdfPage,
              pageHeight,
              resolvedSpans,
              left,
              top,
              width,
              height,
              effectiveStyle,
              colCount,
              textEl.columnGapPt ?? 12,
              cjkState,
              {
                colorType: elColorType,
                onInlineLink: (lnk) => {
                  deferredLinkAnnotations.push({
                    hostPageIndex: pIndex,
                    left: lnk.left,
                    pdfY: lnk.pdfY,
                    width: lnk.width,
                    height: lnk.height,
                    linkUrl: lnk.linkUrl,
                    linkDest: lnk.linkDest,
                    linkPageIndex: lnk.linkPageIndex,
                  });
                },
              }
            );
          } else {
            const isPromotedSingleLine = Boolean(
              (textEl.metadata?.promotedFromNativeSpanId && !resolved.includes('\n')) ||
                textEl.dynamicFontSize?.fit === 'horizontal'
            );
            await drawTextBox(
              pdfDoc,
              pdfPage,
              pageHeight,
              resolved,
              left,
              top,
              width,
              height,
              effectiveStyle,
              cjkState,
              {
                noWrapSingleLine: isPromotedSingleLine,
                colorType: elColorType,
              }
            );
          }
        }
      } else if (el.type === PdfElementType.SVG) {
        const svgEl = el as IPdfSvgElement;
        const resolvedSvg = resolveTemplateString(
          svgEl.svgContent ?? '',
          svgEl.bindingField,
          effectiveData,
          pageCtx
        );
        drawVectorSvgOnPdfPage(
          pdfPage,
          pageHeight,
          left,
          top,
          width,
          height,
          resolvedSvg,
          svgEl.opacity ?? 1,
          elColorType
        );
        const svgTextNodes = extractSvgTextDescriptors(resolvedSvg, width, height);
        for (const td of svgTextNodes) {
          try {
            await drawTextBox(
              pdfDoc,
              pdfPage,
              pageHeight,
              td.text,
              left + td.leftPt,
              top + td.topPt,
              td.widthPt,
              td.heightPt,
              {
                fontSize: td.fontSizePt,
                fontWeight: td.bold ? 'bold' : 'normal',
                color: td.color,
                textAlign: td.align,
                verticalAlign: 'middle',
                padding: 0,
              },
              !hasNonAscii(td.text) ? cjkState : null,
              { noWrapSingleLine: true, colorType: elColorType }
            );
          } catch {
            // Non-fatal fallback if embedded font rejects a glyph
          }
        }
      } else if (el.type === PdfElementType.CIRCLE_MARK) {
        const cmEl = el as IPdfCircleMarkElement;
        const cmKey = cmEl.formFieldName || cmEl.fieldKey || cmEl.bindingField;
        const cmBound = cmKey && effectiveData ? getByPath(effectiveData, cmKey) : undefined;
        if (isCircleMarkChecked(cmEl, cmBound)) {
          const strokeCol = parseHexColor(cmEl.strokeColor ?? '#1B1C1F') ?? {
            r: 0.106,
            g: 0.11,
            b: 0.122,
            a: 1,
          };
          const strokeOp =
            elColorType === 'cmyk'
              ? (() => {
                  const cm = rgbToCmyk(strokeCol.r, strokeCol.g, strokeCol.b);
                  return setStrokingCmykColor(cm.c, cm.m, cm.y, cm.k);
                })()
              : setStrokingRgbColor(strokeCol.r, strokeCol.g, strokeCol.b);
          const ellipse = computeCircleMarkBezierEllipse(
            { x: left, y: pdfY, width, height },
            cmEl.strokeWidthMm ?? 0.6
          );
          pdfPage.pushOperators(
            pushGraphicsState(),
            strokeOp,
            setLineWidth(ellipse.strokeWidthPt),
            moveTo(ellipse.start[0], ellipse.start[1]),
            ...ellipse.segments.map(([x1, y1, x2, y2, x3, y3]) =>
              appendBezierCurve(x1, y1, x2, y2, x3, y3)
            ),
            closePath(),
            stroke(),
            popGraphicsState()
          );
        }
      } else if (el.type === PdfElementType.DATE_TIME) {
        const dtEl = el as IPdfDateTimeElement;
        const dtKey = dtEl.formFieldName || dtEl.fieldKey || dtEl.bindingField;
        const dtBound = dtKey && effectiveData ? getByPath(effectiveData, dtKey) : undefined;
        const rawDtVal = dtBound !== undefined && dtBound !== null ? String(dtBound) : (dtEl.value ?? '');
        const formattedDt = formatPdfDateTimeValue(rawDtVal, dtEl.format, dtEl.dateKind, dtEl.locale);
        const dtAlign = dtEl.align ?? dtEl.style?.textAlign ?? 'left';
        const dtFontSize = dtEl.fontSize ?? dtEl.style?.fontSize ?? 11;
        const dtColorHex = dtEl.color ?? dtEl.style?.color ?? '#1B1C1F';
        const dtBgHex = dtEl.backgroundColor ?? dtEl.style?.backgroundColor;

        if (interactiveForm) {
          hasAnyAcroWidget = true;
          const form = pdfDoc.getForm();
          const fieldName = allocateUniqueAcroFieldName(
            dtEl.formFieldName || dtEl.fieldKey || dtEl.bindingField || dtEl.name || dtEl.id,
            usedAcroFieldNames
          );
          const tf = form.createTextField(fieldName);
          if (dtAlign === 'center') tf.setAlignment(TextAlignment.Center);
          else if (dtAlign === 'right') tf.setAlignment(TextAlignment.Right);
          else tf.setAlignment(TextAlignment.Left);

          const bg = parseHexColor(dtBgHex) ?? { r: 1, g: 1, b: 1, a: 1 };
          const border = parseHexColor(dtEl.style?.borderColor) ?? { r: 0.75, g: 0.82, b: 0.9, a: 1 };
          const txtCol = parseHexColor(dtColorHex) ?? { r: 0.11, g: 0.11, b: 0.12, a: 1 };
          const rotDeg = snapTo90(dtEl.transform.angle);

          tf.addToPage(pdfPage, {
            x: left,
            y: pdfY,
            width,
            height,
            rotate: degrees(rotDeg),
            borderWidth: dtEl.style?.borderWidth ?? 1,
            borderColor: rgb(border.r, border.g, border.b),
            backgroundColor: rgb(bg.r, bg.g, bg.b),
            textColor: rgb(txtCol.r, txtCol.g, txtCol.b),
          });
          if (formattedDt) {
            tf.setText(formattedDt);
          }
          if (dtEl.locked) tf.enableReadOnly();
          if (dtEl.required) tf.enableRequired();

          tf.acroField.dict.set(
            PDFName.of('TU'),
            PDFHexString.fromText(
              `dateTime:${dtEl.dateKind || 'date'}|${dtEl.format || 'YYYY-MM-DD'}|${dtEl.locale || ''}`
            )
          );
          tf.acroField.dict.set(
            PDFName.of('YudaoMeta'),
            pdfDoc.context.obj({
              ElementType: PDFName.of('dateTime'),
              DateKind: PDFString.of(dtEl.dateKind || 'date'),
              Format: PDFHexString.fromText(dtEl.format || 'YYYY-MM-DD'),
              ...(dtEl.locale ? { Locale: PDFString.of(dtEl.locale) } : {}),
              RawValue: PDFHexString.fromText(rawDtVal),
              FontSize: dtFontSize,
              Align: PDFString.of(dtAlign),
              ...(dtEl.characterSpacing !== undefined
                ? { CharacterSpacing: dtEl.characterSpacing }
                : {}),
              Left: left,
              Top: top,
              Width: width,
              Height: height,
              Angle: rotDeg,
            })
          );

          if (hasNonAscii(formattedDt)) {
            const apRef = buildCjkWidgetAppearanceRef(width, height, rotDeg, formattedDt, {
              fontSize: dtFontSize,
              multiline: false,
              align: dtAlign,
              characterSpacing: dtEl.characterSpacing,
              bg,
              border,
              borderWidth: dtEl.style?.borderWidth ?? 1,
              txtCol,
            });
            const daStr = `/FCjk ${fmtPdfNum(dtFontSize)} Tf ${fmtPdfNum(txtCol.r)} ${fmtPdfNum(txtCol.g)} ${fmtPdfNum(txtCol.b)} rg`;
            tf.acroField.dict.set(PDFName.of('DA'), PDFString.of(daStr));
            for (const w of tf.acroField.getWidgets()) {
              w.dict.set(PDFName.of('AP'), pdfDoc.context.obj({ N: apRef }));
              w.dict.set(PDFName.of('DA'), PDFString.of(daStr));
            }
          } else {
            tf.defaultUpdateAppearances(await ensureAcroHelvetica());
          }
        } else {
          await drawTextBox(
            pdfDoc,
            pdfPage,
            pageHeight,
            formattedDt,
            left,
            top,
            width,
            height,
            {
              ...dtEl.style,
              fontSize: dtFontSize,
              color: dtColorHex,
              backgroundColor: dtBgHex,
              textAlign: dtAlign,
              verticalAlign: dtEl.style?.verticalAlign ?? 'middle',
            },
            cjkState,
            {
              noWrapSingleLine: true,
              characterSpacing: dtEl.characterSpacing,
              colorType: elColorType,
            }
          );
        }
      } else if (el.type === PdfElementType.CHECKBOX) {
        const cbEl = el as IPdfCheckboxElement;
        const key = cbEl.formFieldName || cbEl.fieldKey || cbEl.bindingField;
        const bound = key && effectiveData ? getByPath(effectiveData, key) : undefined;
        const isChecked =
          bound !== undefined
            ? bound === true || bound === 'true' || bound === '1'
            : Boolean(cbEl.checked);
        const rawMetaBoxW = Number(cbEl.metadata?.boxWidth ?? cbEl.metadata?.boxWidthPt);
        const boxSz =
          Number.isFinite(rawMetaBoxW) && rawMetaBoxW >= 6
            ? rawMetaBoxW
            : Math.min(13, Math.max(8, height - 6));

        if (interactiveForm) {
          hasAnyAcroWidget = true;
          const form = pdfDoc.getForm();
          const fieldName = allocateUniqueAcroFieldName(
            cbEl.formFieldName || cbEl.fieldKey || cbEl.bindingField || cbEl.name || cbEl.id,
            usedAcroFieldNames
          );
          const rotDeg = snapTo90(cbEl.transform.angle);
          const cb = form.createCheckBox(fieldName);
          cb.addToPage(pdfPage, {
            x: left + 2,
            y: pdfY + (height - boxSz) / 2,
            width: boxSz,
            height: boxSz,
            rotate: degrees(rotDeg),
            borderWidth: 1,
            borderColor: rgb(0.28, 0.33, 0.41),
            backgroundColor: rgb(1, 1, 1),
          });
          if (isChecked) cb.check();
          else cb.uncheck();
          if (cbEl.locked) cb.enableReadOnly();
          if (cbEl.required) cb.enableRequired();
          cb.defaultUpdateAppearances();

          cb.acroField.dict.set(
            PDFName.of('TU'),
            PDFHexString.fromText(cbEl.label || fieldName)
          );
          cb.acroField.dict.set(
            PDFName.of('YudaoMeta'),
            pdfDoc.context.obj({
              ElementType: PDFName.of('checkbox'),
              Label: PDFHexString.fromText(cbEl.label || ''),
              BoxWidth: boxSz,
              Left: left,
              Top: top,
              Width: width,
              Height: height,
              Angle: rotDeg,
            })
          );

          if (cbEl.label) {
            await drawTextBox(
              pdfDoc,
              pdfPage,
              pageHeight,
              cbEl.label,
              left + boxSz + 6,
              top,
              Math.max(16, width - boxSz - 6),
              height,
              { fontSize: 10, verticalAlign: 'middle', ...cbEl.style },
              cjkState,
              { colorType: elColorType }
            );
          }
        } else {
          pdfPage.drawRectangle({
            x: left + 3,
            y: pdfY + (height - boxSz) / 2,
            width: boxSz,
            height: boxSz,
            color: isChecked ? rgb(0.15, 0.39, 0.92) : rgb(1, 1, 1),
            borderColor: rgb(0.28, 0.33, 0.41),
            borderWidth: 1,
          });
          await drawTextBox(
            pdfDoc,
            pdfPage,
            pageHeight,
            `${isChecked ? '[X] ' : '[ ] '}${cbEl.label || ''}`,
            left + boxSz + 6,
            top,
            Math.max(16, width - boxSz - 6),
            height,
            { fontSize: 10, verticalAlign: 'middle', ...cbEl.style },
            cjkState,
            { colorType: elColorType }
          );
        }
      } else if (el.type === PdfElementType.RADIO_GROUP) {
        const rgEl = el as IPdfRadioGroupElement & { selectedValue?: string };
        const key = rgEl.formFieldName || rgEl.fieldKey || rgEl.bindingField;
        const bound = key && effectiveData ? getByPath(effectiveData, key) : undefined;
        const curVal =
          bound !== undefined && bound !== null ? String(bound) : (rgEl.selectedValue ?? rgEl.value ?? '');

        if (interactiveForm) {
          hasAnyAcroWidget = true;
          const form = pdfDoc.getForm();
          const fieldName = allocateUniqueAcroFieldName(
            rgEl.formFieldName || rgEl.fieldKey || rgEl.bindingField || rgEl.name || rgEl.id,
            usedAcroFieldNames
          );
          const rotDeg = snapTo90(rgEl.transform.angle);
          const rg = form.createRadioGroup(fieldName);
          const opts = rgEl.options?.length ? rgEl.options : ['Option1', 'Option2'];
          const isVert = rgEl.direction === 'vertical';

          for (let i = 0; i < opts.length; i++) {
            const opt = opts[i];
            if (isVert) {
              const slotH = height / opts.length;
              const btnSz = Math.min(12, Math.max(8, slotH - 2));
              const slotTop = top + i * slotH;
              const btnY = pageHeight - slotTop - (slotH + btnSz) / 2;
              rg.addOptionToPage(opt, pdfPage, {
                x: left + 2,
                y: btnY,
                width: btnSz,
                height: btnSz,
                rotate: degrees(rotDeg),
                borderWidth: 1,
                borderColor: rgb(0.28, 0.33, 0.41),
                backgroundColor: rgb(1, 1, 1),
              });
              await drawTextBox(
                pdfDoc,
                pdfPage,
                pageHeight,
                opt,
                left + btnSz + 6,
                slotTop,
                Math.max(12, width - btnSz - 6),
                slotH,
                { fontSize: 9.5, verticalAlign: 'middle', padding: 1, ...rgEl.style },
                cjkState,
                { colorType: elColorType }
              );
            } else {
              const slotW = width / opts.length;
              const btnSz = Math.min(12, Math.max(8, height - 4));
              const slotLeft = left + i * slotW;
              const btnY = pdfY + (height - btnSz) / 2;
              rg.addOptionToPage(opt, pdfPage, {
                x: slotLeft + 2,
                y: btnY,
                width: btnSz,
                height: btnSz,
                rotate: degrees(rotDeg),
                borderWidth: 1,
                borderColor: rgb(0.28, 0.33, 0.41),
                backgroundColor: rgb(1, 1, 1),
              });
              await drawTextBox(
                pdfDoc,
                pdfPage,
                pageHeight,
                opt,
                slotLeft + btnSz + 5,
                top,
                Math.max(10, slotW - btnSz - 6),
                height,
                { fontSize: 9.5, verticalAlign: 'middle', padding: 1, ...rgEl.style },
                cjkState,
                { colorType: elColorType }
              );
            }
          }
          if (curVal && opts.includes(curVal)) {
            rg.select(curVal);
          }
          if (rgEl.locked) rg.enableReadOnly();
          if (rgEl.required) rg.enableRequired();
          rg.defaultUpdateAppearances();

          rg.acroField.dict.set(
            PDFName.of('YudaoMeta'),
            pdfDoc.context.obj({
              ElementType: PDFName.of('radioGroup'),
              Direction: PDFString.of(rgEl.direction || 'horizontal'),
              Left: left,
              Top: top,
              Width: width,
              Height: height,
              Angle: rotDeg,
            })
          );
        } else {
          const rendered = (rgEl.options ?? [])
            .map((opt) => `${opt === curVal ? '(*) ' : '( ) '}${opt}`)
            .join(rgEl.direction === 'vertical' ? '\n' : '   ');
          await drawTextBox(
            pdfDoc,
            pdfPage,
            pageHeight,
            rendered,
            left,
            top,
            width,
            height,
            {
              fontSize: 10,
              verticalAlign: 'middle',
              ...rgEl.style,
            },
            cjkState,
            { colorType: elColorType }
          );
        }
      } else if (el.type === PdfElementType.SELECT) {
        const selEl = el as IPdfSelectElement;
        const key = selEl.formFieldName || selEl.fieldKey || selEl.bindingField;
        const bound = key && effectiveData ? getByPath(effectiveData, key) : undefined;
        const curVal = bound !== undefined && bound !== null ? String(bound) : selEl.value;

        if (interactiveForm) {
          hasAnyAcroWidget = true;
          const form = pdfDoc.getForm();
          const fieldName = allocateUniqueAcroFieldName(
            selEl.formFieldName || selEl.fieldKey || selEl.bindingField || selEl.name || selEl.id,
            usedAcroFieldNames
          );
          const rotDeg = snapTo90(selEl.transform.angle);
          const dd = form.createDropdown(fieldName);
          const baseOpts = selEl.options?.length ? [...selEl.options] : ['Option1'];
          if (curVal && !baseOpts.includes(curVal)) {
            baseOpts.unshift(curVal);
          }
          dd.addOptions(baseOpts);
          const bg = parseHexColor(selEl.style?.backgroundColor) ?? { r: 1, g: 1, b: 1, a: 1 };
          const border = parseHexColor(selEl.style?.borderColor) ?? { r: 0.75, g: 0.82, b: 0.9, a: 1 };
          const txtCol = parseHexColor(selEl.style?.color) ?? { r: 0.11, g: 0.11, b: 0.12, a: 1 };
          const fsVal = selEl.style?.fontSize ?? 10.5;

          dd.addToPage(pdfPage, {
            x: left,
            y: pdfY,
            width,
            height,
            rotate: degrees(rotDeg),
            borderWidth: selEl.style?.borderWidth ?? 1,
            borderColor: rgb(border.r, border.g, border.b),
            backgroundColor: rgb(bg.r, bg.g, bg.b),
            textColor: rgb(txtCol.r, txtCol.g, txtCol.b),
          });
          if (curVal && baseOpts.includes(curVal)) {
            dd.select(curVal);
          }
          if (selEl.locked) dd.enableReadOnly();
          if (selEl.required) dd.enableRequired();

          dd.acroField.dict.set(
            PDFName.of('YudaoMeta'),
            pdfDoc.context.obj({
              ElementType: PDFName.of('select'),
              ...(selEl.placeholder
                ? { Placeholder: PDFHexString.fromText(selEl.placeholder) }
                : {}),
              Left: left,
              Top: top,
              Width: width,
              Height: height,
              Angle: rotDeg,
            })
          );

          if (baseOpts.some((o) => hasNonAscii(o)) || hasNonAscii(curVal || '')) {
            const apRef = buildCjkWidgetAppearanceRef(width, height, rotDeg, curVal ?? '', {
              fontSize: fsVal,
              multiline: false,
              isDropdown: true,
              align: selEl.style?.textAlign ?? 'left',
              bg,
              border,
              borderWidth: selEl.style?.borderWidth ?? 1,
              txtCol,
            });
            const daStr = `/FCjk ${fmtPdfNum(fsVal)} Tf ${fmtPdfNum(txtCol.r)} ${fmtPdfNum(txtCol.g)} ${fmtPdfNum(txtCol.b)} rg`;
            dd.acroField.dict.set(PDFName.of('DA'), PDFString.of(daStr));
            for (const w of dd.acroField.getWidgets()) {
              w.dict.set(PDFName.of('AP'), pdfDoc.context.obj({ N: apRef }));
              w.dict.set(PDFName.of('DA'), PDFString.of(daStr));
            }
          } else {
            dd.defaultUpdateAppearances(await ensureAcroHelvetica());
          }
        } else {
          await drawTextBox(
            pdfDoc,
            pdfPage,
            pageHeight,
            curVal || selEl.placeholder || '',
            left,
            top,
            width,
            height,
            {
              fontSize: 10.5,
              borderColor: '#cbd5e1',
              borderWidth: 0.8,
              verticalAlign: 'middle',
              padding: 4,
              ...selEl.style,
            },
            cjkState,
            { colorType: elColorType }
          );
        }
      } else if (el.type === PdfElementType.SIGNATURE) {
        const sigEl = el as IPdfSignatureElement;
        const sigKey = sigEl.formFieldName || sigEl.fieldKey || sigEl.bindingField || sigEl.name || sigEl.id;
        if (interactiveForm) {
          hasAnyAcroWidget = true;
          const form = pdfDoc.getForm();
          const fieldName = allocateUniqueAcroFieldName(sigKey, usedAcroFieldNames);
          const rotDeg = snapTo90(sigEl.transform.angle);
          const sigApRef = await buildSignatureWidgetAppearanceRef(sigEl, width, height, rotDeg);

          const sigWidgetObj: Record<string, any> = {
            Type: 'Annot',
            Subtype: 'Widget',
            FT: 'Sig',
            T: PDFHexString.fromText(fieldName),
            TU: PDFHexString.fromText(sigEl.label || fieldName),
            Rect: [left, pdfY, left + width, pdfY + height],
            P: pdfPage.ref,
            F: 4,
            Ff: (sigEl.locked ? 1 : 0) | (sigEl.required ? 2 : 0),
            AP: { N: sigApRef },
            MK: { R: rotDeg },
            YudaoMeta: {
              ElementType: PDFName.of('signature'),
              Label: PDFHexString.fromText(sigEl.label || 'Signature'),
              ...(sigEl.signerName ? { SignerName: PDFHexString.fromText(sigEl.signerName) } : {}),
              ...(sigEl.signedAt ? { SignedAt: PDFString.of(sigEl.signedAt) } : {}),
              ...(sigEl.reason ? { Reason: PDFHexString.fromText(sigEl.reason) } : {}),
              ...(sigEl.signatureDataUri
                ? { SignatureDataUri: PDFString.of(sigEl.signatureDataUri) }
                : {}),
              Left: left,
              Top: top,
              Width: width,
              Height: height,
              Angle: rotDeg,
            },
          };

          if (sigEl.signerName || sigEl.signatureDataUri) {
            sigWidgetObj.V = pdfDoc.context.obj({
              Type: 'Sig',
              Filter: PDFName.of('Adobe.PPKLite'),
              SubFilter: PDFName.of('adbe.pkcs7.detached'),
              Name: PDFHexString.fromText(sigEl.signerName || sigEl.label || 'Signed'),
              ...(sigEl.signedAt ? { M: PDFString.of(sigEl.signedAt) } : {}),
              ...(sigEl.reason ? { Reason: PDFHexString.fromText(sigEl.reason) } : {}),
            });
          }

          const sigRef = pdfDoc.context.register(pdfDoc.context.obj(sigWidgetObj));
          pdfPage.node.addAnnot(sigRef);
          form.acroForm.addField(sigRef);
        } else {
          pdfPage.drawRectangle({
            x: left,
            y: pdfY,
            width,
            height,
            color: rgb(0.98, 0.985, 0.995),
            borderColor: rgb(0.55, 0.62, 0.72),
            borderWidth: 0.9,
            borderDashArray: sigEl.signerName || sigEl.signatureDataUri ? undefined : [3, 2],
          });
          pdfPage.drawLine({
            start: { x: left + 6, y: pdfY + 8 },
            end: { x: left + Math.max(12, width - 6), y: pdfY + 8 },
            thickness: 0.65,
            color: rgb(0.45, 0.52, 0.62),
          });
          if (sigEl.signatureDataUri) {
            const sigImgEntry = await embedImageWithMetaFromSrc(pdfDoc, sigEl.signatureDataUri);
            if (sigImgEntry) {
              pdfPage.drawImage(sigImgEntry.image, {
                x: left + 4,
                y: pdfY + 9,
                width: Math.max(12, width - 8),
                height: Math.max(10, height - 12),
              });
            }
          } else {
            const sigLabel = sigEl.signerName
              ? `Signed: ${sigEl.signerName}${sigEl.signedAt ? ` (${sigEl.signedAt.slice(0, 10)})` : ''}`
              : (sigEl.label || 'Signature');
            await drawTextBox(
              pdfDoc,
              pdfPage,
              pageHeight,
              sigLabel,
              left + 4,
              top + 2,
              Math.max(16, width - 8),
              Math.max(12, height - 10),
              {
                fontSize: 9.5,
                color: sigEl.signerName ? '#1B1C1F' : '#4E5565',
                textAlign: 'left',
                verticalAlign: 'middle',
                padding: 2,
                ...sigEl.style,
              },
              cjkState,
              { colorType: elColorType }
            );
          }
        }
      } else if (el.type === PdfElementType.IMAGE) {
        let src = el.src ?? '';
        if (el.resourceId && snapshot.resourceBindings?.[el.resourceId]) {
          src = snapshot.resourceBindings[el.resourceId].dataUri;
        }
        if (effectiveData && el.bindingField) {
          const boundSrc = getByPath(effectiveData, el.bindingField);
          if (typeof boundSrc === 'string' && boundSrc) src = boundSrc;
        }
        const imgEntry = await embedImageWithMetaFromSrc(pdfDoc, src);
        const img = imgEntry?.image ?? null;
        const exifOrientation = imgEntry?.exifOrientation ?? 1;
        const crop = el.crop ? normalizeImageCrop(el.crop) : null;
        const hasCrop = Boolean(
          crop && (crop.left > 0 || crop.top > 0 || crop.right > 0 || crop.bottom > 0)
        );
        if (img && hasCrop && crop) {
          const visW = Math.max(0.05, 1 - crop.left - crop.right);
          const visH = Math.max(0.05, 1 - crop.top - crop.bottom);
          const clipX = Math.round(left * 100) / 100;
          const clipY = Math.round(pdfY * 100) / 100;
          const clipW = Math.round(width * 100) / 100;
          const clipH = Math.round(height * 100) / 100;
          const drawW = Math.round((clipW / visW) * 100) / 100;
          const drawH = Math.round((clipH / visH) * 100) / 100;
          const drawX = Math.round((clipX - crop.left * drawW) * 100) / 100;
          const drawY = Math.round((clipY - crop.bottom * drawH) * 100) / 100;
          const imgKey = pdfPage.node.newXObject('ImCrop', img.ref);
          const [ma, mb, mc, md, me, mf] = computeExifTransformMatrix(
            exifOrientation,
            drawX,
            drawY,
            drawW,
            drawH
          );
          pdfPage.pushOperators(
            pushGraphicsState(),
            rectangle(clipX, clipY, clipW, clipH),
            clip(),
            endPath(),
            concatTransformationMatrix(ma, mb, mc, md, me, mf),
            drawObject(imgKey),
            popGraphicsState()
          );
        } else if (img && exifOrientation !== 1) {
          const fitMode = el.fit ?? 'contain';
          const swapped = isExifDimensionsSwapped(exifOrientation);
          const intrinsicW = swapped ? img.height : img.width;
          const intrinsicH = swapped ? img.width : img.height;
          const placement = computeImageFitPlacement(
            { x: left, y: pdfY, width, height },
            intrinsicW,
            intrinsicH,
            fitMode,
            el.objectPosition
          );
          const imgKey = pdfPage.node.newXObject('ImExif', img.ref);
          const [ma, mb, mc, md, me, mf] = computeExifTransformMatrix(
            exifOrientation,
            placement.drawX,
            placement.drawY,
            placement.drawWidth,
            placement.drawHeight
          );
          if (placement.needsClip) {
            pdfPage.pushOperators(
              pushGraphicsState(),
              rectangle(placement.clipX, placement.clipY, placement.clipWidth, placement.clipHeight),
              clip(),
              endPath(),
              concatTransformationMatrix(ma, mb, mc, md, me, mf),
              drawObject(imgKey),
              popGraphicsState()
            );
          } else {
            pdfPage.pushOperators(
              pushGraphicsState(),
              concatTransformationMatrix(ma, mb, mc, md, me, mf),
              drawObject(imgKey),
              popGraphicsState()
            );
          }
        } else if (img) {
          const fitMode = el.fit ?? 'contain';
          const placement = computeImageFitPlacement(
            { x: left, y: pdfY, width, height },
            img.width,
            img.height,
            fitMode,
            el.objectPosition
          );
          if (placement.needsClip) {
            pdfPage.pushOperators(
              pushGraphicsState(),
              rectangle(placement.clipX, placement.clipY, placement.clipWidth, placement.clipHeight),
              clip(),
              endPath()
            );
            pdfPage.drawImage(img, {
              x: placement.drawX,
              y: placement.drawY,
              width: placement.drawWidth,
              height: placement.drawHeight,
              opacity: el.opacity,
            });
            pdfPage.pushOperators(popGraphicsState());
          } else {
            pdfPage.drawImage(img, {
              x: placement.drawX,
              y: placement.drawY,
              width: placement.drawWidth,
              height: placement.drawHeight,
              opacity: el.opacity,
            });
          }
        }
      } else if (el.type === PdfElementType.QRCODE) {
        const qrContent =
          resolveTemplateString(el.content, el.bindingField, effectiveData, pageCtx) ||
          'https://univer.ai';
        try {
          const vectorQrEl: IPdfBarcodeElement = {
            id: el.id,
            type: PdfElementType.BARCODE,
            content: qrContent,
            barcodeFormat: 'qrcode',
            displayValue: false,
            foregroundColor: el.foregroundColor ?? '#111827',
            backgroundColor: el.backgroundColor ?? '#ffffff',
            opacity: el.opacity,
            transform: { ...el.transform, left, top, width, height },
          };
          await drawUnifiedVectorBarcode(
            pdfDoc,
            pdfPage,
            pageHeight,
            vectorQrEl,
            qrContent,
            cjkState,
            elColorType
          );
        } catch {
          // Ignore malformed QR payloads
        }
      } else if (el.type === PdfElementType.BARCODE) {
        const bcContent = resolveTemplateString(el.content, el.bindingField, effectiveData, pageCtx) || '12345678';
        const shiftedBcEl: IPdfBarcodeElement = {
          ...el,
          transform: { ...el.transform, left, top, width, height },
        };
        await drawUnifiedVectorBarcode(
          pdfDoc,
          pdfPage,
          pageHeight,
          shiftedBcEl,
          bcContent,
          cjkState,
          elColorType
        );
      } else if (el.type === PdfElementType.TABLE) {
        const chunks =
          tableChunksByElementId[elementId] ??
          paginatePdfTableRows(el, resolveDynamicTableRawRows(el, effectiveData), pageHeight, {
            marginTopPt,
            marginBottomPt,
            tablePagination: options?.render?.tablePagination ?? el.pagination,
            repeatHeader: options?.render?.repeatHeader ?? el.repeatHeader,
          });
        const activeChunk = chunks[chunkIndex];
        if (activeChunk && !activeChunk.deferredOrphanHeader) {
          const tableTop =
            chunkIndex > 0 && planItem.tableFlowPlan
              ? planItem.tableFlowPlan.continuationTableTop + offsetYPt
              : chunkIndex > 0 && chunks[0]?.deferredOrphanHeader
                ? Math.max(24, marginTopPt || 36) + offsetYPt
                : top;
          const shiftedTableEl: IPdfTableElement = {
            ...el,
            transform: { ...el.transform, left, top: tableTop },
          };
          await drawTableChunk(
            pdfDoc,
            pdfPage,
            pageHeight,
            shiftedTableEl,
            activeChunk,
            cjkState,
            elColorType,
            {
              repeatHeader: options?.render?.repeatHeader,
              zebraParity: options?.render?.zebraParity,
            }
          );
        }
      } else if (el.type === PdfElementType.ANNOTATION) {
        const annotEl = el as IPdfAnnotationElement;
        const annotType = annotEl.annotationType ?? 'highlight';
        const rawHexColor =
          annotEl.color ??
          annotEl.markup?.color ??
          annotEl.ink?.stroke?.color ??
          (annotEl.metadata?.inkStroke as { color?: string } | undefined)?.color;
        const col =
          parseHexColor(rawHexColor) ??
          (annotType === 'highlight'
            ? { r: 0.98, g: 0.8, b: 0.08, a: 1 }
            : annotType === 'stickyNote' || annotType === 'text'
              ? { r: 0.96, g: 0.62, b: 0.04, a: 1 }
              : annotType === 'squiggly'
                ? { r: 0.98, g: 0.45, b: 0.09, a: 1 }
                : { r: 0.94, g: 0.27, b: 0.27, a: 1 });
        const op =
          annotEl.opacity ??
          annotEl.markup?.opacity ??
          annotEl.ink?.stroke?.opacity ??
          (annotType === 'highlight' ? 0.38 : 0.95);

        if (annotType === 'highlight') {
          pdfPage.drawRectangle({
            x: left,
            y: pdfY,
            width,
            height,
            color: rgb(col.r, col.g, col.b),
            opacity: op,
            borderWidth: 0,
          });
        } else if (annotType === 'underline') {
          pdfPage.drawLine({
            start: { x: left, y: pdfY + 1.5 },
            end: { x: left + width, y: pdfY + 1.5 },
            thickness: 1.5,
            color: rgb(col.r, col.g, col.b),
            opacity: op,
          });
        } else if (annotType === 'strikeout') {
          pdfPage.drawLine({
            start: { x: left, y: pdfY + height / 2 },
            end: { x: left + width, y: pdfY + height / 2 },
            thickness: 1.5,
            color: rgb(col.r, col.g, col.b),
            opacity: op,
          });
        } else if (annotType === 'ink') {
          const rawPaths =
            annotEl.ink?.paths ??
            (annotEl.metadata?.inkPaths as ReadonlyArray<ReadonlyArray<{ x: number; y: number }>> | undefined) ??
            [];
          const strokeWidth =
            annotEl.ink?.stroke?.width ??
            (annotEl.metadata?.inkStroke as { width?: number } | undefined)?.width ??
            1.75;
          for (const pathPts of rawPaths) {
            for (let pIdx = 1; pIdx < pathPts.length; pIdx++) {
              const p0 = pathPts[pIdx - 1];
              const p1 = pathPts[pIdx];
              pdfPage.drawLine({
                start: { x: p0.x, y: pageHeight - p0.y },
                end: { x: p1.x, y: pageHeight - p1.y },
                thickness: strokeWidth,
                color: rgb(col.r, col.g, col.b),
                opacity: op,
              });
            }
          }
        } else if (annotType === 'square') {
          pdfPage.drawRectangle({
            x: left,
            y: pdfY,
            width,
            height,
            borderColor: rgb(col.r, col.g, col.b),
            borderWidth: 1.5,
            borderOpacity: op,
          });
        } else if (annotType === 'circle') {
          pdfPage.drawEllipse({
            x: left + width / 2,
            y: pdfY + height / 2,
            xScale: width / 2,
            yScale: height / 2,
            borderColor: rgb(col.r, col.g, col.b),
            borderWidth: 1.5,
            borderOpacity: op,
          });
        } else if (annotType === 'line') {
          pdfPage.drawLine({
            start: { x: left, y: pdfY + height / 2 },
            end: { x: left + width, y: pdfY + height / 2 },
            thickness: 1.5,
            color: rgb(col.r, col.g, col.b),
            opacity: op,
          });
        } else if (annotType === 'squiggly') {
          const step = 3.5;
          const segments: string[] = [];
          let curX = 0;
          let peak = false;
          while (curX <= width) {
            const curY = peak ? Math.max(0, height - 4.2) : Math.max(0, height - 1.2);
            segments.push(`${curX === 0 ? 'M' : 'L'} ${Math.round(curX * 10) / 10},${Math.round(curY * 10) / 10}`);
            curX += step;
            peak = !peak;
          }
          if (segments.length >= 2) {
            pdfPage.drawSvgPath(segments.join(' '), {
              x: left,
              y: pageHeight - top,
              borderColor: rgb(col.r, col.g, col.b),
              borderWidth: 1.3,
              borderOpacity: op,
            });
          }
        } else if (annotType === 'stickyNote') {
          pdfPage.drawRectangle({
            x: left,
            y: pdfY,
            width,
            height,
            color: rgb(1, 0.97, 0.86),
            borderColor: rgb(col.r, col.g, col.b),
            borderWidth: 1.2,
            opacity: op,
          });
          const lineLeft = left + Math.min(5, width * 0.2);
          const lineRight = left + Math.max(lineLeft + 4, width * 0.8);
          pdfPage.drawLine({
            start: { x: lineLeft, y: pdfY + height * 0.65 },
            end: { x: lineRight, y: pdfY + height * 0.65 },
            thickness: 1,
            color: rgb(col.r, col.g, col.b),
          });
          pdfPage.drawLine({
            start: { x: lineLeft, y: pdfY + height * 0.4 },
            end: { x: lineLeft + (lineRight - lineLeft) * 0.72, y: pdfY + height * 0.4 },
            thickness: 1,
            color: rgb(col.r, col.g, col.b),
          });
        }

        const pdfSubtype =
          annotType === 'highlight'
            ? 'Highlight'
            : annotType === 'underline'
              ? 'Underline'
              : annotType === 'strikeout'
                ? 'StrikeOut'
                : annotType === 'squiggly'
                  ? 'Squiggly'
                  : 'Text';

        const effectiveStatus = annotEl.reviewStatus ?? annotEl.status;
        const replyLines = (annotEl.replies ?? []).map((r) => `[${r.author}] ${r.content}`);
        const threadSummary = [
          effectiveStatus
            ? `[${effectiveStatus.toUpperCase()}] ${annotEl.comment ?? ''}`.trim()
            : (annotEl.comment ?? ''),
          ...replyLines,
        ]
          .filter(Boolean)
          .join('\n');

        const pdfReviewStateMap: Record<string, string> = {
          accepted: 'Accepted',
          rejected: 'Rejected',
          completed: 'Completed',
          cancelled: 'Cancelled',
          resolved: 'Completed',
          open: 'None',
        };
        const pdfReviewState = effectiveStatus ? pdfReviewStateMap[effectiveStatus] : undefined;

        const annotDictEntries: Record<string, any> = {
          Type: 'Annot',
          Subtype: pdfSubtype,
          Rect: [left, pdfY, left + width, pdfY + height],
          C: [col.r, col.g, col.b],
          CA: op,
          T: PDFHexString.fromText(annotEl.author || 'Reviewer'),
          Contents: PDFHexString.fromText(threadSummary),
          ...(pdfReviewState
            ? {
                StateModel: PDFString.of('Review'),
                State: PDFString.of(pdfReviewState),
              }
            : {}),
        };
        if (pdfSubtype !== 'Text') {
          annotDictEntries.QuadPoints = [
            left,
            pdfY + height,
            left + width,
            pdfY + height,
            left,
            pdfY,
            left + width,
            pdfY,
          ];
        }
        pdfPage.node.addAnnot(pdfDoc.context.register(pdfDoc.context.obj(annotDictEntries)));
      } else if (el.type === PdfElementType.REDACTION) {
        const redEl = el as IPdfRedactionElement;
        const fill = parseHexColor(redEl.fillColor ?? '#000000') ?? { r: 0, g: 0, b: 0 };
        pdfPage.drawRectangle({
          x: left,
          y: pdfY,
          width,
          height,
          color: rgb(fill.r, fill.g, fill.b),
          opacity: 1,
          borderWidth: 0,
        });
        const label = (redEl.overlayLabel ?? '').trim();
        if (label) {
          const lum = 0.299 * fill.r + 0.587 * fill.g + 0.114 * fill.b;
          const labelHex = lum > 0.55 ? '#1B1C1F' : '#ffffff';
          const labelSize = Math.min(10, Math.max(6.5, height * 0.52));
          await drawTextBox(
            pdfDoc,
            pdfPage,
            pageHeight,
            label,
            left,
            top,
            width,
            height,
            {
              fontSize: labelSize,
              fontWeight: 'bold',
              color: labelHex,
              textAlign: 'center',
              verticalAlign: 'middle',
              padding: 1,
            },
            cjkState,
            { noWrapSingleLine: true }
          );
        }
      }
      } finally {
        if (hasOpenCenterTransform) {
          pdfPage.pushOperators(popGraphicsState());
        }
        while (openBdcCount > 0) {
          pdfPage.pushOperators(PDFOperator.of('EMC' as any));
          openBdcCount--;
        }
      }
    }

    // Emit invisible searchable OCR text layer (`3 Tr`) when OCR spans exist on this page
    const ocrSpansOnPage = (allNativeSpansByPage[pageId] ?? []).filter(
      (s) => s.ocrSearchable && !s.suppressed && !suppressedSourceSet.has(s.id)
    );
    if (ocrSpansOnPage.length > 0) {
      await drawInvisibleSearchableOcrSpans(pdfDoc, pdfPage, pageHeight, ocrSpansOnPage, cjkState);
    }

    // Draw Page Header & Footer when configured
    if (headerFooterConfig?.enabled && !(headerFooterConfig.skipFirstPage && pIndex === 0)) {
      await drawPageHeaderAndFooter(
        pdfDoc,
        pdfPage,
        pageWidth,
        pageHeight,
        headerFooterConfig,
        pageCtx,
        snapshot.name || 'Untitled PDF',
        effectiveData,
        cjkState
      );
    }

    // Stamp Legal / Archive Bates Numbering when enabled
    if (batesConfig?.enabled) {
      const batesStr = formatBatesNumber(batesConfig, pIndex);
      const pos = batesConfig.position ?? 'topRight';
      const batesFs = 8.5;
      const marginX = 18;
      if (!hasNonAscii(batesStr) && cjkState?.mode !== 'subset-ttf') {
        const batesFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
        const textW = batesFont.widthOfTextAtSize(batesStr, batesFs);
        const bx = pos === 'topLeft' || pos === 'bottomLeft' ? marginX : Math.max(marginX, pageWidth - marginX - textW);
        const by = pos === 'bottomLeft' || pos === 'bottomRight' ? 14 : Math.max(14, pageHeight - 14 - batesFs);
        pdfPage.drawText(batesStr, {
          x: bx,
          y: by,
          size: batesFs,
          font: batesFont,
          color: rgb(0.18, 0.22, 0.3),
        });
      } else {
        const boxW = Math.min(220, pageWidth - marginX * 2);
        const boxLeft = pos === 'topLeft' || pos === 'bottomLeft' ? marginX : pageWidth - marginX - boxW;
        const boxTop = pos === 'bottomLeft' || pos === 'bottomRight' ? pageHeight - 26 : 10;
        await drawTextBox(
          pdfDoc,
          pdfPage,
          pageHeight,
          batesStr,
          boxLeft,
          boxTop,
          boxW,
          14,
          {
            fontSize: batesFs,
            fontWeight: 'bold',
            color: '#2E384D',
            textAlign: pos === 'topLeft' || pos === 'bottomLeft' ? 'left' : 'right',
            verticalAlign: 'middle',
            padding: 0,
          },
          cjkState,
          { noWrapSingleLine: true }
        );
      }
    }

    // Draw semi-transparent tiled (or centered) diagonal watermark across page when configured
    if (watermarkText) {
      const pageWidth = pdfPage.getWidth();
      const wmSize = Math.max(8, Math.min(72, wmCfg?.fontSize ?? 16));
      const wmOpacity = Math.max(0.03, Math.min(0.95, wmCfg?.opacity ?? 0.14));
      const wmAngle = wmCfg?.angle ?? 28;
      const wmRgb = parseHexColor(wmCfg?.color) ?? { r: 0.4, g: 0.45, b: 0.55 };
      const isTiled = wmCfg?.tiled !== false;

      if (!hasNonAscii(watermarkText)) {
        const wmFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
        if (isTiled) {
          for (let wy = 90; wy < pageHeight - 40; wy += 180) {
            for (let wx = 50; wx < pageWidth - 40; wx += 220) {
              pdfPage.drawText(watermarkText, {
                x: wx,
                y: wy,
                size: wmSize,
                font: wmFont,
                color: rgb(wmRgb.r, wmRgb.g, wmRgb.b),
                opacity: wmOpacity,
                rotate: degrees(wmAngle),
              });
            }
          }
        } else {
          pdfPage.drawText(watermarkText, {
            x: Math.max(24, pageWidth * 0.25),
            y: Math.max(40, pageHeight * 0.45),
            size: wmSize * 1.5,
            font: wmFont,
            color: rgb(wmRgb.r, wmRgb.g, wmRgb.b),
            opacity: wmOpacity,
            rotate: degrees(wmAngle),
          });
        }
      } else if (cjkState) {
        const { fontKey } = getOrRegisterPageCjkFontKey(pdfPage, cjkState);
        const hexWm = encodeVectorCjkLineHex(watermarkText, cjkState);
        for (let wy = 90; wy < pageHeight - 40; wy += isTiled ? 185 : pageHeight) {
          for (let wx = 45; wx < pageWidth - 50; wx += isTiled ? 225 : pageWidth) {
            pdfPage.pushOperators(
              pushGraphicsState(),
              beginText(),
              setFillingRgbColor(0.78, 0.81, 0.86),
              setFontAndSize(fontKey, wmSize),
              rotateAndSkewTextDegreesAndTranslate(wmAngle, 0, 0, wx, wy),
              showText(PDFHexString.of(hexWm)),
              endText(),
              popGraphicsState()
            );
          }
        }
      } else {
        const wmPng = renderTextToPngBytesInBrowser(watermarkText, 180, 32, {
          fontSize: 16,
          fontWeight: 'bold',
          color: '#64748b',
          textAlign: 'center',
          verticalAlign: 'middle',
        });
        if (wmPng) {
          const wmImg = await pdfDoc.embedPng(wmPng);
          for (let wy = 90; wy < pageHeight - 40; wy += 190) {
            for (let wx = 40; wx < pageWidth - 60; wx += 230) {
              pdfPage.drawImage(wmImg, {
                x: wx,
                y: wy,
                width: 170,
                height: 30,
                opacity: 0.15,
                rotate: degrees(26),
              });
            }
          }
        }
      }
    }
  }

  // Emit Hyperlink Actions (`/Annot /Subtype /Link`) across all rendered pages
  if (deferredLinkAnnotations.length > 0) {
    const allPages = pdfDoc.getPages();
    const findBookmarkPageIndex = (destName: string): number | undefined => {
      const normalized = destName.trim().toLowerCase();
      if (!normalized) return undefined;
      const walk = (items: IPdfBookmarkItem[] | undefined): number | undefined => {
        if (!items) return undefined;
        for (const bm of items) {
          if (bm.id.toLowerCase() === normalized || bm.title.trim().toLowerCase() === normalized) {
            return bm.pageIndex;
          }
          const sub = walk(bm.children);
          if (sub !== undefined) return sub;
        }
        return undefined;
      };
      return walk(snapshot.bookmarks ?? snapshot.metadata?.bookmarks);
    };

    for (const linkItem of deferredLinkAnnotations) {
      const hostPage = allPages[linkItem.hostPageIndex];
      if (!hostPage) continue;

      const trimmedUrl = linkItem.linkUrl?.trim() ?? '';
      const isHashUrl = trimmedUrl.startsWith('#');
      const anchorName = isHashUrl
        ? trimmedUrl.slice(1).trim()
        : (linkItem.linkDest?.trim().replace(/^#/, '') ?? '');

      if (anchorName && allPages.length > 0) {
        const elDest = elementDestinations.get(anchorName.toLowerCase());
        if (elDest) {
          const clampedIdx = Math.min(allPages.length - 1, Math.max(0, Math.floor(elDest.pageIndex)));
          const targetPage = allPages[clampedIdx];
          const destArr = pdfDoc.context.obj([
            targetPage.ref,
            PDFName.of('XYZ'),
            PDFNumber.of(elDest.x),
            PDFNumber.of(elDest.topY),
            null,
          ]);
          const actionDict = pdfDoc.context.obj({
            Type: 'Action',
            S: 'GoTo',
            D: destArr,
          });
          const linkAnnot = pdfDoc.context.obj({
            Type: 'Annot',
            Subtype: 'Link',
            Rect: [
              linkItem.left,
              linkItem.pdfY,
              linkItem.left + linkItem.width,
              linkItem.pdfY + linkItem.height,
            ],
            Border: [0, 0, 0],
            A: actionDict,
          });
          hostPage.node.addAnnot(pdfDoc.context.register(linkAnnot));
          continue;
        }

        const bmPageIdx = findBookmarkPageIndex(anchorName);
        if (typeof bmPageIdx === 'number' && bmPageIdx >= 0) {
          const clampedIdx = Math.min(allPages.length - 1, Math.max(0, Math.floor(bmPageIdx)));
          const targetPage = allPages[clampedIdx];
          const destArr = pdfDoc.context.obj([
            targetPage.ref,
            PDFName.of('XYZ'),
            PDFNumber.of(0),
            PDFNumber.of(targetPage.getHeight()),
            null,
          ]);
          const actionDict = pdfDoc.context.obj({
            Type: 'Action',
            S: 'GoTo',
            D: destArr,
          });
          const linkAnnot = pdfDoc.context.obj({
            Type: 'Annot',
            Subtype: 'Link',
            Rect: [
              linkItem.left,
              linkItem.pdfY,
              linkItem.left + linkItem.width,
              linkItem.pdfY + linkItem.height,
            ],
            Border: [0, 0, 0],
            A: actionDict,
          });
          hostPage.node.addAnnot(pdfDoc.context.register(linkAnnot));
          continue;
        }
      }

      if (trimmedUrl && !isHashUrl) {
        const actionDict = pdfDoc.context.obj({
          Type: 'Action',
          S: 'URI',
          URI: PDFString.of(trimmedUrl),
        });
        const linkAnnot = pdfDoc.context.obj({
          Type: 'Annot',
          Subtype: 'Link',
          Rect: [linkItem.left, linkItem.pdfY, linkItem.left + linkItem.width, linkItem.pdfY + linkItem.height],
          Border: [0, 0, 0],
          A: actionDict,
        });
        hostPage.node.addAnnot(pdfDoc.context.register(linkAnnot));
      } else if (
        typeof linkItem.linkPageIndex === 'number' &&
        linkItem.linkPageIndex >= 0 &&
        allPages.length > 0
      ) {
        const clampedIdx = Math.min(allPages.length - 1, Math.floor(linkItem.linkPageIndex));
        const targetPage = allPages[clampedIdx];
        const destArr = pdfDoc.context.obj([targetPage.ref, PDFName.of('XYZ'), null, null, null]);
        const linkAnnot = pdfDoc.context.obj({
          Type: 'Annot',
          Subtype: 'Link',
          Rect: [linkItem.left, linkItem.pdfY, linkItem.left + linkItem.width, linkItem.pdfY + linkItem.height],
          Border: [0, 0, 0],
          Dest: destArr,
        });
        hostPage.node.addAnnot(pdfDoc.context.register(linkAnnot));
      }
    }
  }

  // Attach navigable PDF `/Outlines` bookmark tree to catalog when configured
  const effectiveBookmarks = snapshot.bookmarks ?? snapshot.metadata?.bookmarks;
  if (effectiveBookmarks && effectiveBookmarks.length > 0) {
    attachPdfOutlinesTree(pdfDoc, effectiveBookmarks);
  }

  // Attach Embedded File Attachments (`/Names << /EmbeddedFiles ... >>`)
  const attachments = snapshot.attachments ?? snapshot.metadata?.attachments ?? [];
  if (attachments.length > 0) {
    attachEmbeddedFileAttachments(pdfDoc, attachments);
  }

  // Attach Digital Signature Envelope & Security Permissions metadata when present
  const sigEnv = snapshot.signatureEnvelope ?? snapshot.metadata?.signatureEnvelope;
  const secPerms = snapshot.securityPermissions ?? snapshot.metadata?.securityPermissions;
  if (sigEnv || secPerms) {
    const pieceDict: Record<string, any> = {};
    if (sigEnv) {
      pieceDict.UniverSignature = {
        LastModified: PDFString.of(sigEnv.signedAt || new Date().toISOString()),
        Private: pdfDoc.context.obj({
          Algorithm: PDFName.of('SHA-256'),
          Signer: PDFHexString.fromText(sigEnv.signerName),
          CertificateSubject: PDFHexString.fromText(sigEnv.certificateSubject),
          ContentDigest: PDFString.of(sigEnv.contentDigestHex),
          EnvelopeDigest: PDFString.of(sigEnv.envelopeDigestHex),
        }),
      };
    }
    if (secPerms) {
      pieceDict.UniverSecurity = {
        LastModified: PDFString.of(new Date().toISOString()),
        Private: pdfDoc.context.obj({
          AllowPrint: secPerms.allowPrint !== false ? PDFBool.True : PDFBool.False,
          AllowCopy: secPerms.allowCopy !== false ? PDFBool.True : PDFBool.False,
          AllowModify: secPerms.allowModify !== false ? PDFBool.True : PDFBool.False,
          ...(secPerms.openPasswordHash
            ? { OpenPasswordHash: PDFString.of(secPerms.openPasswordHash) }
            : {}),
        }),
      };
    }
    pdfDoc.catalog.set(PDFName.of('PieceInfo'), pdfDoc.context.obj(pieceDict));
  }

  // Attach PDF/UA Tagged Accessibility Tree (`/MarkInfo` & `/StructTreeRoot`)
  if (accessibilityTagged) {
    attachTaggedStructTreeRoot(pdfDoc, snapshot, taggedStructItems, totalPhysicalPages, options?.lang);
  }

  // Attach PDF/A-1b XMP Dublin Core `/Metadata` & sRGB `/OutputIntents`
  if (pdfACompliant) {
    attachPdfAComplianceMetadata(pdfDoc, snapshot, accessibilityTagged);
  }

  // Configure `/AcroForm` `/DR` font resources & `/DA` default appearance cleanly before pruning/saving
  if (interactiveForm && hasAnyAcroWidget) {
    const acroDict = pdfDoc.getForm().acroForm.dict;
    const helv = await ensureAcroHelvetica();
    let drDict = pdfDoc.context.lookupMaybe(acroDict.get(PDFName.of('DR')), PDFDict);
    if (!drDict) {
      drDict = pdfDoc.context.obj({});
      acroDict.set(PDFName.of('DR'), drDict);
    }
    let fontDict = pdfDoc.context.lookupMaybe(drDict.get(PDFName.of('Font')), PDFDict);
    if (!fontDict) {
      fontDict = pdfDoc.context.obj({});
      drDict.set(PDFName.of('Font'), fontDict);
    }
    fontDict.set(PDFName.of('Helv'), helv.ref);
    if (acroCjkState) {
      fontDict.set(PDFName.of('FCjk'), acroCjkState.type0FontRef);
    }
    acroDict.set(
      PDFName.of('DA'),
      PDFString.of(acroCjkState ? '/FCjk 11 Tf 0 0 0 rg' : '/Helv 11 Tf 0 0 0 rg')
    );
    acroDict.delete(PDFName.of('NeedAppearances'));
  }

  // Compress raw streams & prune unreferenced indirect objects when `optimizeSize` is requested
  if (optimizeSize) {
    pruneUnreferencedObjectsAndCompressStreams(pdfDoc);
  }

  const effectiveSecurity = options?.security ?? snapshot.security ?? snapshot.metadata?.security;
  const shouldEncrypt = isPdfSecurityActive(effectiveSecurity);

  throwIfExportAborted();
  if (shouldEncrypt && !options?.diagnosticGridOverlay) {
    await applyPdfSecurityToDocument(pdfDoc, effectiveSecurity!);
    const encryptedSavedBytes =
      interactiveForm && hasAnyAcroWidget
        ? await pdfDoc.save({ useObjectStreams: false, updateFieldAppearances: false })
        : await pdfDoc.save({ useObjectStreams: false });
    throwIfExportAborted();
    return encryptedSavedBytes;
  }

  const savedPdfBytes =
    interactiveForm && hasAnyAcroWidget
      ? await pdfDoc.save({ updateFieldAppearances: false })
      : await pdfDoc.save();
  throwIfExportAborted();

  if (options?.diagnosticGridOverlay) {
    const gridOpts =
      typeof options.diagnosticGridOverlay === 'object' ? options.diagnosticGridOverlay : undefined;
    const overlaidBytes = await overlayDiagnosticGridOnPdfBytes(savedPdfBytes, snapshot, gridOpts);
    return shouldEncrypt ? await encryptPdfBytes(overlaidBytes, effectiveSecurity!) : overlaidBytes;
  }

  return savedPdfBytes;
}

/**
 * Alias for `exportPdfBytes`: compiles an `IPdfUnitData` snapshot (with optional dataset bindings
 * and `unit.security` / `options.security` encryption) into PDF binary bytes (`Uint8Array`).
 */
export const exportPdfUnitToBytes = exportPdfBytes;

function decodePdfObjAsString(obj: unknown): string {
  if (!obj) return '';
  if (obj instanceof PDFHexString || obj instanceof PDFString || obj instanceof PDFName) {
    return obj.decodeText();
  }
  return '';
}

function extractSigDictValue(doc: PDFDocument, fieldOrWidgetDict: PDFDict): string {
  const metaDict = doc.context.lookupMaybe(fieldOrWidgetDict.get(PDFName.of('YudaoMeta')), PDFDict);
  if (metaDict) {
    const dataUri = decodePdfObjAsString(metaDict.get(PDFName.of('SignatureDataUri')));
    if (dataUri) return dataUri;
    const signer = decodePdfObjAsString(metaDict.get(PDFName.of('SignerName')));
    if (signer) return signer;
  }
  const vDict = doc.context.lookupMaybe(fieldOrWidgetDict.get(PDFName.of('V')), PDFDict);
  if (vDict) {
    const signerName = decodePdfObjAsString(vDict.get(PDFName.of('Name')));
    if (signerName) return signerName;
    if (vDict.get(PDFName.of('Contents')) || vDict.get(PDFName.of('Type'))) {
      return 'signed';
    }
  }
  const vStr = decodePdfObjAsString(fieldOrWidgetDict.get(PDFName.of('V')));
  return vStr || '';
}

/**
 * Loads an interactive PDF binary (`Uint8Array`) via `PDFDocument.load`, inspects all `AcroForm`
 * fields (`PDFTextField`, `PDFCheckBox`, `PDFDropdown`, `PDFOptionList`, `PDFRadioGroup`, `/FT /Sig`),
 * and returns `{ [fieldName]: value }`.
 */
export async function extractAcroFormValuesFromPdfBytes(
  pdfBytes: Uint8Array
): Promise<Record<string, string | boolean>> {
  const doc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const form = doc.getForm();
  const fields = form.getFields();
  const values: Record<string, string | boolean> = {};

  for (const field of fields) {
    const name = field.getName();
    if (field instanceof PDFCheckBox) {
      values[name] = field.isChecked();
    } else if (field instanceof PDFTextField) {
      values[name] = field.getText() ?? '';
    } else if (field instanceof PDFDropdown) {
      const selected = field.getSelected();
      values[name] = selected[0] ?? '';
    } else if (field instanceof PDFOptionList) {
      const selected = field.getSelected();
      values[name] = selected.length > 1 ? selected.join(', ') : (selected[0] ?? '');
    } else if (field instanceof PDFRadioGroup) {
      values[name] = field.getSelected() ?? '';
    } else {
      const ft = decodePdfObjAsString(field.acroField.dict.get(PDFName.of('FT')));
      if (ft === 'Sig') {
        values[name] = extractSigDictValue(doc, field.acroField.dict);
      }
    }
  }

  // Also inspect page-level `/Annots` `/Subtype /Widget` for standalone `/FT /Sig` or `/FT /Ch` widgets
  for (const page of doc.getPages()) {
    const annots = page.node.Annots();
    if (!annots) continue;
    for (let i = 0; i < annots.size(); i++) {
      const wDict = doc.context.lookupMaybe(annots.get(i), PDFDict);
      if (!wDict) continue;
      if (decodePdfObjAsString(wDict.get(PDFName.of('Subtype'))) !== 'Widget') continue;
      const tName = decodePdfObjAsString(wDict.get(PDFName.of('T')));
      if (!tName || Object.prototype.hasOwnProperty.call(values, tName)) continue;
      const ft = decodePdfObjAsString(wDict.get(PDFName.of('FT')));
      if (ft === 'Sig') {
        values[tName] = extractSigDictValue(doc, wDict);
      } else if (ft === 'Ch') {
        const vObj = wDict.get(PDFName.of('V'));
        const vArr = doc.context.lookupMaybe(vObj, PDFArray);
        if (vArr) {
          const items: string[] = [];
          for (let k = 0; k < vArr.size(); k++) {
            const s = decodePdfObjAsString(vArr.get(k));
            if (s) items.push(s);
          }
          values[tName] = items.length > 1 ? items.join(', ') : (items[0] ?? '');
        } else {
          values[tName] = decodePdfObjAsString(vObj);
        }
      }
    }
  }

  return values;
}

/**
 * Extracts interactive form values from `CHECKBOX`, `RADIO_GROUP`, `SELECT`, and keyed `TEXT` elements
 * (`@pdfme/ui` `Form.getInputs()` parity).
 */
export function extractPdfFormValues(snapshot: IPdfUnitData): Record<string, string | boolean> {
  const out: Record<string, string | boolean> = {};
  for (const pageId of snapshot.document.pageOrder) {
    const map = snapshot.editState.elementsByPage[pageId] ?? {};
    const order = snapshot.editState.elementOrderByPage[pageId] ?? Object.keys(map);
    for (const id of order) {
      const el = map[id];
      if (!el || el.hidden) continue;
      const key = el.formFieldName || el.fieldKey || el.bindingField || el.name || el.id;
      if (el.type === PdfElementType.CHECKBOX) {
        out[key] = Boolean(el.checked);
      } else if (el.type === PdfElementType.CIRCLE_MARK) {
        out[key] = isCircleMarkChecked(el);
      } else if (el.type === PdfElementType.DATE_TIME) {
        out[key] = el.value ?? '';
      } else if (el.type === PdfElementType.RADIO_GROUP || el.type === PdfElementType.SELECT) {
        out[key] = el.value ?? '';
      } else if (el.type === PdfElementType.SIGNATURE) {
        out[key] = el.signatureDataUri || el.signerName || '';
      } else if (el.type === PdfElementType.TEXT && (el.formFieldName || el.fieldKey || el.bindingField)) {
        out[key] = el.content ?? '';
      }
    }
  }
  return out;
}

/**
 * Fills interactive form values back into an `IPdfUnitData` snapshot (`@pdfme/ui` `Form.setInputs()` parity).
 */
export function fillPdfFormValues(
  snapshot: IPdfUnitData,
  values: Record<string, unknown>
): IPdfUnitData {
  const next = Tools.deepClone(snapshot);
  for (const pageId of next.document.pageOrder) {
    const map = next.editState.elementsByPage[pageId] ?? {};
    for (const el of Object.values(map)) {
      const key = el.formFieldName || el.fieldKey || el.bindingField || el.name || el.id;
      const val = getByPath(values, key);
      if (val === undefined) continue;
      if (el.type === PdfElementType.CHECKBOX) {
        el.checked = val === true || val === 'true' || val === '1' || val === 'Yes' || val === 'On';
      } else if (el.type === PdfElementType.CIRCLE_MARK) {
        const nextChecked = val === true || val === 'true' || val === '1' || val === 1 || val === 'Yes' || val === 'On';
        el.checked = nextChecked;
        el.content = nextChecked ? 'true' : 'false';
      } else if (el.type === PdfElementType.DATE_TIME) {
        el.value = val == null ? '' : String(val);
      } else if (el.type === PdfElementType.RADIO_GROUP || el.type === PdfElementType.SELECT) {
        el.value = val == null ? '' : String(val);
      } else if (el.type === PdfElementType.SIGNATURE) {
        const strVal = val == null ? '' : String(val);
        if (strVal.startsWith('data:image/')) {
          el.signatureDataUri = strVal;
        } else {
          el.signerName = strVal;
        }
      } else if (el.type === PdfElementType.TEXT) {
        if (mayBeJson(val) || (val && typeof val === 'object' && !Array.isArray(val))) {
          el.content = resolveMultiVariableText(el.content, val);
        } else {
          el.content = val == null ? '' : String(val);
        }
      }
    }
  }
  next.rev = (next.rev || 1) + 1;
  return next;
}

/**
 * Batch Mail-Merge PDF Engine (`@pdfme/generator` multi-input `generate({ template, inputs: [...] })` parity):
 * Renders each record in `records` against `snapshot` and merges all pages into a single continuous PDF document.
 */
export async function exportBatchPdfBytes(
  snapshot: IPdfUnitData,
  records: Array<Record<string, unknown>>,
  options?: IPdfExportOptions
): Promise<Uint8Array> {
  if (!records.length) {
    return exportPdfBytes(snapshot, undefined, options);
  }
  if (records.length === 1) {
    return exportPdfBytes(snapshot, records[0], options);
  }

  const mergedPdf = await PDFDocument.create();
  let runningStartPage = Math.max(1, Number(snapshot.metadata?.startPageNumber ?? 1) || 1);
  let runningBatesNumber = Math.max(0, Math.floor(snapshot.metadata?.batesConfig?.startNumber ?? 1));

  const effectiveSecurity = options?.security ?? snapshot.security ?? snapshot.metadata?.security;
  const recordOptions: IPdfExportOptions | undefined = isPdfSecurityActive(effectiveSecurity)
    ? { ...(options ?? {}), security: { enabled: false } }
    : options;

  for (let i = 0; i < records.length; i++) {
    const recordSnap: IPdfUnitData = {
      ...snapshot,
      ...(isPdfSecurityActive(effectiveSecurity) ? { security: { enabled: false } } : {}),
      metadata: {
        ...(snapshot.metadata ?? {}),
        ...(isPdfSecurityActive(effectiveSecurity) ? { security: { enabled: false } } : {}),
        startPageNumber: runningStartPage,
        ...(snapshot.metadata?.batesConfig
          ? {
              batesConfig: {
                ...snapshot.metadata.batesConfig,
                startNumber: runningBatesNumber,
              },
            }
          : {}),
      },
    };
    const subBytes = await exportPdfBytes(recordSnap, records[i], recordOptions);
    const subDoc = await PDFDocument.load(subBytes);
    const copiedPages = await mergedPdf.copyPages(subDoc, subDoc.getPageIndices());
    for (const page of copiedPages) {
      mergedPdf.addPage(page);
    }
    const subPageCount = Math.max(1, subDoc.getPageCount());
    runningStartPage += subPageCount;
    runningBatesNumber += subPageCount;
  }

  if (isPdfSecurityActive(effectiveSecurity)) {
    await applyPdfSecurityToDocument(mergedPdf, effectiveSecurity!);
    return await mergedPdf.save({ useObjectStreams: false });
  }

  return await mergedPdf.save();
}

/**
 * Generates a printable `1mm / 5mm / 10mm` millimeter calibration ruler & crosshair test-sheet PDF
 * anchored from top-left `(0, 0)` so operators can test-print onto physical pre-printed forms
 * and read exact `printerOffsetXMm` / `printerOffsetYMm` hardware feed offsets.
 */
export async function exportCalibrationGridPdfBytes(pageSize?: IPdfPageSize): Promise<Uint8Array> {
  const sz = pageSize ?? PDF_PAGE_PRESETS.A4;
  const pdfDoc = await PDFDocument.create();
  const page = pdfDoc.addPage([sz.width, sz.height]);
  const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

  const widthPt = sz.width;
  const heightPt = sz.height;
  const maxXMm = Math.floor(ptToMm(widthPt));
  const maxYMm = Math.floor(ptToMm(heightPt));

  const fineColor = rgb(0.75, 0.8, 0.86);
  const midColor = rgb(0.55, 0.65, 0.78);
  const majorColor = rgb(0.15, 0.39, 0.92);
  const crossColor = rgb(0.86, 0.15, 0.15);
  const labelColor = rgb(0.1, 0.16, 0.28);

  // 1mm / 5mm / 10mm vertical ticks & grid lines along X from left=0
  for (let mm = 0; mm <= maxXMm; mm += 1) {
    const x = mmToPt(mm);
    const isMajor10 = mm % 10 === 0;
    const isMid5 = !isMajor10 && mm % 5 === 0;

    // Top edge precision ruler ticks
    const tickLen = isMajor10 ? 9 : isMid5 ? 5.5 : 2.8;
    page.drawLine({
      start: { x, y: heightPt },
      end: { x, y: heightPt - tickLen },
      thickness: isMajor10 ? 0.65 : isMid5 ? 0.4 : 0.22,
      color: isMajor10 ? majorColor : midColor,
    });

    if (isMajor10) {
      page.drawLine({
        start: { x, y: heightPt },
        end: { x, y: 0 },
        thickness: mm === 0 ? 0.9 : 0.38,
        color: majorColor,
        opacity: mm === 0 ? 0.9 : 0.42,
      });
      if (mm > 0 && x + 14 < widthPt) {
        page.drawText(`${mm}`, {
          x: x + 1.5,
          y: heightPt - 13.5,
          size: 6.2,
          font: fontBold,
          color: labelColor,
        });
      }
    } else if (isMid5) {
      page.drawLine({
        start: { x, y: heightPt - tickLen },
        end: { x, y: 0 },
        thickness: 0.18,
        color: fineColor,
        dashArray: [2, 2],
        opacity: 0.5,
      });
    }
  }

  // 1mm / 5mm / 10mm horizontal ticks & grid lines along Y from top=0
  for (let mm = 0; mm <= maxYMm; mm += 1) {
    const y = heightPt - mmToPt(mm);
    const isMajor10 = mm % 10 === 0;
    const isMid5 = !isMajor10 && mm % 5 === 0;

    const tickLen = isMajor10 ? 9 : isMid5 ? 5.5 : 2.8;
    page.drawLine({
      start: { x: 0, y },
      end: { x: tickLen, y },
      thickness: isMajor10 ? 0.65 : isMid5 ? 0.4 : 0.22,
      color: isMajor10 ? majorColor : midColor,
    });

    if (isMajor10) {
      page.drawLine({
        start: { x: 0, y },
        end: { x: widthPt, y },
        thickness: mm === 0 ? 0.9 : 0.38,
        color: majorColor,
        opacity: mm === 0 ? 0.9 : 0.42,
      });
      if (mm > 0 && y > 10) {
        page.drawText(`${mm}`, {
          x: 10.5,
          y: y + 1.5,
          size: 6.2,
          font: fontBold,
          color: labelColor,
        });
      }
    } else if (isMid5) {
      page.drawLine({
        start: { x: tickLen, y },
        end: { x: widthPt, y },
        thickness: 0.18,
        color: fineColor,
        dashArray: [2, 2],
        opacity: 0.5,
      });
    }
  }

  // Labeled 10mm coordinate crosshairs (every 20mm labeled with `(X,Y)` + 10mm red crosshair ticks)
  for (let xmm = 10; xmm < maxXMm; xmm += 10) {
    for (let ymm = 10; ymm < maxYMm; ymm += 10) {
      const cx = mmToPt(xmm);
      const cy = heightPt - mmToPt(ymm);
      page.drawLine({
        start: { x: cx - 2.5, y: cy },
        end: { x: cx + 2.5, y: cy },
        thickness: 0.55,
        color: crossColor,
        opacity: 0.75,
      });
      page.drawLine({
        start: { x: cx, y: cy - 2.5 },
        end: { x: cx, y: cy + 2.5 },
        thickness: 0.55,
        color: crossColor,
        opacity: 0.75,
      });
      if (xmm % 30 === 0 && ymm % 30 === 0 && cx + 28 < widthPt && cy - 8 > 0) {
        page.drawText(`(${xmm},${ymm})`, {
          x: cx + 2,
          y: cy - 6.5,
          size: 5.4,
          font: fontRegular,
          color: crossColor,
        });
      }
    }
  }

  // Origin (0,0) badge & calibration instructions box
  const cardX = mmToPt(Math.min(20, Math.max(12, maxXMm * 0.12)));
  const cardTopMm = Math.min(22, Math.max(14, maxYMm * 0.15));
  const cardW = Math.min(widthPt - cardX - 14, 250);
  const cardH = 42;
  const cardY = heightPt - mmToPt(cardTopMm) - cardH;

  if (cardW >= 120 && cardY > 12) {
    page.drawRectangle({
      x: cardX,
      y: cardY,
      width: cardW,
      height: cardH,
      color: rgb(1, 1, 1),
      borderColor: majorColor,
      borderWidth: 0.9,
      opacity: 0.94,
    });
    page.drawText('UNIVER PDF MILLIMETER CALIBRATION RULER (1mm / 5mm / 10mm)', {
      x: cardX + 6,
      y: cardY + 29,
      size: 7.2,
      font: fontBold,
      color: labelColor,
    });
    page.drawText(
      `Origin: Top-Left (0,0) mm | Paper: ${ptToMm(widthPt)} x ${ptToMm(heightPt)} mm (${Math.round(widthPt)} x ${Math.round(heightPt)} pt)`,
      {
        x: cardX + 6,
        y: cardY + 17,
        size: 6.2,
        font: fontRegular,
        color: labelColor,
      }
    );
    page.drawText(
      'Measure printed crosshair shift (mm) -> set printerOffsetXMm / printerOffsetYMm',
      {
        x: cardX + 6,
        y: cardY + 6,
        size: 6,
        font: fontRegular,
        color: crossColor,
      }
    );
  }

  return await pdfDoc.save();
}

/**
 * Overlays a millimeter diagnostic coordinate grid (minor + major lines, top/left millimeter ruler labels)
 * AND dashed element bounding boxes + `fieldName (type)` badges onto existing PDF bytes.
 */
export async function overlayDiagnosticGridOnPdfBytes(
  pdfBytes: Uint8Array,
  snapshot?: IPdfUnitData | IPdfmeTemplate | null,
  options?: IDiagnosticGridOverlayOptions
): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const pages = pdfDoc.getPages();
  if (pages.length === 0) {
    return await pdfDoc.save({ updateFieldAppearances: false });
  }

  const unitSnapshot: IPdfUnitData | null = snapshot
    ? 'schemas' in snapshot && Array.isArray((snapshot as IPdfmeTemplate).schemas)
      ? fromPdfmeTemplate(snapshot as IPdfmeTemplate)
      : (snapshot as IPdfUnitData)
    : null;

  const minorStepMm = Math.max(1, options?.minorStepMm ?? 5);
  const majorStepMm = Math.max(minorStepMm, options?.majorStepMm ?? 10);
  const showRulerLabels = options?.showRulerLabels !== false;
  const showElementBounds = options?.showElementBounds !== false;
  const showElementLabels = options?.showElementLabels !== false;
  const gridOpacity = Math.max(0.05, Math.min(1, options?.gridOpacity ?? 0.35));

  const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  let lazyCjkState: IVectorCjkEmbedState | null = null;

  const minorCol = rgb(0.49, 0.525, 0.596);
  const majorCol = rgb(0.173, 0.325, 0.945);
  const rulerTextCol = rgb(0.192, 0.212, 0.247);
  const boxCol = rgb(0.173, 0.325, 0.945);
  const badgeBgCol = rgb(0.953, 0.961, 1);

  const staticEls: IPdfPageElement[] =
    unitSnapshot?.document?.metadata?.staticSchemaElements ??
    unitSnapshot?.metadata?.staticSchemaElements ??
    [];

  for (let pIdx = 0; pIdx < pages.length; pIdx++) {
    const page = pages[pIdx];
    const widthPt = page.getWidth();
    const heightPt = page.getHeight();
    const maxXMm = Math.floor(ptToMm(widthPt));
    const maxYMm = Math.floor(ptToMm(heightPt));

    for (let xMm = 0; xMm <= maxXMm; xMm += minorStepMm) {
      const x = mmToPt(xMm);
      const isMajor = xMm % majorStepMm === 0;
      page.drawLine({
        start: { x, y: heightPt },
        end: { x, y: 0 },
        thickness: isMajor ? 0.42 : 0.2,
        color: isMajor ? majorCol : minorCol,
        dashArray: isMajor ? undefined : [1.8, 1.8],
        opacity: isMajor ? gridOpacity : gridOpacity * 0.72,
      });
      if (isMajor && showRulerLabels && x + 12 < widthPt) {
        page.drawText(`${xMm}`, {
          x: x + 1.5,
          y: Math.max(4, heightPt - 8.5),
          size: 5.5,
          font: fontBold,
          color: rulerTextCol,
          opacity: Math.min(1, gridOpacity + 0.35),
        });
      }
    }

    for (let yMm = 0; yMm <= maxYMm; yMm += minorStepMm) {
      const y = heightPt - mmToPt(yMm);
      const isMajor = yMm % majorStepMm === 0;
      page.drawLine({
        start: { x: 0, y },
        end: { x: widthPt, y },
        thickness: isMajor ? 0.42 : 0.2,
        color: isMajor ? majorCol : minorCol,
        dashArray: isMajor ? undefined : [1.8, 1.8],
        opacity: isMajor ? gridOpacity : gridOpacity * 0.72,
      });
      if (isMajor && showRulerLabels && yMm > 0 && y > 6) {
        page.drawText(`${yMm}`, {
          x: 2,
          y: y + 1.2,
          size: 5.5,
          font: fontBold,
          color: rulerTextCol,
          opacity: Math.min(1, gridOpacity + 0.35),
        });
      }
    }

    if (unitSnapshot && showElementBounds) {
      const pageOrder = unitSnapshot.document?.pageOrder ?? [];
      const pageId =
        pageOrder.length > 0 ? pageOrder[Math.min(pIdx, pageOrder.length - 1)] : undefined;
      const map = pageId ? (unitSnapshot.editState?.elementsByPage?.[pageId] ?? {}) : {};
      const order = pageId
        ? (unitSnapshot.editState?.elementOrderByPage?.[pageId] ?? Object.keys(map))
        : [];
      const elementsForPage: IPdfPageElement[] = [];
      for (const id of order) {
        const el = map[id];
        if (el && !el.hidden) elementsForPage.push(el);
      }
      for (const sEl of staticEls) {
        if (sEl && !sEl.hidden) elementsForPage.push(sEl);
      }

      for (const el of elementsForPage) {
        const { left, top, width, height } = el.transform;
        const pdfY = heightPt - top - height;
        page.drawRectangle({
          x: left,
          y: pdfY,
          width,
          height,
          borderColor: boxCol,
          borderWidth: 0.75,
          borderDashArray: [3, 2],
          borderOpacity: 0.85,
        });

        if (showElementLabels) {
          const fieldName = el.name || el.formFieldName || el.fieldKey || el.bindingField || el.id;
          const badgeLabel = `${fieldName} (${el.type})`;
          const badgeFs = 5.8;
          const badgeH = 9;
          const badgeY = Math.min(heightPt - badgeH - 1, pdfY + height + 0.5);

          if (hasNonAscii(badgeLabel)) {
            if (!lazyCjkState) {
              lazyCjkState = initVectorCjkEmbedState(pdfDoc, unitSnapshot, undefined, {
                cjkTextMode: 'cid-vector',
              });
            }
            const estW = Math.min(
              Math.max(24, widthPt - left - 2),
              measureVectorCjkLine(badgeLabel, badgeFs, lazyCjkState!) + 6
            );
            page.drawRectangle({
              x: left,
              y: badgeY,
              width: estW,
              height: badgeH,
              color: badgeBgCol,
              borderColor: boxCol,
              borderWidth: 0.4,
              opacity: 0.92,
            });
            drawVectorCjkTextBox(
              page,
              heightPt,
              badgeLabel,
              left + 2,
              heightPt - badgeY - badgeH,
              estW - 2,
              badgeH,
              {
                fontSize: badgeFs,
                color: '#2C53F1',
                verticalAlign: 'middle',
                padding: 0,
              },
              lazyCjkState!,
              true
            );
          } else {
            const textW = fontRegular.widthOfTextAtSize(badgeLabel, badgeFs);
            const badgeW = Math.min(Math.max(24, widthPt - left - 2), textW + 5);
            page.drawRectangle({
              x: left,
              y: badgeY,
              width: badgeW,
              height: badgeH,
              color: badgeBgCol,
              borderColor: boxCol,
              borderWidth: 0.4,
              opacity: 0.92,
            });
            page.drawText(badgeLabel, {
              x: left + 2,
              y: badgeY + 2,
              size: badgeFs,
              font: fontBold,
              color: boxCol,
            });
          }
        }
      }
    }
  }

  return await pdfDoc.save({ updateFieldAppearances: false });
}

export interface IPdfExportCapabilitiesReport {
  pageCount: number;
  elementCount: number;
  hasBasePdf: boolean;
  snapshotByteSize: number;
  warnings: string[];
}

export function inspectPdfExportCapabilities(
  snapshot: Partial<IPdfUnitData> | null | undefined
): IPdfExportCapabilitiesReport {
  const pageCount = snapshot?.document?.pageOrder?.length ?? 0;
  const elementCount = Object.values(snapshot?.editState?.elementsByPage ?? {}).reduce(
    (sum, m) => sum + Object.keys(m ?? {}).length,
    0
  );
  const hasBasePdf = Boolean(snapshot?.sourceDocumentRef?.dataUri);
  let snapshotByteSize = 0;
  try {
    snapshotByteSize = new TextEncoder().encode(JSON.stringify(snapshot ?? {})).byteLength;
  } catch {
    snapshotByteSize = 0;
  }
  const warnings: string[] = [];
  if (typeof document === 'undefined') {
    warnings.push('非浏览器环境缺少 Canvas，中文建议开启 cid-vector / subset-ttf 或走服务端渲染');
  }
  return {
    pageCount,
    elementCount,
    hasBasePdf,
    snapshotByteSize,
    warnings,
  };
}
