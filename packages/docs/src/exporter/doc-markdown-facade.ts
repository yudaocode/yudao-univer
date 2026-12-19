import {
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type ICustomRange,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type IResourceHook,
  type ITable,
  type ITableCell,
  type ITableRow,
  type ITextRun,
  type ITextStyle,
  LocaleType,
  NumberUnitType,
  TableAlignmentType,
  TableRowHeightRule,
  TableTextWrapType,
  Tools,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { ReplaceDocUnitSnapshotCommand } from '../commands/doc-sdt.command';
import { UniverDocsExtPlugin } from '../plugin';
import type {
  DocCalloutPreset,
  DocEmbeddedChartType,
  DocEmbeddedShapeKind,
  DocListGlyphType,
  IDocCalloutBlock,
  IDocEmbeddedChart,
  IDocEmbeddedCodeBlockEntry,
  IDocEmbeddedShape,
  IDocLatexFormulaSpec,
  IDocQuoteBlock,
} from '../types/doc-sdt';
import {
  DOC_SUPPORTED_CHART_TYPES,
  renderDocChartSvg,
  renderDocChartToSvgDataUri,
  renderDocShapeSvg,
  renderDocShapeToSvgDataUri,
} from '../utils/doc-charts-and-shapes';
import { layoutLatexFormulaWidget } from '../utils/doc-latex-engine';
import {
  encodeUtf8Base64DataUri,
  tokenizeCodeLineForHighlight,
} from '../utils/doc-medical-and-blocks';
import { getDocListsFromSnapshot } from '../utils/doc-notes-and-lists';
import {
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
import {
  listDocCallouts,
  listDocQuotes,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
} from '../utils/doc-v204-enhancements';
import type { DocMarkdownAlign } from './doc-markdown';

export const DOC_MARKDOWN_SOURCE_MAP_RESOURCE = 'UNIVER_DOC_MARKDOWN_SOURCE_MAP_PLUGIN';

// ============================================================================
// Public 1.6.3 Specification Types & Error
// ============================================================================

export interface DocMarkdownSourcePosition {
  readonly line: number;
  readonly column: number;
  readonly offset: number;
  readonly endOffset: number;
}

export interface DocMarkdownSourceMapEntry {
  readonly id: string;
  readonly kind: string;
  readonly source: DocMarkdownSourcePosition;
  readonly parentId?: string;
  readonly paragraphIds: readonly string[];
  readonly objectIds: readonly string[];
}

export interface DocMarkdownDiagnostic {
  readonly severity: 'error' | 'warning';
  readonly code: string;
  readonly message: string;
  readonly source?: DocMarkdownSourcePosition;
}

export interface DocMarkdownAsset {
  readonly data: Uint8Array | string;
  readonly mimeType?: string;
  readonly width?: number;
  readonly height?: number;
}

export interface CompileDocMarkdownOptions {
  readonly targetUnitId: string;
  readonly title?: string;
  readonly assetResolver?: (
    reference: string,
    kind: 'image' | 'chart' | 'shape'
  ) => Promise<DocMarkdownAsset>;
}

export interface CompileDocMarkdownFileOptions extends CompileDocMarkdownOptions {
  readonly assetRoot?: string;
}

export interface CompileDocMarkdownResult {
  readonly formatVersion: 1;
  readonly targetUnitId: string;
  readonly title: string;
  readonly javascript: string;
  readonly program: string;
  readonly documentData: IDocumentData;
  readonly diagnostics: readonly DocMarkdownDiagnostic[];
  readonly sourceMap: readonly DocMarkdownSourceMapEntry[];
}

export class DocMarkdownCompileError extends Error {
  readonly diagnostics: readonly DocMarkdownDiagnostic[];

  constructor(diagnostics: readonly DocMarkdownDiagnostic[]) {
    const list = Array.isArray(diagnostics) && diagnostics.length > 0
      ? diagnostics
      : [
          {
            severity: 'error' as const,
            code: 'DOC_MARKDOWN_COMPILE_ERROR',
            message: 'Document Markdown compilation failed.',
          },
        ];
    super(`[${list[0]!.code}] ${list[0]!.message}`);
    this.name = 'DocMarkdownCompileError';
    this.diagnostics = Object.freeze(list.map((d) => ({ ...d })));
    Object.setPrototypeOf(this, new.target.prototype);
  }
}

export interface CompileDocMarkdownReadOptions {
  readonly targetUnitId: string;
  /** The runtime map from the previous successful generation, update or read. */
  readonly sourceMap?: readonly DocMarkdownSourceMapEntry[];
  /** Generated top-level blocks whose current native contents should be read. */
  readonly blockIds?: readonly string[];
  /** Optional detached snapshot for direct in-memory read. */
  readonly documentData?: IDocumentData;
  /** Optional live FDocument handle for direct in-memory read. */
  readonly document?: {
    save: () => IDocumentData;
    getId?: () => string;
  };
}

export interface CompileDocMarkdownReadResult {
  readonly formatVersion: 1;
  readonly targetUnitId: string;
  /** Read-only Facade program. Its return value is a DocMarkdownReadResult. */
  readonly javascript: string;
  readonly program: string;
}

export interface DocMarkdownReadAsset {
  /** Safe relative path referenced by the exported Markdown. */
  readonly path: string;
  readonly kind: 'image' | 'chart' | 'shape';
  readonly mimeType: string;
  /** reference assets must be resolved through the application's authenticated asset port before writing. */
  readonly encoding: 'utf8' | 'base64' | 'reference';
  readonly data: string;
}

export interface DocMarkdownReadDiagnostic extends DocMarkdownDiagnostic {
  readonly blockId: string;
}

export interface DocMarkdownReadResult {
  readonly formatVersion: 1;
  readonly unitId: string;
  readonly blockIds: readonly string[];
  /** Empty if any selected block cannot be represented without silently losing content. */
  readonly markdown: string;
  readonly assets: readonly DocMarkdownReadAsset[];
  readonly diagnostics: readonly DocMarkdownReadDiagnostic[];
  /** Refreshed selected native identities, merged with untouched prior mappings. */
  readonly sourceMap: readonly DocMarkdownSourceMapEntry[];
}

export interface ResolveDocMarkdownReadAssetsOptions {
  /** Resolves only current native asset references; the SDK performs no network requests. */
  readonly assetResolver: (
    reference: string,
    asset: DocMarkdownReadAsset
  ) => Promise<DocMarkdownAsset>;
}

export interface ReadDocMarkdownPorts {
  /** Read the program and its authoritative revision under the same synchronized runtime lease. */
  readonly read?: (program: string) => Promise<{
    readonly value: unknown;
    readonly revision: number;
  }>;
  readonly assetResolver?: ResolveDocMarkdownReadAssetsOptions['assetResolver'];
}

export interface CompileDocMarkdownUpdateOptions extends CompileDocMarkdownOptions {
  /** The source map returned by the previous successful execution, including native ids. */
  readonly sourceMap: readonly DocMarkdownSourceMapEntry[];
  /** Explicit top-level block ids to replace. Omit for full-document incremental update. */
  readonly blockIds?: readonly string[];
  /** Optional existing document snapshot to splice untouched blocks when updating a subset. */
  readonly existingDocumentData?: IDocumentData;
}

export interface CompileDocMarkdownUpdateFileOptions
  extends CompileDocMarkdownUpdateOptions,
    CompileDocMarkdownFileOptions {}

export interface WriteDocMarkdownExportOptions {
  readonly markdownPath: string;
  /** Write the current native mapping and authoritative revision as a reusable sidecar. */
  readonly sourceMapPath?: string;
}

export interface HeadlessUniverRuntimeHandle {
  readonly univerAPI: FUniver;
  readonly univer?: Univer;
  readonly dispose?: () => void | Promise<void>;
}

export type HeadlessUniverFactory = () =>
  | HeadlessUniverRuntimeHandle
  | FUniver
  | Promise<HeadlessUniverRuntimeHandle | FUniver>;

export interface MaterializeDocProgramInput {
  readonly javascript: string;
  readonly targetUnitId: string;
}

export interface MaterializeDocProgramOptions {
  readonly createUniver?: HeadlessUniverFactory;
}

export interface MaterializedDocProgramResult {
  readonly data: IDocumentData;
  readonly value?: unknown;
}

// ============================================================================
// Base64 / UTF-8 / MIME Browser-Safe Utilities
// ============================================================================

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]!);
  }
  return btoa(binary);
}

function base64ToBytes(b64: string): Uint8Array {
  const clean = b64.replace(/\s+/g, '');
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(clean, 'base64'));
  }
  const bin = atob(clean);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function inferMimeTypeFromReference(ref: string, fallback = 'image/png'): string {
  const lower = ref.split('?')[0]!.split('#')[0]!.toLowerCase();
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.bmp')) return 'image/bmp';
  if (lower.endsWith('.json')) return 'application/json';
  return fallback;
}

function inferExtensionFromMimeType(mimeType: string): string {
  const lower = mimeType.toLowerCase();
  if (lower.includes('svg')) return '.svg';
  if (lower.includes('jpeg') || lower.includes('jpg')) return '.jpg';
  if (lower.includes('gif')) return '.gif';
  if (lower.includes('webp')) return '.webp';
  if (lower.includes('json')) return '.json';
  return '.png';
}

function isSafeRelativeAssetPath(relPath: string): boolean {
  if (!relPath || typeof relPath !== 'string') return false;
  if (relPath.startsWith('/') || relPath.startsWith('\\') || /^[a-zA-Z]:/.test(relPath)) {
    return false;
  }
  if (/[\u0000-\u001F]/.test(relPath)) return false;
  const parts = relPath.split(/[\\/]+/);
  return parts.every((seg) => seg.length > 0 && seg !== '.' && seg !== '..');
}

function sanitizeAssetExportPath(candidate: string, fallbackBase: string, mimeType: string): string {
  const clean = candidate.split('?')[0]!.split('#')[0]!.replace(/\\/g, '/').replace(/^\/+/, '');
  if (
    isSafeRelativeAssetPath(clean) &&
    !/^(?:https?:|data:|blob:|file:|ref:)/i.test(clean)
  ) {
    return clean;
  }
  const ext = inferExtensionFromMimeType(mimeType);
  return `assets/${fallbackBase.replace(/[^a-zA-Z0-9._-]/g, '_')}${ext}`;
}

function escapeSvgXml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildPlaceholderImageDataUri(alt: string, url: string): string {
  const safeAlt = escapeSvgXml((alt || 'Image').slice(0, 36));
  const safeUrl = escapeSvgXml(url.slice(0, 48));
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="240" height="72" viewBox="0 0 240 72"><rect x="1" y="1" width="238" height="70" rx="6" fill="#F9FAFB" stroke="#E3E5EA"/><text x="14" y="30" fill="#1B1C1F" font-size="12" font-weight="600" font-family="sans-serif">${safeAlt}</text><text x="14" y="50" fill="#7D8698" font-size="10" font-family="monospace">${safeUrl}</text></svg>`;
  return encodeUtf8Base64DataUri('image/svg+xml', svg);
}

// ============================================================================
// Source Position Scanner (Exact 1-based Line/Column & 0-based Offset/EndOffset)
// ============================================================================

interface RawSourceLine {
  readonly lineNumber: number; // 1-based
  readonly startOffset: number; // 0-based inclusive
  readonly endOffset: number; // 0-based exclusive (excluding CR/LF)
  readonly rawEndOffset: number; // 0-based exclusive (including CR/LF)
  readonly text: string;
}

class MarkdownSourceIndex {
  readonly source: string;
  readonly lines: readonly RawSourceLine[];

  constructor(source: string) {
    this.source = source;
    const lines: RawSourceLine[] = [];
    let lineNum = 1;
    let lineStart = 0;
    let i = 0;
    const n = source.length;

    while (i < n) {
      const ch = source[i];
      if (ch === '\r' || ch === '\n') {
        const contentEnd = i;
        if (ch === '\r' && i + 1 < n && source[i + 1] === '\n') {
          i += 2;
        } else {
          i += 1;
        }
        lines.push({
          lineNumber: lineNum++,
          startOffset: lineStart,
          endOffset: contentEnd,
          rawEndOffset: i,
          text: source.slice(lineStart, contentEnd),
        });
        lineStart = i;
      } else {
        i++;
      }
    }

    lines.push({
      lineNumber: lineNum,
      startOffset: lineStart,
      endOffset: n,
      rawEndOffset: n,
      text: source.slice(lineStart, n),
    });
    this.lines = lines;
  }

  positionAt(offset: number, endOffset: number): DocMarkdownSourcePosition {
    const clampedStart = Math.max(0, Math.min(offset, this.source.length));
    const clampedEnd = Math.max(clampedStart, Math.min(endOffset, this.source.length));

    let lo = 0;
    let hi = this.lines.length - 1;
    let hitIdx = 0;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const line = this.lines[mid]!;
      if (clampedStart < line.startOffset) {
        hi = mid - 1;
      } else if (
        clampedStart >= line.rawEndOffset &&
        mid < this.lines.length - 1
      ) {
        lo = mid + 1;
      } else {
        hitIdx = mid;
        break;
      }
    }

    const hitLine = this.lines[hitIdx]!;
    return {
      line: hitLine.lineNumber,
      column: clampedStart - hitLine.startOffset + 1,
      offset: clampedStart,
      endOffset: clampedEnd,
    };
  }
}

// ============================================================================
// SourceMap Validation (`parseDocMarkdownSourceMap` & `parseDocMarkdownReadResult`)
// ============================================================================

function isFiniteInt(val: unknown): val is number {
  return typeof val === 'number' && Number.isFinite(val) && Number.isInteger(val);
}

function validateSourcePosition(
  pos: unknown,
  pathLabel: string
): DocMarkdownSourcePosition {
  if (!pos || typeof pos !== 'object' || Array.isArray(pos)) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_SOURCE_MAP',
        message: `${pathLabel} must be a non-null source position object.`,
      },
    ]);
  }
  const raw = pos as Record<string, unknown>;
  if (
    !isFiniteInt(raw.line) ||
    raw.line < 1 ||
    !isFiniteInt(raw.column) ||
    raw.column < 1 ||
    !isFiniteInt(raw.offset) ||
    raw.offset < 0 ||
    !isFiniteInt(raw.endOffset) ||
    raw.endOffset < raw.offset
  ) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_SOURCE_MAP',
        message: `${pathLabel} must contain integer line >= 1, column >= 1, offset >= 0, and endOffset >= offset.`,
      },
    ]);
  }
  return {
    line: raw.line,
    column: raw.column,
    offset: raw.offset,
    endOffset: raw.endOffset,
  };
}

/**
 * Validate an execution source map, serialized JSON string, or an execution result containing one.
 */
export function parseDocMarkdownSourceMap(
  value: unknown
): readonly DocMarkdownSourceMapEntry[] {
  let unwrapped: unknown = value;
  if (typeof unwrapped === 'string') {
    try {
      unwrapped = JSON.parse(unwrapped);
    } catch {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_SOURCE_MAP',
          message: 'Serialized source map is not valid JSON.',
        },
      ]);
    }
  }

  if (
    unwrapped &&
    typeof unwrapped === 'object' &&
    !Array.isArray(unwrapped) &&
    'sourceMap' in (unwrapped as Record<string, unknown>)
  ) {
    unwrapped = (unwrapped as Record<string, unknown>).sourceMap;
  }

  if (!Array.isArray(unwrapped)) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_SOURCE_MAP',
        message: 'Expected sourceMap to be an array of DocMarkdownSourceMapEntry objects.',
      },
    ]);
  }

  const seenIds = new Set<string>();
  const validated: DocMarkdownSourceMapEntry[] = [];

  for (let i = 0; i < unwrapped.length; i++) {
    const item = unwrapped[i];
    if (!item || typeof item !== 'object' || Array.isArray(item)) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_SOURCE_MAP',
          message: `sourceMap[${i}] must be a plain object.`,
        },
      ]);
    }
    const rec = item as Record<string, unknown>;
    if (typeof rec.id !== 'string' || rec.id.trim().length === 0) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_SOURCE_MAP',
          message: `sourceMap[${i}].id must be a non-empty string.`,
        },
      ]);
    }
    if (seenIds.has(rec.id)) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_SOURCE_MAP',
          message: `Duplicate sourceMap entry id "${rec.id}".`,
        },
      ]);
    }
    seenIds.add(rec.id);

    if (typeof rec.kind !== 'string' || rec.kind.trim().length === 0) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_SOURCE_MAP',
          message: `sourceMap[${i}].kind must be a non-empty string.`,
        },
      ]);
    }

    const source = validateSourcePosition(rec.source, `sourceMap[${i}].source`);

    let parentId: string | undefined;
    if (rec.parentId !== undefined) {
      if (typeof rec.parentId !== 'string' || rec.parentId.trim().length === 0) {
        throw new DocMarkdownCompileError([
          {
            severity: 'error',
            code: 'INVALID_SOURCE_MAP',
            message: `sourceMap[${i}].parentId must be a non-empty string when provided.`,
          },
        ]);
      }
      if (rec.parentId === rec.id) {
        throw new DocMarkdownCompileError([
          {
            severity: 'error',
            code: 'INVALID_SOURCE_MAP',
            message: `sourceMap[${i}].parentId must not reference itself.`,
          },
        ]);
      }
      parentId = rec.parentId;
    }

    if (
      !Array.isArray(rec.paragraphIds) ||
      !rec.paragraphIds.every((p) => typeof p === 'string' && p.trim().length > 0)
    ) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_SOURCE_MAP',
          message: `sourceMap[${i}].paragraphIds must be an array of non-empty strings.`,
        },
      ]);
    }

    if (
      !Array.isArray(rec.objectIds) ||
      !rec.objectIds.every((o) => typeof o === 'string' && o.trim().length > 0)
    ) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_SOURCE_MAP',
          message: `sourceMap[${i}].objectIds must be an array of non-empty strings.`,
        },
      ]);
    }

    validated.push({
      id: rec.id,
      kind: rec.kind,
      source,
      ...(parentId !== undefined ? { parentId } : {}),
      paragraphIds: Object.freeze([...(rec.paragraphIds as string[])]),
      objectIds: Object.freeze([...(rec.objectIds as string[])]),
    });
  }

  // Verify parentIds exist if referenced
  for (const entry of validated) {
    if (entry.parentId !== undefined && !seenIds.has(entry.parentId)) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_SOURCE_MAP',
          message: `sourceMap entry "${entry.id}" references missing parentId "${entry.parentId}".`,
        },
      ]);
    }
  }

  return Object.freeze(validated);
}

/**
 * Validate a runtime export before an application writes its Markdown or asset files.
 */
export function parseDocMarkdownReadResult(value: unknown): DocMarkdownReadResult {
  let raw: unknown = value;
  if (typeof raw === 'string') {
    try {
      raw = JSON.parse(raw);
    } catch {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_READ_RESULT',
          message: 'Serialized DocMarkdownReadResult is not valid JSON.',
        },
      ]);
    }
  }

  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_READ_RESULT',
        message: 'Expected DocMarkdownReadResult to be an object.',
      },
    ]);
  }

  const obj = raw as Record<string, unknown>;
  if (obj.formatVersion !== 1) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_READ_RESULT',
        message: `Unsupported formatVersion "${String(obj.formatVersion)}"; expected 1.`,
      },
    ]);
  }
  if (typeof obj.unitId !== 'string' || obj.unitId.trim().length === 0) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_READ_RESULT',
        message: 'DocMarkdownReadResult.unitId must be a non-empty string.',
      },
    ]);
  }
  if (!Array.isArray(obj.blockIds) || !obj.blockIds.every((b) => typeof b === 'string')) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_READ_RESULT',
        message: 'DocMarkdownReadResult.blockIds must be an array of strings.',
      },
    ]);
  }
  if (typeof obj.markdown !== 'string') {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_READ_RESULT',
        message: 'DocMarkdownReadResult.markdown must be a string.',
      },
    ]);
  }
  if (!Array.isArray(obj.assets)) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_READ_RESULT',
        message: 'DocMarkdownReadResult.assets must be an array.',
      },
    ]);
  }

  const seenNormalizedAssetPaths = new Set<string>();
  const assets: DocMarkdownReadAsset[] = obj.assets.map((item, idx) => {
    if (!item || typeof item !== 'object' || Array.isArray(item)) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_READ_RESULT',
          message: `assets[${idx}] must be an object.`,
        },
      ]);
    }
    const a = item as Record<string, unknown>;
    if (typeof a.path !== 'string' || !isSafeRelativeAssetPath(a.path)) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_ASSET_PATH',
          message: `assets[${idx}].path "${String(a.path)}" must be a safe relative path.`,
        },
      ]);
    }
    const normKey = a.path.replace(/\\/g, '/').normalize('NFC').toLowerCase();
    if (seenNormalizedAssetPaths.has(normKey)) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'DUPLICATE_ASSET_PATH',
          message: `Duplicate exported asset path "${a.path}" after NFC/case normalization.`,
        },
      ]);
    }
    seenNormalizedAssetPaths.add(normKey);

    if (a.kind !== 'image' && a.kind !== 'chart' && a.kind !== 'shape') {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_READ_RESULT',
          message: `assets[${idx}].kind must be "image", "chart", or "shape".`,
        },
      ]);
    }
    if (typeof a.mimeType !== 'string' || a.mimeType.trim().length === 0) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_READ_RESULT',
          message: `assets[${idx}].mimeType must be a non-empty string.`,
        },
      ]);
    }
    if (a.encoding !== 'utf8' && a.encoding !== 'base64' && a.encoding !== 'reference') {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_READ_RESULT',
          message: `assets[${idx}].encoding must be "utf8", "base64", or "reference".`,
        },
      ]);
    }
    if (typeof a.data !== 'string') {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_READ_RESULT',
          message: `assets[${idx}].data must be a string.`,
        },
      ]);
    }
    return {
      path: a.path,
      kind: a.kind,
      mimeType: a.mimeType,
      encoding: a.encoding,
      data: a.data,
    };
  });

  if (!Array.isArray(obj.diagnostics)) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_READ_RESULT',
        message: 'DocMarkdownReadResult.diagnostics must be an array.',
      },
    ]);
  }
  const diagnostics: DocMarkdownReadDiagnostic[] = obj.diagnostics.map((d, idx) => {
    if (!d || typeof d !== 'object' || Array.isArray(d)) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_READ_RESULT',
          message: `diagnostics[${idx}] must be an object.`,
        },
      ]);
    }
    const rec = d as Record<string, unknown>;
    if (rec.severity !== 'error' && rec.severity !== 'warning') {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_READ_RESULT',
          message: `diagnostics[${idx}].severity must be "error" or "warning".`,
        },
      ]);
    }
    if (
      typeof rec.code !== 'string' ||
      typeof rec.message !== 'string' ||
      typeof rec.blockId !== 'string'
    ) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_READ_RESULT',
          message: `diagnostics[${idx}] must contain string code, message, and blockId.`,
        },
      ]);
    }
    return {
      severity: rec.severity,
      code: rec.code,
      message: rec.message,
      blockId: rec.blockId,
      ...(rec.source !== undefined
        ? { source: validateSourcePosition(rec.source, `diagnostics[${idx}].source`) }
        : {}),
    };
  });

  const sourceMap = parseDocMarkdownSourceMap(obj.sourceMap);
  const hasErrorDiagnostic = diagnostics.some((d) => d.severity === 'error');

  return {
    formatVersion: 1,
    unitId: obj.unitId,
    blockIds: Object.freeze([...(obj.blockIds as string[])]),
    markdown: hasErrorDiagnostic ? '' : obj.markdown,
    assets: Object.freeze(assets),
    diagnostics: Object.freeze(diagnostics),
    sourceMap,
  };
}

// ============================================================================
// AST Block Parser with Exact Offsets & Incremental ID Reuse
// ============================================================================

const GFM_CALLOUT_PRESETS: Record<
  string,
  { preset: DocCalloutPreset; bg: string; border: string; text: string }
> = {
  NOTE: { preset: 'info', bg: '#F3F5FF', border: '#2C53F1', text: '#1B1C1F' },
  TIP: { preset: 'success', bg: '#ECFDF5', border: '#10B981', text: '#065F46' },
  IMPORTANT: { preset: 'info', bg: '#EEF2FF', border: '#4F46E5', text: '#1E1B4B' },
  WARNING: { preset: 'warning', bg: '#FFFBEB', border: '#F59E0B', text: '#92400E' },
  CAUTION: { preset: 'danger', bg: '#FEF2F2', border: '#DC2626', text: '#991B1B' },
};

type ParsedBlockNode =
  | {
      kind: 'heading';
      level: number;
      inlineText: string;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'paragraph';
      inlineText: string;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'image';
      alt: string;
      ref: string;
      title?: string;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'chart';
      rawSpec: string;
      ref?: string;
      alt?: string;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'shape';
      rawSpec: string;
      ref?: string;
      alt?: string;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'math';
      latex: string;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'code';
      language: string;
      code: string;
      unclosed: boolean;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'thematic-break';
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'callout';
      gfmType: string;
      title: string;
      bodyText: string;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'blockquote';
      inlineText: string;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'table';
      headerCells: string[];
      aligns: DocMarkdownAlign[];
      bodyRows: string[][];
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    }
  | {
      kind: 'list';
      items: Array<{
        glyphType: DocListGlyphType;
        nestingLevel: number;
        checked?: boolean;
        inlineText: string;
        source: DocMarkdownSourcePosition;
        fingerprint: string;
      }>;
      source: DocMarkdownSourcePosition;
      fingerprint: string;
    };

function splitGfmTableRow(line: string): string[] {
  let trimmed = line.trim();
  if (trimmed.startsWith('|')) trimmed = trimmed.slice(1);
  if (trimmed.endsWith('|') && !trimmed.endsWith('\\|')) trimmed = trimmed.slice(0, -1);
  const cells: string[] = [];
  let buf = '';
  for (let i = 0; i < trimmed.length; i++) {
    if (trimmed[i] === '\\' && trimmed[i + 1] === '|') {
      buf += '|';
      i++;
    } else if (trimmed[i] === '|') {
      cells.push(buf.trim());
      buf = '';
    } else {
      buf += trimmed[i];
    }
  }
  cells.push(buf.trim());
  return cells;
}

function isGfmSeparatorRow(line: string): DocMarkdownAlign[] | null {
  if (!line.includes('|')) return null;
  const cells = splitGfmTableRow(line);
  if (cells.length === 0) return null;
  const aligns: DocMarkdownAlign[] = [];
  for (const c of cells) {
    if (!/^:?-{2,}:?$/.test(c)) return null;
    const left = c.startsWith(':');
    const right = c.endsWith(':');
    aligns.push(left && right ? 'center' : right ? 'right' : left ? 'left' : 'none');
  }
  return aligns;
}

function leadingWhitespaceCount(text: string): number {
  let count = 0;
  while (count < text.length && (text[count] === ' ' || text[count] === '\t')) {
    count++;
  }
  return count;
}

function parseMarkdownBlocks(srcIdx: MarkdownSourceIndex): ParsedBlockNode[] {
  const lines = srcIdx.lines;
  const blocks: ParsedBlockNode[] = [];
  let idx = 0;

  const isSpecialBlockStarter = (lineIdx: number): boolean => {
    if (lineIdx >= lines.length) return false;
    const raw = lines[lineIdx]!.text;
    const trimmed = raw.trim();
    if (!trimmed) return true;
    if (trimmed.startsWith('$$')) return true;
    if (/^(`{3,}|~{3,})/.test(trimmed)) return true;
    if (/^:::(chart|shape)\b/i.test(trimmed)) return true;
    if (/^(?:-\s*){3,}$|^(?:\*\s*){3,}$|^(?:_\s*){3,}$/.test(trimmed)) return true;
    if (/^\s{0,3}#{1,6}\s+/.test(raw)) return true;
    if (trimmed.startsWith('>')) return true;
    if (
      raw.includes('|') &&
      lineIdx + 1 < lines.length &&
      isGfmSeparatorRow(lines[lineIdx + 1]!.text) !== null
    ) {
      return true;
    }
    if (/^\s*[-*+]\s+(?:\[[ xX]\]\s+)?/.test(raw) || /^\s*\d+[.)]\s+/.test(raw)) {
      return true;
    }
    return false;
  };

  while (idx < lines.length) {
    const curLine = lines[idx]!;
    const raw = curLine.text;
    const trimmed = raw.trim();

    if (!trimmed) {
      idx++;
      continue;
    }

    const firstTokenOffset = curLine.startOffset + leadingWhitespaceCount(raw);

    // 1. Block math `$$...$$`
    if (trimmed.startsWith('$$')) {
      if (trimmed.endsWith('$$') && trimmed.length > 4) {
        const latex = trimmed.slice(2, -2).trim();
        const pos = srcIdx.positionAt(firstTokenOffset, curLine.endOffset);
        blocks.push({
          kind: 'math',
          latex,
          source: pos,
          fingerprint: `math:${latex}`,
        });
        idx++;
        continue;
      }

      const startLineIdx = idx;
      const mathLines: string[] = [];
      const firstRest = trimmed.slice(2).trim();
      if (firstRest) mathLines.push(firstRest);
      idx++;
      let endLineIdx = startLineIdx;
      while (idx < lines.length) {
        endLineIdx = idx;
        const lText = lines[idx]!.text;
        if (lText.trim().endsWith('$$')) {
          const beforeClose = lText.trim().slice(0, -2).trim();
          if (beforeClose) mathLines.push(beforeClose);
          idx++;
          break;
        }
        mathLines.push(lText);
        idx++;
      }
      const latex = mathLines.join('\n').trim();
      const pos = srcIdx.positionAt(firstTokenOffset, lines[endLineIdx]!.endOffset);
      blocks.push({
        kind: 'math',
        latex,
        source: pos,
        fingerprint: `math:${latex}`,
      });
      continue;
    }

    // 2. Container directive `:::chart ... :::` or `:::shape ... :::`
    const containerDirective = trimmed.match(/^:::(chart|shape)(?:\s+(.*))?$/i);
    if (containerDirective) {
      const directiveKind = containerDirective[1]!.toLowerCase() as 'chart' | 'shape';
      const inlineAttr = (containerDirective[2] ?? '').trim();
      const bodyLines: string[] = inlineAttr ? [inlineAttr] : [];
      let endLineIdx = idx;
      idx++;
      while (idx < lines.length) {
        endLineIdx = idx;
        if (lines[idx]!.text.trim() === ':::') {
          idx++;
          break;
        }
        bodyLines.push(lines[idx]!.text);
        idx++;
      }
      const rawSpec = bodyLines.join('\n').trim();
      const pos = srcIdx.positionAt(firstTokenOffset, lines[endLineIdx]!.endOffset);
      blocks.push({
        kind: directiveKind,
        rawSpec,
        source: pos,
        fingerprint: `${directiveKind}:${rawSpec}`,
      });
      continue;
    }

    // 3. Fenced code block (including ```chart / ```univer-chart / ```shape / ```univer-shape)
    const fenceMatch = trimmed.match(/^(`{3,}|~{3,})([^\s`~]*)/);
    if (fenceMatch) {
      const fence = fenceMatch[1]!;
      const rawLang = (fenceMatch[2] || '').trim().toLowerCase();
      let endLineIdx = idx;
      idx++;
      const codeLines: string[] = [];
      let closed = false;
      while (idx < lines.length) {
        endLineIdx = idx;
        if (lines[idx]!.text.trim().startsWith(fence)) {
          closed = true;
          idx++;
          break;
        }
        codeLines.push(lines[idx]!.text);
        idx++;
      }
      const body = codeLines.join('\n');
      const pos = srcIdx.positionAt(firstTokenOffset, lines[endLineIdx]!.endOffset);

      if (rawLang === 'chart' || rawLang === 'univer-chart') {
        blocks.push({
          kind: 'chart',
          rawSpec: body.trim(),
          source: pos,
          fingerprint: `chart:${body.trim()}`,
        });
        continue;
      }
      if (rawLang === 'shape' || rawLang === 'univer-shape') {
        blocks.push({
          kind: 'shape',
          rawSpec: body.trim(),
          source: pos,
          fingerprint: `shape:${body.trim()}`,
        });
        continue;
      }

      const lang = rawLang || 'text';
      blocks.push({
        kind: 'code',
        language: lang,
        code: body,
        unclosed: !closed,
        source: pos,
        fingerprint: `code:${lang}:${body}`,
      });
      continue;
    }

    // 4. Thematic break / horizontal rule
    if (/^(?:-\s*){3,}$|^(?:\*\s*){3,}$|^(?:_\s*){3,}$/.test(trimmed)) {
      const pos = srcIdx.positionAt(firstTokenOffset, curLine.endOffset);
      blocks.push({
        kind: 'thematic-break',
        source: pos,
        fingerprint: 'hr',
      });
      idx++;
      continue;
    }

    // 5. ATX Heading `# H1` .. `###### H6`
    const headingMatch = raw.match(/^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$/);
    if (headingMatch) {
      const level = headingMatch[1]!.length;
      const inlineText = headingMatch[2]!;
      const pos = srcIdx.positionAt(firstTokenOffset, curLine.endOffset);
      blocks.push({
        kind: 'heading',
        level,
        inlineText,
        source: pos,
        fingerprint: `h${level}:${inlineText}`,
      });
      idx++;
      continue;
    }

    // 6. Blockquote & GFM Callouts (`> [!NOTE|TIP|IMPORTANT|WARNING|CAUTION]`)
    if (trimmed.startsWith('>')) {
      const quoteLines: string[] = [];
      let endLineIdx = idx;
      while (idx < lines.length && lines[idx]!.text.trim().startsWith('>')) {
        endLineIdx = idx;
        quoteLines.push(lines[idx]!.text.trim().replace(/^>\s?/, ''));
        idx++;
      }
      const pos = srcIdx.positionAt(firstTokenOffset, lines[endLineIdx]!.endOffset);
      const calloutHeader = quoteLines[0]?.match(
        /^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*(.*)$/i
      );
      if (calloutHeader) {
        const gfmType = calloutHeader[1]!.toUpperCase();
        const customTitle = calloutHeader[2]?.trim() || gfmType;
        const bodyText = quoteLines.slice(1).join('\n').trim();
        blocks.push({
          kind: 'callout',
          gfmType,
          title: customTitle,
          bodyText,
          source: pos,
          fingerprint: `callout:${gfmType}:${customTitle}:${bodyText}`,
        });
      } else {
        const qText = quoteLines.join(' ').trim();
        blocks.push({
          kind: 'blockquote',
          inlineText: qText,
          source: pos,
          fingerprint: `quote:${qText}`,
        });
      }
      continue;
    }

    // 7. GFM Table
    if (
      raw.includes('|') &&
      idx + 1 < lines.length &&
      isGfmSeparatorRow(lines[idx + 1]!.text) !== null
    ) {
      const headerCells = splitGfmTableRow(raw);
      const aligns = isGfmSeparatorRow(lines[idx + 1]!.text)!;
      let endLineIdx = idx + 1;
      idx += 2;
      const bodyRows: string[][] = [];
      while (
        idx < lines.length &&
        lines[idx]!.text.trim().length > 0 &&
        lines[idx]!.text.includes('|')
      ) {
        endLineIdx = idx;
        bodyRows.push(splitGfmTableRow(lines[idx]!.text));
        idx++;
      }
      const pos = srcIdx.positionAt(firstTokenOffset, lines[endLineIdx]!.endOffset);
      blocks.push({
        kind: 'table',
        headerCells,
        aligns,
        bodyRows,
        source: pos,
        fingerprint: `table:${headerCells.join('|')}::${bodyRows.map((r) => r.join('|')).join(';')}`,
      });
      continue;
    }

    // 8. Ordered / Unordered / Task List
    const parseListLine = (lineObj: RawSourceLine) => {
      const lRaw = lineObj.text;
      const task = lRaw.match(/^(\s*)[-*+]\s+\[([ xX])\]\s+(.*)$/);
      const ul = !task ? lRaw.match(/^(\s*)[-*+]\s+(.*)$/) : null;
      const ol = !task && !ul ? lRaw.match(/^(\s*)(\d+)[.)]\s+(.*)$/) : null;
      if (!task && !ul && !ol) return null;
      const indentPrefix = task?.[1] ?? ul?.[1] ?? ol?.[1] ?? '';
      const indentSpaces = indentPrefix.replace(/\t/g, '  ').length;
      const nestingLevel = Math.max(0, Math.min(8, Math.floor(indentSpaces / 2)));
      const glyphType: DocListGlyphType = task ? 'checkbox' : ol ? 'decimal' : 'bullet';
      const itemContent = task ? task[3]! : ul ? ul[2]! : ol![3]!;
      const itemOffset = lineObj.startOffset + indentPrefix.length;
      return {
        glyphType,
        nestingLevel,
        ...(task ? { checked: task[2]!.toLowerCase() === 'x' } : {}),
        inlineText: itemContent,
        source: srcIdx.positionAt(itemOffset, lineObj.endOffset),
        fingerprint: `li:${glyphType}:${nestingLevel}:${itemContent}`,
      };
    };

    const firstListItem = parseListLine(curLine);
    if (firstListItem) {
      const items = [firstListItem];
      let endLineIdx = idx;
      idx++;
      while (idx < lines.length) {
        const nextItem = parseListLine(lines[idx]!);
        if (!nextItem) break;
        items.push(nextItem);
        endLineIdx = idx;
        idx++;
      }
      const listPos = srcIdx.positionAt(firstTokenOffset, lines[endLineIdx]!.endOffset);
      blocks.push({
        kind: 'list',
        items,
        source: listPos,
        fingerprint: `list:${items.map((it) => it.fingerprint).join('|')}`,
      });
      continue;
    }

    // 9. Standalone Image / Chart / Shape shorthand line: `![alt](chart:ref)` / `![alt](shape:ref)` / `![alt](ref)`
    const standaloneImg = trimmed.match(/^!\[([^\]]*)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)$/);
    if (standaloneImg) {
      const alt = standaloneImg[1] ?? '';
      const ref = standaloneImg[2] ?? '';
      const imgTitle = standaloneImg[3];
      const pos = srcIdx.positionAt(firstTokenOffset, curLine.endOffset);
      if (/^chart:/i.test(ref)) {
        const chartRef = ref.replace(/^chart:/i, '');
        blocks.push({
          kind: 'chart',
          rawSpec: '',
          ref: chartRef,
          alt,
          source: pos,
          fingerprint: `chart-ref:${chartRef}:${alt}`,
        });
      } else if (/^shape:/i.test(ref)) {
        const shapeRef = ref.replace(/^shape:/i, '');
        blocks.push({
          kind: 'shape',
          rawSpec: '',
          ref: shapeRef,
          alt,
          source: pos,
          fingerprint: `shape-ref:${shapeRef}:${alt}`,
        });
      } else {
        blocks.push({
          kind: 'image',
          alt,
          ref,
          ...(imgTitle !== undefined ? { title: imgTitle } : {}),
          source: pos,
          fingerprint: `img:${alt}:${ref}`,
        });
      }
      idx++;
      continue;
    }

    // 10. Leaf directive `::chart[title]{ref="..."}` / `::shape[text]{type="..."}`
    const leafDirective = trimmed.match(/^::(chart|shape)(?:\[([^\]]*)\])?(?:\{([^}]*)\})?$/i);
    if (leafDirective) {
      const dirKind = leafDirective[1]!.toLowerCase() as 'chart' | 'shape';
      const label = leafDirective[2] ?? '';
      const attrRaw = leafDirective[3] ?? '';
      const attrs: Record<string, string> = {};
      const attrRe = /([a-zA-Z0-9_-]+)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s}]+))/g;
      let m: RegExpExecArray | null;
      while ((m = attrRe.exec(attrRaw)) !== null) {
        attrs[m[1]!] = m[2] ?? m[3] ?? m[4] ?? '';
      }
      const pos = srcIdx.positionAt(firstTokenOffset, curLine.endOffset);
      blocks.push({
        kind: dirKind,
        rawSpec: JSON.stringify({
          ...(dirKind === 'chart'
            ? { title: label || attrs.title, chartType: attrs.type || attrs.chartType }
            : { text: label || attrs.text, shapeType: attrs.type || attrs.shapeType }),
          ...attrs,
        }),
        ...(attrs.ref ? { ref: attrs.ref } : {}),
        alt: label,
        source: pos,
        fingerprint: `${dirKind}-dir:${label}:${attrRaw}`,
      });
      idx++;
      continue;
    }

    // 11. Paragraph (coalesce consecutive plain lines)
    const paraTexts: string[] = [raw.trim()];
    let endLineIdx = idx;
    idx++;
    while (idx < lines.length && !isSpecialBlockStarter(idx)) {
      const nextTrim = lines[idx]!.text.trim();
      if (/^!\[([^\]]*)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)$/.test(nextTrim)) break;
      if (/^::(chart|shape)\b/i.test(nextTrim)) break;
      paraTexts.push(nextTrim);
      endLineIdx = idx;
      idx++;
    }
    const inlineText = paraTexts.join(' ');
    const pos = srcIdx.positionAt(firstTokenOffset, lines[endLineIdx]!.endOffset);
    blocks.push({
      kind: 'paragraph',
      inlineText,
      source: pos,
      fingerprint: `p:${inlineText}`,
    });
  }

  return blocks;
}

// ============================================================================
// Block Identity Planner (Fresh Compilation + Incremental ID Preservation)
// ============================================================================

interface PlannedBlockIdentity {
  id: string;
  paragraphIds: string[];
  objectIds: string[];
  childItemIdentities?: Array<{
    id: string;
    paragraphIds: string[];
    objectIds: string[];
  }>;
}

function createUniqueIdGenerator(reserved: Set<string>) {
  let seq = 1;
  return (prefix: string): string => {
    while (true) {
      const candidate = `${prefix}_${seq++}`;
      if (!reserved.has(candidate)) {
        reserved.add(candidate);
        return candidate;
      }
    }
  };
}

function planFreshIdentities(blocks: readonly ParsedBlockNode[]): PlannedBlockIdentity[] {
  const reserved = new Set<string>();
  const nextId = createUniqueIdGenerator(reserved);
  return blocks.map((blk) => {
    const blockId = nextId('blk');
    if (blk.kind === 'list') {
      const children = blk.items.map(() => {
        const itemId = nextId('item');
        const pId = nextId('p');
        return { id: itemId, paragraphIds: [pId], objectIds: [] };
      });
      return {
        id: blockId,
        paragraphIds: children.flatMap((c) => c.paragraphIds),
        objectIds: [],
        childItemIdentities: children,
      };
    }
    return {
      id: blockId,
      paragraphIds: [],
      objectIds: [],
    };
  });
}

function planIncrementalIdentities(
  newBlocks: readonly ParsedBlockNode[],
  priorMap: readonly DocMarkdownSourceMapEntry[],
  explicitBlockIds?: readonly string[],
  priorDocData?: IDocumentData
): PlannedBlockIdentity[] {
  const reserved = new Set<string>();
  for (const e of priorMap) {
    reserved.add(e.id);
    for (const p of e.paragraphIds) reserved.add(p);
    for (const o of e.objectIds) reserved.add(o);
  }
  const nextId = createUniqueIdGenerator(reserved);

  const topLevelPrior = priorMap.filter((e) => e.parentId === undefined);
  const childrenByParent = new Map<string, DocMarkdownSourceMapEntry[]>();
  for (const e of priorMap) {
    if (e.parentId !== undefined) {
      const arr = childrenByParent.get(e.parentId) ?? [];
      arr.push(e);
      childrenByParent.set(e.parentId, arr);
    }
  }

  const buildFromMatchedPrior = (
    blk: ParsedBlockNode,
    prior: DocMarkdownSourceMapEntry
  ): PlannedBlockIdentity => {
    if (blk.kind === 'list') {
      const oldChildren = childrenByParent.get(prior.id) ?? [];
      const childPlans = blk.items.map((_, idx) => {
        const oldChild = oldChildren[idx];
        if (oldChild) {
          return {
            id: oldChild.id,
            paragraphIds: [...oldChild.paragraphIds],
            objectIds: [...oldChild.objectIds],
          };
        }
        return {
          id: nextId('item'),
          paragraphIds: [nextId('p')],
          objectIds: [],
        };
      });
      return {
        id: prior.id,
        paragraphIds: childPlans.flatMap((c) => c.paragraphIds),
        objectIds: [...prior.objectIds],
        childItemIdentities: childPlans,
      };
    }

    return {
      id: prior.id,
      paragraphIds: [...prior.paragraphIds],
      objectIds: [...prior.objectIds],
    };
  };

  if (explicitBlockIds !== undefined) {
    const seenExplicit = new Set<string>();
    const priorById = new Map(topLevelPrior.map((e) => [e.id, e]));
    const allPriorById = new Map(priorMap.map((e) => [e.id, e]));

    for (const bid of explicitBlockIds) {
      if (seenExplicit.has(bid)) {
        throw new DocMarkdownCompileError([
          {
            severity: 'error',
            code: 'DUPLICATE_BLOCK_ID',
            message: `Duplicate blockId "${bid}" in CompileDocMarkdownUpdateOptions.blockIds.`,
          },
        ]);
      }
      seenExplicit.add(bid);
      const foundAny = allPriorById.get(bid);
      if (!foundAny) {
        throw new DocMarkdownCompileError([
          {
            severity: 'error',
            code: 'UNKNOWN_BLOCK_ID',
            message: `Unknown blockId "${bid}" is not present in sourceMap.`,
          },
        ]);
      }
      if (foundAny.parentId !== undefined) {
        throw new DocMarkdownCompileError([
          {
            severity: 'error',
            code: 'NON_TOP_LEVEL_BLOCK_ID',
            message: `Block "${bid}" has parentId "${foundAny.parentId}" and is not a top-level block.`,
          },
        ]);
      }
    }

    return newBlocks.map((blk, idx) => {
      const targetId = explicitBlockIds[idx];
      if (targetId && priorById.has(targetId)) {
        return buildFromMatchedPrior(blk, priorById.get(targetId)!);
      }
      const freshId = nextId('blk');
      if (blk.kind === 'list') {
        const children = blk.items.map(() => ({
          id: nextId('item'),
          paragraphIds: [nextId('p')],
          objectIds: [],
        }));
        return {
          id: freshId,
          paragraphIds: children.flatMap((c) => c.paragraphIds),
          objectIds: [],
          childItemIdentities: children,
        };
      }
      return { id: freshId, paragraphIds: [], objectIds: [] };
    });
  }

  // Full-document incremental matching:
  // Extract approximate plain text per prior block if priorDocData is available for exact content matching!
  const priorTextByEntryId = new Map<string, string>();
  if (priorDocData?.body?.dataStream) {
    const stream = priorDocData.body.dataStream;
    const sortedParas = [...(priorDocData.body.paragraphs ?? [])].sort(
      (a, b) => a.startIndex - b.startIndex
    );
    const paraSpanById = new Map<string, string>();
    for (let i = 0; i < sortedParas.length; i++) {
      const p = sortedParas[i]!;
      const st = i === 0 ? 0 : sortedParas[i - 1]!.startIndex + 1;
      if (p.paragraphId) {
        paraSpanById.set(
          p.paragraphId,
          stream.slice(st, p.startIndex).replace(/[\r\n\u0000-\u001F]/g, '').trim()
        );
      }
    }
    for (const entry of topLevelPrior) {
      const joined = entry.paragraphIds
        .map((pid) => paraSpanById.get(pid) ?? '')
        .filter(Boolean)
        .join(' ');
      priorTextByEntryId.set(entry.id, joined);
    }
  }

  const blockPlainPreview = (blk: ParsedBlockNode): string => {
    switch (blk.kind) {
      case 'heading':
      case 'paragraph':
      case 'blockquote':
        return blk.inlineText.replace(/[*_`~[\]()]/g, '').trim();
      case 'callout':
        return `${blk.title} ${blk.bodyText}`.trim();
      case 'code':
        return blk.code.trim();
      case 'math':
        return blk.latex.trim();
      case 'image':
        return blk.alt || blk.ref;
      case 'table':
        return [...blk.headerCells, ...blk.bodyRows.flat()].join(' ').trim();
      case 'list':
        return blk.items.map((i) => i.inlineText.replace(/[*_`~]/g, '').trim()).join(' ');
      default:
        return blk.fingerprint;
    }
  };

  const usedPriorIds = new Set<string>();
  const matchedPriorForNew: Array<DocMarkdownSourceMapEntry | null> = new Array(
    newBlocks.length
  ).fill(null);

  // Pass 1: exact kind + content text match (handles insertions/deletions before/after unchanged blocks!)
  if (priorTextByEntryId.size > 0) {
    for (let ni = 0; ni < newBlocks.length; ni++) {
      const blk = newBlocks[ni]!;
      const preview = blockPlainPreview(blk);
      if (!preview) continue;
      const exactHit = topLevelPrior.find(
        (pe) =>
          !usedPriorIds.has(pe.id) &&
          pe.kind === blk.kind &&
          (priorTextByEntryId.get(pe.id) === preview ||
            (priorTextByEntryId.get(pe.id) ?? '').includes(preview))
      );
      if (exactHit) {
        usedPriorIds.add(exactHit.id);
        matchedPriorForNew[ni] = exactHit;
      }
    }
  }

  // Pass 2: positional / sequential same-kind matching for modified blocks
  let priorCursor = 0;
  for (let ni = 0; ni < newBlocks.length; ni++) {
    if (matchedPriorForNew[ni]) {
      const hitIdx = topLevelPrior.findIndex((p) => p.id === matchedPriorForNew[ni]!.id);
      if (hitIdx >= priorCursor) {
        priorCursor = hitIdx + 1;
      }
      continue;
    }
    const blk = newBlocks[ni]!;
    // Look ahead from priorCursor for an unused entry of the same kind before the next already-matched anchor
    const nextAnchorPriorIdx = (() => {
      for (let k = ni + 1; k < newBlocks.length; k++) {
        if (matchedPriorForNew[k]) {
          return topLevelPrior.findIndex((p) => p.id === matchedPriorForNew[k]!.id);
        }
      }
      return topLevelPrior.length;
    })();

    let candidate: DocMarkdownSourceMapEntry | null = null;
    for (let pi = priorCursor; pi < Math.max(priorCursor, nextAnchorPriorIdx); pi++) {
      const pe = topLevelPrior[pi];
      if (pe && !usedPriorIds.has(pe.id) && pe.kind === blk.kind) {
        candidate = pe;
        priorCursor = pi + 1;
        break;
      }
    }
    if (candidate) {
      usedPriorIds.add(candidate.id);
      matchedPriorForNew[ni] = candidate;
    }
  }

  return newBlocks.map((blk, ni) => {
    const matched = matchedPriorForNew[ni];
    if (matched) {
      return buildFromMatchedPrior(blk, matched);
    }
    const freshId = nextId('blk');
    if (blk.kind === 'list') {
      const children = blk.items.map(() => ({
        id: nextId('item'),
        paragraphIds: [nextId('p')],
        objectIds: [],
      }));
      return {
        id: freshId,
        paragraphIds: children.flatMap((c) => c.paragraphIds),
        objectIds: [],
        childItemIdentities: children,
      };
    }
    return { id: freshId, paragraphIds: [], objectIds: [] };
  });
}

// ============================================================================
// Asset Normalization & Document Builder
// ============================================================================

async function resolveAssetToDataUri(
  ref: string,
  kind: 'image' | 'chart' | 'shape',
  pos: DocMarkdownSourcePosition,
  options: CompileDocMarkdownOptions,
  diagnostics: DocMarkdownDiagnostic[]
): Promise<{
  dataUri?: string;
  textData?: string;
  mimeType: string;
  width?: number;
  height?: number;
  isExternalReference: boolean;
}> {
  if (ref.startsWith('data:')) {
    const mimeMatch = ref.match(/^data:([^;,]+)/i);
    return {
      dataUri: ref,
      mimeType: mimeMatch?.[1] || 'image/png',
      isExternalReference: false,
    };
  }

  if (!options.assetResolver) {
    diagnostics.push({
      severity: 'warning',
      code: 'UNRESOLVED_ASSET_REFERENCE',
      message: `External ${kind} asset "${ref}" was not resolved because no assetResolver was provided.`,
      source: pos,
    });
    return {
      mimeType: inferMimeTypeFromReference(ref),
      isExternalReference: true,
    };
  }

  let resolved: DocMarkdownAsset;
  try {
    resolved = await options.assetResolver(ref, kind);
  } catch (err) {
    const errMsg = err instanceof Error ? err.message : String(err);
    const diag: DocMarkdownDiagnostic = {
      severity: 'error',
      code: 'ASSET_RESOLVE_FAILED',
      message: `Failed to resolve ${kind} asset "${ref}": ${errMsg}`,
      source: pos,
    };
    diagnostics.push(diag);
    throw new DocMarkdownCompileError(diagnostics);
  }

  const mimeType =
    resolved.mimeType ||
    inferMimeTypeFromReference(ref, kind === 'image' ? 'image/png' : 'application/json');

  if (resolved.data instanceof Uint8Array) {
    const b64 = bytesToBase64(resolved.data);
    const textData =
      mimeType.includes('json') || mimeType.includes('svg') || mimeType.startsWith('text/')
        ? new TextDecoder().decode(resolved.data)
        : undefined;
    return {
      dataUri: `data:${mimeType};base64,${b64}`,
      textData,
      mimeType,
      width: resolved.width,
      height: resolved.height,
      isExternalReference: false,
    };
  }

  const rawStr = String(resolved.data ?? '');
  if (rawStr.startsWith('data:')) {
    return {
      dataUri: rawStr,
      mimeType,
      width: resolved.width,
      height: resolved.height,
      isExternalReference: false,
    };
  }
  if (rawStr.trimStart().startsWith('<svg')) {
    return {
      dataUri: encodeUtf8Base64DataUri('image/svg+xml', rawStr),
      textData: rawStr,
      mimeType: 'image/svg+xml',
      width: resolved.width,
      height: resolved.height,
      isExternalReference: false,
    };
  }
  if (rawStr.trimStart().startsWith('{')) {
    return {
      textData: rawStr,
      mimeType: 'application/json',
      width: resolved.width,
      height: resolved.height,
      isExternalReference: false,
    };
  }
  if (/^https?:\/\//i.test(rawStr)) {
    return {
      dataUri: rawStr,
      mimeType,
      width: resolved.width,
      height: resolved.height,
      isExternalReference: true,
    };
  }
  return {
    dataUri: `data:${mimeType};base64,${rawStr}`,
    textData: rawStr,
    mimeType,
    width: resolved.width,
    height: resolved.height,
    isExternalReference: false,
  };
}

function buildExecutableDocProgram(targetUnitId: string, documentData: IDocumentData): string {
  const serializedUnitId = JSON.stringify(targetUnitId);
  const serializedSnapshot = JSON.stringify(documentData);
  return [
    `const targetUnitId = ${serializedUnitId};`,
    `const nextSnapshot = ${serializedSnapshot};`,
    `const existingDoc = typeof univerAPI.getDocument === 'function'`,
    `  ? univerAPI.getDocument(targetUnitId)`,
    `  : (univerAPI.getActiveDocument?.()?.getId?.() === targetUnitId ? univerAPI.getActiveDocument() : null);`,
    `if (existingDoc) {`,
    `  let replaced = false;`,
    `  if (typeof univerAPI.syncExecuteCommand === 'function') {`,
    `    try {`,
    `      replaced = Boolean(univerAPI.syncExecuteCommand(${JSON.stringify(ReplaceDocUnitSnapshotCommand.id)}, { unitId: targetUnitId, snapshot: nextSnapshot }));`,
    `    } catch {`,
    `      replaced = false;`,
    `    }`,
    `  }`,
    `  if (!replaced && typeof existingDoc.getDocumentDataModel === 'function') {`,
    `    const model = existingDoc.getDocumentDataModel();`,
    `    if (typeof model.reset === 'function') {`,
    `      model.reset(nextSnapshot);`,
    `    } else if (typeof model.getSnapshot === 'function') {`,
    `      const liveSnap = model.getSnapshot();`,
    `      Object.assign(liveSnap, nextSnapshot);`,
    `    }`,
    `  }`,
    `} else if (typeof univerAPI.createDocument === 'function') {`,
    `  univerAPI.createDocument(nextSnapshot);`,
    `}`,
    `return { targetUnitId, formatVersion: 1 };`,
  ].join('\n');
}

async function compileBlocksToDocResult(
  blocks: readonly ParsedBlockNode[],
  plannedIdentities: readonly PlannedBlockIdentity[],
  options: CompileDocMarkdownOptions,
  preSeededDiagnostics?: readonly DocMarkdownDiagnostic[]
): Promise<CompileDocMarkdownResult> {
  if (!options || typeof options.targetUnitId !== 'string' || !options.targetUnitId.trim()) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_TARGET_UNIT_ID',
        message: 'CompileDocMarkdownOptions.targetUnitId must be a non-empty string.',
      },
    ]);
  }

  const unitId = options.targetUnitId.trim();
  const diagnostics: DocMarkdownDiagnostic[] = [...(preSeededDiagnostics ?? [])];
  const sourceMapEntries: DocMarkdownSourceMapEntry[] = [];

  const usedIds = new Set<string>();
  for (const plan of plannedIdentities) {
    usedIds.add(plan.id);
    plan.paragraphIds.forEach((p) => usedIds.add(p));
    plan.objectIds.forEach((o) => usedIds.add(o));
    plan.childItemIdentities?.forEach((c) => {
      usedIds.add(c.id);
      c.paragraphIds.forEach((p) => usedIds.add(p));
      c.objectIds.forEach((o) => usedIds.add(o));
    });
  }
  const allocFreshId = createUniqueIdGenerator(usedIds);

  let resolvedTitle = options.title ?? '';
  let firstH1Captured = false;

  let dataStream = '';
  const paragraphs: IParagraph[] = [];
  const sectionBreaks: NonNullable<IDocumentBody['sectionBreaks']> = [];
  const textRuns: ITextRun[] = [];
  const customRanges: ICustomRange[] = [];
  const customBlocks: NonNullable<IDocumentBody['customBlocks']> = [];
  const tables: NonNullable<IDocumentBody['tables']> = [];
  const tableSource: Record<string, ITable> = {};
  const drawings: Record<string, Record<string, unknown>> = {};
  const drawingsOrder: string[] = [];

  const codeBlocksMeta: IDocEmbeddedCodeBlockEntry[] = [];
  const calloutsMeta: IDocCalloutBlock[] = [];
  const quotesMeta: IDocQuoteBlock[] = [];
  const latexMeta: Record<string, IDocLatexFormulaSpec> = {};
  const chartsMeta: Record<string, IDocEmbeddedChart & { id: string }> = {};
  const shapesMeta: Record<string, IDocEmbeddedShape & { id: string }> = {};
  const listDefinitions: Record<
    string,
    { glyphType: DocListGlyphType; levels?: Record<number, DocListGlyphType> }
  > = {};
  const listParagraphChecks: Record<string, boolean> = {};
  const mdTableAligns: Record<string, DocMarkdownAlign[]> = {};

  const registerDrawing = (drawingId: string, drw: Record<string, unknown>) => {
    drawings[drawingId] = drw;
    if (!drawingsOrder.includes(drawingId)) {
      drawingsOrder.push(drawingId);
    }
  };

  const finishParagraphWithId = (
    preferredId: string | undefined,
    paragraphStyle?: Record<string, unknown>,
    bullet?: IParagraph['bullet']
  ): string => {
    const pIdx = dataStream.length;
    dataStream += DataStreamTreeTokenType.PARAGRAPH;
    const pId = preferredId || allocFreshId('p');
    paragraphs.push({
      startIndex: pIdx,
      paragraphId: pId,
      ...(paragraphStyle ? { paragraphStyle: paragraphStyle as any } : {}),
      ...(bullet ? { bullet } : {}),
    });
    return pId;
  };

  const emitInlineAsync = async (
    rawLine: string,
    baseStyle: ITextStyle | undefined,
    blockPos: DocMarkdownSourcePosition,
    preferredObjectIds: string[],
    emittedObjectIds: string[]
  ): Promise<void> => {
    let i = 0;
    const n = rawLine.length;

    const takeObjId = (prefix: string): string => {
      const reused = preferredObjectIds.shift();
      return reused || allocFreshId(prefix);
    };

    const pushStyledText = (txt: string, extraStyle?: ITextStyle) => {
      if (!txt) return;
      const st = dataStream.length;
      dataStream += txt;
      const ed = dataStream.length;
      const merged: ITextStyle = {
        ...(baseStyle ?? {}),
        ...(extraStyle ?? {}),
      };
      if (Object.keys(merged).length > 0 && ed > st) {
        textRuns.push({ st, ed, ts: merged });
      }
    };

    while (i < n) {
      if (
        rawLine[i] === '\\' &&
        i + 1 < n &&
        /[\\`*_{}[\]()#+\-.!|$~]/.test(rawLine[i + 1]!)
      ) {
        pushStyledText(rawLine[i + 1]!);
        i += 2;
        continue;
      }

      // Inline image `![alt](ref)`
      if (rawLine[i] === '!' && rawLine[i + 1] === '[') {
        const imgMatch = rawLine.slice(i).match(/^!\[([^\]]*)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)/);
        if (imgMatch) {
          const alt = imgMatch[1] ?? '';
          const ref = imgMatch[2] ?? '';
          const imgTitle = imgMatch[3] ?? alt;
          const imgId = takeObjId('img');
          emittedObjectIds.push(imgId);

          const resolved = await resolveAssetToDataUri(ref, 'image', blockPos, options, diagnostics);
          const width = resolved.width ?? 220;
          const height = resolved.height ?? 120;
          const dataUri = resolved.dataUri ?? buildPlaceholderImageDataUri(alt, ref);

          const st = dataStream.length;
          dataStream += DataStreamTreeTokenType.CUSTOM_BLOCK;
          customBlocks.push({ startIndex: st, blockId: imgId, blockType: 0 });
          registerDrawing(imgId, {
            unitId,
            subUnitId: unitId,
            drawingId: imgId,
            drawingType: 0,
            layoutType: 0,
            behindDoc: 0,
            wrapText: 0,
            distT: 0,
            distB: 0,
            distL: 0,
            distR: 0,
            imageSourceType: resolved.isExternalReference ? 'URL' : 'BASE64',
            title: imgTitle,
            description: ref,
            markdownImageUrl: ref,
            markdownImageAlt: alt,
            markdownMimeType: resolved.mimeType,
            markdownIsExternalRef: resolved.isExternalReference,
            source: resolved.isExternalReference && !resolved.dataUri ? dataUri : dataUri,
            rawExternalSource: resolved.isExternalReference ? ref : undefined,
            transform: { width, height, left: 0, top: 0, angle: 0 },
            docTransform: {
              size: { width, height },
              positionH: { relativeFrom: 0, posOffset: 0 },
              positionV: { relativeFrom: 0, posOffset: 0 },
              angle: 0,
            },
          });
          i += imgMatch[0].length;
          continue;
        }
      }

      // Link `[label](url)`
      if (rawLine[i] === '[') {
        const linkMatch = rawLine.slice(i).match(/^\[([^\]]+)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)/);
        if (linkMatch) {
          const label = linkMatch[1]!;
          const rawUrl = linkMatch[2]!;
          const tooltip = linkMatch[3];
          const isUnsafe = /^(?:javascript|vbscript|jscript|file):/i.test(
            rawUrl.replace(/[\u0000-\u0020]+/g, '')
          );
          if (isUnsafe) {
            diagnostics.push({
              severity: 'warning',
              code: 'UNSAFE_LINK_SCHEME',
              message: `Sanitized unsafe link scheme in "${rawUrl}".`,
              source: blockPos,
            });
          }
          const url = isUnsafe ? 'about:blank' : rawUrl;
          const st = dataStream.length;
          await emitInlineAsync(
            label,
            { ...(baseStyle ?? {}), cl: { rgb: '#2563eb' }, ul: { s: 1 } },
            blockPos,
            preferredObjectIds,
            emittedObjectIds
          );
          const ed = dataStream.length;
          if (ed > st) {
            const linkId = allocFreshId('lnk');
            customRanges.push({
              rangeId: linkId,
              rangeType: CustomRangeType.HYPERLINK,
              startIndex: st,
              endIndex: ed - 1,
              properties: {
                url,
                ...(tooltip ? { tooltip } : {}),
              },
            });
          }
          i += linkMatch[0].length;
          continue;
        }
      }

      // Superscript / subscript `<sup>...</sup>` / `<sub>...</sub>`
      if (rawLine[i] === '<') {
        const supSubMatch = rawLine.slice(i).match(/^<(sup|sub)\b[^>]*>([\s\S]*?)<\/\1>/i);
        if (supSubMatch) {
          const isSup = supSubMatch[1]!.toLowerCase() === 'sup';
          await emitInlineAsync(
            supSubMatch[2]!,
            { ...(baseStyle ?? {}), va: isSup ? 3 : 2 },
            blockPos,
            preferredObjectIds,
            emittedObjectIds
          );
          i += supSubMatch[0].length;
          continue;
        }
      }

      // Inline code `` `...` ``
      if (rawLine[i] === '`') {
        const endTick = rawLine.indexOf('`', i + 1);
        if (endTick > i) {
          const codeTxt = rawLine.slice(i + 1, endTick);
          pushStyledText(codeTxt, {
            ff: 'Consolas',
            fs: 10,
            cl: { rgb: '#0F172A' },
            bg: { rgb: '#F1F5F9' },
          });
          i = endTick + 1;
          continue;
        }
      }

      // Inline math `$...$` or `$$...$$`
      if (rawLine[i] === '$') {
        const isDouble = rawLine[i + 1] === '$';
        const delim = isDouble ? '$$' : '$';
        const searchFrom = i + delim.length;
        const closeIdx = rawLine.indexOf(delim, searchFrom);
        if (closeIdx > searchFrom) {
          const latex = rawLine.slice(searchFrom, closeIdx).trim();
          if (latex) {
            const ltxId = takeObjId('ltx');
            emittedObjectIds.push(ltxId);
            const rendered = layoutLatexFormulaWidget(latex, { displayMode: isDouble });
            const st = dataStream.length;
            dataStream += DataStreamTreeTokenType.CUSTOM_BLOCK;
            customBlocks.push({ startIndex: st, blockId: ltxId, blockType: 0 });
            const spec: IDocLatexFormulaSpec = {
              id: ltxId,
              latex,
              displayMode: isDouble,
              widthPt: rendered.widthPt,
              heightPt: rendered.heightPt,
            };
            latexMeta[ltxId] = spec;
            registerDrawing(ltxId, {
              unitId,
              subUnitId: unitId,
              drawingId: ltxId,
              drawingType: 0,
              layoutType: 0,
              behindDoc: 0,
              wrapText: 0,
              distT: 0,
              distB: 0,
              distL: 0,
              distR: 0,
              imageSourceType: 'BASE64',
              title: '',
              description: latex,
              source: rendered.dataUri,
              transform: {
                width: rendered.widthPt,
                height: rendered.heightPt,
                left: 0,
                top: 0,
                angle: 0,
              },
              docTransform: {
                size: { width: rendered.widthPt, height: rendered.heightPt },
                positionH: { relativeFrom: 0, posOffset: 0 },
                positionV: { relativeFrom: 0, posOffset: 0 },
                angle: 0,
              },
            });
            customRanges.push({
              rangeId: `drw_meta_${ltxId}`,
              rangeType: CustomRangeType.CUSTOM,
              startIndex: st,
              endIndex: st,
              wholeEntity: true,
              properties: {
                yudaoBlockKind: 'latexFormula',
                blockId: ltxId,
                spec: Tools.deepClone(spec),
              },
            });
            i = closeIdx + delim.length;
            continue;
          }
        }
      }

      // Bold+Italic `***...***`
      if (rawLine.startsWith('***', i)) {
        const close = rawLine.indexOf('***', i + 3);
        if (close > i + 3) {
          await emitInlineAsync(
            rawLine.slice(i + 3, close),
            { ...(baseStyle ?? {}), bl: 1, it: 1 },
            blockPos,
            preferredObjectIds,
            emittedObjectIds
          );
          i = close + 3;
          continue;
        }
      }

      // Bold `**...**` or `__...__`
      if (rawLine.startsWith('**', i) || rawLine.startsWith('__', i)) {
        const marker = rawLine.slice(i, i + 2);
        const close = rawLine.indexOf(marker, i + 2);
        if (close > i + 2) {
          await emitInlineAsync(
            rawLine.slice(i + 2, close),
            { ...(baseStyle ?? {}), bl: 1 },
            blockPos,
            preferredObjectIds,
            emittedObjectIds
          );
          i = close + 2;
          continue;
        }
      }

      // Strikethrough `~~...~~`
      if (rawLine.startsWith('~~', i)) {
        const close = rawLine.indexOf('~~', i + 2);
        if (close > i + 2) {
          await emitInlineAsync(
            rawLine.slice(i + 2, close),
            { ...(baseStyle ?? {}), st: { s: 1 } },
            blockPos,
            preferredObjectIds,
            emittedObjectIds
          );
          i = close + 2;
          continue;
        }
      }

      // Italic `*...*` or `_..._`
      if (rawLine[i] === '*' || rawLine[i] === '_') {
        const marker = rawLine[i]!;
        const close = rawLine.indexOf(marker, i + 1);
        if (close > i + 1 && rawLine[i + 1] !== ' ') {
          await emitInlineAsync(
            rawLine.slice(i + 1, close),
            { ...(baseStyle ?? {}), it: 1 },
            blockPos,
            preferredObjectIds,
            emittedObjectIds
          );
          i = close + 1;
          continue;
        }
      }

      const startPlain = i;
      i++;
      while (i < n && !/[\\![`*$~_<]/.test(rawLine[i]!)) {
        i++;
      }
      pushStyledText(rawLine.slice(startPlain, i));
    }
  };

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const blk = blocks[bIdx]!;
    const plan = plannedIdentities[bIdx]!;
    const reusableParas = [...plan.paragraphIds];
    const reusableObjs = [...plan.objectIds];

    if (blk.kind === 'heading') {
      if (blk.level === 1 && !firstH1Captured && !options.title) {
        resolvedTitle = blk.inlineText.replace(/[*_`~]/g, '').trim();
        firstH1Captured = true;
      }
      const fs =
        blk.level === 1
          ? 20
          : blk.level === 2
            ? 17
            : blk.level === 3
              ? 14.5
              : blk.level === 4
                ? 13
                : 11.5;
      const objIds: string[] = [];
      await emitInlineAsync(
        blk.inlineText,
        { bl: 1, fs, cl: { rgb: '#1B1C1F' } },
        blk.source,
        reusableObjs,
        objIds
      );
      const pId = finishParagraphWithId(reusableParas.shift(), {
        namedStyleType: blk.level,
        spaceAbove: { v: blk.level <= 2 ? 8 : 5 },
        spaceBelow: { v: 4 },
      });
      sourceMapEntries.push({
        id: plan.id,
        kind: 'heading',
        source: blk.source,
        paragraphIds: Object.freeze([pId]),
        objectIds: Object.freeze(objIds),
      });
      continue;
    }

    if (blk.kind === 'paragraph') {
      const objIds: string[] = [];
      await emitInlineAsync(blk.inlineText, undefined, blk.source, reusableObjs, objIds);
      const pId = finishParagraphWithId(reusableParas.shift());
      sourceMapEntries.push({
        id: plan.id,
        kind: 'paragraph',
        source: blk.source,
        paragraphIds: Object.freeze([pId]),
        objectIds: Object.freeze(objIds),
      });
      continue;
    }

    if (blk.kind === 'image') {
      const imgId = reusableObjs.shift() || allocFreshId('img');
      const resolved = await resolveAssetToDataUri(blk.ref, 'image', blk.source, options, diagnostics);
      const width = resolved.width ?? 240;
      const height = resolved.height ?? 135;
      const dataUri = resolved.dataUri ?? buildPlaceholderImageDataUri(blk.alt, blk.ref);

      const st = dataStream.length;
      dataStream += DataStreamTreeTokenType.CUSTOM_BLOCK;
      customBlocks.push({ startIndex: st, blockId: imgId, blockType: 0 });
      registerDrawing(imgId, {
        unitId,
        subUnitId: unitId,
        drawingId: imgId,
        drawingType: 0,
        layoutType: 0,
        behindDoc: 0,
        wrapText: 0,
        distT: 0,
        distB: 0,
        distL: 0,
        distR: 0,
        imageSourceType: resolved.isExternalReference ? 'URL' : 'BASE64',
        title: blk.title ?? blk.alt,
        description: blk.ref,
        markdownImageUrl: blk.ref,
        markdownImageAlt: blk.alt,
        markdownMimeType: resolved.mimeType,
        markdownIsExternalRef: resolved.isExternalReference,
        source: dataUri,
        rawExternalSource: resolved.isExternalReference ? blk.ref : undefined,
        transform: { width, height, left: 0, top: 0, angle: 0 },
        docTransform: {
          size: { width, height },
          positionH: { relativeFrom: 0, posOffset: 0 },
          positionV: { relativeFrom: 0, posOffset: 0 },
          angle: 0,
        },
      });
      const pId = finishParagraphWithId(reusableParas.shift());
      sourceMapEntries.push({
        id: plan.id,
        kind: 'image',
        source: blk.source,
        paragraphIds: Object.freeze([pId]),
        objectIds: Object.freeze([imgId]),
      });
      continue;
    }

    if (blk.kind === 'chart') {
      const chartId = reusableObjs.shift() || allocFreshId('chart');
      let specJson = blk.rawSpec;
      if (blk.ref) {
        const resolved = await resolveAssetToDataUri(blk.ref, 'chart', blk.source, options, diagnostics);
        if (resolved.textData && resolved.textData.trimStart().startsWith('{')) {
          specJson = resolved.textData;
        }
      }
      let parsedChart: Partial<IDocEmbeddedChart> & { ref?: string } = {};
      if (specJson) {
        try {
          parsedChart = JSON.parse(specJson);
        } catch {
          diagnostics.push({
            severity: 'warning',
            code: 'INVALID_CHART_DIRECTIVE_JSON',
            message: 'Chart directive body is not valid JSON; using default chart specification.',
            source: blk.source,
          });
        }
      }
      if (parsedChart.ref && !blk.ref) {
        const resolved = await resolveAssetToDataUri(
          parsedChart.ref,
          'chart',
          blk.source,
          options,
          diagnostics
        );
        if (resolved.textData && resolved.textData.trimStart().startsWith('{')) {
          try {
            parsedChart = { ...parsedChart, ...JSON.parse(resolved.textData) };
          } catch {
            // keep outer spec
          }
        }
      }

      const rawType = String(parsedChart.chartType || 'column').toLowerCase() as DocEmbeddedChartType;
      const chartType: DocEmbeddedChartType = (
        DOC_SUPPORTED_CHART_TYPES as readonly string[]
      ).includes(rawType)
        ? rawType
        : 'column';

      const resolvedCategories = parsedChart.labels ?? parsedChart.categories ?? ['Q1', 'Q2', 'Q3', 'Q4'];
      const chartSpec: IDocEmbeddedChart & { id: string } = {
        id: chartId,
        chartType,
        title: parsedChart.title || blk.alt || 'Chart',
        categories: resolvedCategories,
        labels: resolvedCategories,
        series:
          Array.isArray(parsedChart.series) && parsedChart.series.length > 0
            ? parsedChart.series
            : [{ name: 'Series 1', values: [12, 19, 15, 24] }],
        width: Number(parsedChart.width) > 0 ? Number(parsedChart.width) : 420,
        height: Number(parsedChart.height) > 0 ? Number(parsedChart.height) : 240,
        showLegend: parsedChart.showLegend ?? true,
      };
      chartsMeta[chartId] = chartSpec;
      const rendered = renderDocChartToSvgDataUri(chartSpec);
      const st = dataStream.length;
      dataStream += DataStreamTreeTokenType.CUSTOM_BLOCK;
      customBlocks.push({ startIndex: st, blockId: chartId, blockType: 0 });
      registerDrawing(chartId, {
        unitId,
        subUnitId: unitId,
        drawingId: chartId,
        drawingType: 0,
        layoutType: 0,
        behindDoc: 0,
        wrapText: 0,
        distT: 0,
        distB: 0,
        distL: 0,
        distR: 0,
        imageSourceType: 'BASE64',
        title: chartSpec.title ?? '',
        description: JSON.stringify(chartSpec),
        source: rendered.dataUri,
        transform: {
          width: rendered.widthPt,
          height: rendered.heightPt,
          left: 0,
          top: 0,
          angle: 0,
        },
        docTransform: {
          size: { width: rendered.widthPt, height: rendered.heightPt },
          positionH: { relativeFrom: 0, posOffset: 0 },
          positionV: { relativeFrom: 0, posOffset: 0 },
          angle: 0,
        },
      });
      customRanges.push({
        rangeId: `drw_meta_${chartId}`,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: st,
        endIndex: st,
        wholeEntity: true,
        properties: {
          yudaoBlockKind: 'docChart',
          blockId: chartId,
          spec: Tools.deepClone(chartSpec),
        },
      });
      const pId = finishParagraphWithId(reusableParas.shift());
      sourceMapEntries.push({
        id: plan.id,
        kind: 'chart',
        source: blk.source,
        paragraphIds: Object.freeze([pId]),
        objectIds: Object.freeze([chartId]),
      });
      continue;
    }

    if (blk.kind === 'shape') {
      const shapeId = reusableObjs.shift() || allocFreshId('shape');
      let specJson = blk.rawSpec;
      if (blk.ref) {
        const resolved = await resolveAssetToDataUri(blk.ref, 'shape', blk.source, options, diagnostics);
        if (resolved.textData && resolved.textData.trimStart().startsWith('{')) {
          specJson = resolved.textData;
        }
      }
      let parsedShape: Partial<IDocEmbeddedShape> & { ref?: string; type?: string } = {};
      if (specJson) {
        try {
          parsedShape = JSON.parse(specJson);
        } catch {
          diagnostics.push({
            severity: 'warning',
            code: 'INVALID_SHAPE_DIRECTIVE_JSON',
            message: 'Shape directive body is not valid JSON; using default shape specification.',
            source: blk.source,
          });
        }
      }
      const rawKind = String(
        parsedShape.shape || parsedShape.shapeType || parsedShape.type || 'roundRect'
      );
      const kindLower = rawKind.toLowerCase();
      const mappedKind: DocEmbeddedShapeKind = kindLower.includes('ellipse')
        ? 'ellipse'
        : kindLower.includes('diamond')
          ? 'diamond'
          : kindLower.includes('arrow')
            ? 'arrowRight'
            : kindLower.includes('callout')
              ? 'calloutBox'
              : kindLower.includes('line')
                ? 'line'
                : kindLower === 'rect'
                  ? 'rect'
                  : 'roundRect';

      const shapeSpec: IDocEmbeddedShape & { id: string } = {
        id: shapeId,
        shape: mappedKind,
        presetShapeType: rawKind,
        text: parsedShape.text ?? blk.alt ?? '',
        fillColor: parsedShape.fillColor ?? '#EEF2FF',
        strokeColor: parsedShape.strokeColor ?? '#4F46E5',
        strokeWidth: Number(parsedShape.strokeWidth) > 0 ? Number(parsedShape.strokeWidth) : 1.5,
        textColor: parsedShape.textColor ?? '#1E1B4B',
        width: Number(parsedShape.width) > 0 ? Number(parsedShape.width) : 180,
        height: Number(parsedShape.height) > 0 ? Number(parsedShape.height) : 72,
      };
      shapesMeta[shapeId] = shapeSpec;
      const rendered = renderDocShapeToSvgDataUri(shapeSpec);
      const st = dataStream.length;
      dataStream += DataStreamTreeTokenType.CUSTOM_BLOCK;
      customBlocks.push({ startIndex: st, blockId: shapeId, blockType: 0 });
      registerDrawing(shapeId, {
        unitId,
        subUnitId: unitId,
        drawingId: shapeId,
        drawingType: 0,
        layoutType: 0,
        behindDoc: 0,
        wrapText: 0,
        distT: 0,
        distB: 0,
        distL: 0,
        distR: 0,
        imageSourceType: 'BASE64',
        title: shapeSpec.text ?? '',
        description: JSON.stringify(shapeSpec),
        source: rendered.dataUri,
        transform: {
          width: rendered.widthPt,
          height: rendered.heightPt,
          left: 0,
          top: 0,
          angle: 0,
        },
        docTransform: {
          size: { width: rendered.widthPt, height: rendered.heightPt },
          positionH: { relativeFrom: 0, posOffset: 0 },
          positionV: { relativeFrom: 0, posOffset: 0 },
          angle: 0,
        },
      });
      customRanges.push({
        rangeId: `drw_meta_${shapeId}`,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: st,
        endIndex: st,
        wholeEntity: true,
        properties: {
          yudaoBlockKind: 'docShape',
          blockId: shapeId,
          spec: Tools.deepClone(shapeSpec),
        },
      });
      const pId = finishParagraphWithId(reusableParas.shift());
      sourceMapEntries.push({
        id: plan.id,
        kind: 'shape',
        source: blk.source,
        paragraphIds: Object.freeze([pId]),
        objectIds: Object.freeze([shapeId]),
      });
      continue;
    }

    if (blk.kind === 'math') {
      const ltxId = reusableObjs.shift() || allocFreshId('ltx');
      const rendered = layoutLatexFormulaWidget(blk.latex || '0', { displayMode: true });
      const st = dataStream.length;
      dataStream += DataStreamTreeTokenType.CUSTOM_BLOCK;
      customBlocks.push({ startIndex: st, blockId: ltxId, blockType: 0 });
      const spec: IDocLatexFormulaSpec = {
        id: ltxId,
        latex: blk.latex,
        displayMode: true,
        widthPt: rendered.widthPt,
        heightPt: rendered.heightPt,
      };
      latexMeta[ltxId] = spec;
      registerDrawing(ltxId, {
        unitId,
        subUnitId: unitId,
        drawingId: ltxId,
        drawingType: 0,
        layoutType: 0,
        behindDoc: 0,
        wrapText: 0,
        distT: 0,
        distB: 0,
        distL: 0,
        distR: 0,
        imageSourceType: 'BASE64',
        title: '',
        description: blk.latex,
        source: rendered.dataUri,
        transform: {
          width: rendered.widthPt,
          height: rendered.heightPt,
          left: 0,
          top: 0,
          angle: 0,
        },
        docTransform: {
          size: { width: rendered.widthPt, height: rendered.heightPt },
          positionH: { relativeFrom: 0, posOffset: 0 },
          positionV: { relativeFrom: 0, posOffset: 0 },
          angle: 0,
        },
      });
      customRanges.push({
        rangeId: `drw_meta_${ltxId}`,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: st,
        endIndex: st,
        wholeEntity: true,
        properties: {
          yudaoBlockKind: 'latexFormula',
          blockId: ltxId,
          spec: Tools.deepClone(spec),
        },
      });
      const pId = finishParagraphWithId(reusableParas.shift(), { horizontalAlign: 2 });
      sourceMapEntries.push({
        id: plan.id,
        kind: 'math',
        source: blk.source,
        paragraphIds: Object.freeze([pId]),
        objectIds: Object.freeze([ltxId]),
      });
      continue;
    }

    if (blk.kind === 'code') {
      if (blk.unclosed) {
        diagnostics.push({
          severity: 'warning',
          code: 'UNCLOSED_CODE_FENCE',
          message: 'Fenced code block reached end of file without a closing fence.',
          source: blk.source,
        });
      }
      const codeId = reusableObjs.shift() || allocFreshId('code');
      const blockStart = dataStream.length;
      const rawLines = blk.code.length > 0 ? blk.code.split('\n') : [''];
      const codeParaIds: string[] = [];

      rawLines.forEach((cLine, idx) => {
        const lStart = dataStream.length;
        dataStream += cLine;
        const lEnd = dataStream.length;
        if (lEnd > lStart) {
          let tokPos = lStart;
          for (const tok of tokenizeCodeLineForHighlight(cLine)) {
            const tokEnd = tokPos + tok.text.length;
            if (tokEnd > tokPos) {
              textRuns.push({
                st: tokPos,
                ed: tokEnd,
                ts: {
                  ff: 'Consolas',
                  fs: 9.5,
                  bl: tok.bold ? 1 : 0,
                  it: tok.italic ? 1 : 0,
                  cl: { rgb: tok.color },
                  bg: { rgb: '#F9FAFB' },
                },
              });
            }
            tokPos = tokEnd;
          }
        }
        const pId = finishParagraphWithId(reusableParas.shift(), {
          spaceAbove: { v: idx === 0 ? 4 : 0 },
          spaceBelow: { v: idx === rawLines.length - 1 ? 4 : 0 },
        });
        codeParaIds.push(pId);
      });

      const blockEnd = Math.max(blockStart, dataStream.length - 1);
      codeBlocksMeta.push({
        id: codeId,
        language: blk.language,
        code: blk.code,
        startIndex: blockStart,
        endIndex: blockEnd,
      });
      customRanges.push({
        rangeId: codeId,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: blockStart,
        endIndex: blockEnd,
        properties: {
          yudaoBlockKind: 'codeBlock',
          language: blk.language,
          code: blk.code,
        },
      });
      sourceMapEntries.push({
        id: plan.id,
        kind: 'code',
        source: blk.source,
        paragraphIds: Object.freeze(codeParaIds),
        objectIds: Object.freeze([codeId]),
      });
      continue;
    }

    if (blk.kind === 'thematic-break') {
      dataStream += '\u200B';
      const pId = finishParagraphWithId(reusableParas.shift(), {
        yudaoDividerStyle: 'single',
        yudaoBorderShading: { bottomBorder: '#E3E5EA' },
      });
      sourceMapEntries.push({
        id: plan.id,
        kind: 'thematic-break',
        source: blk.source,
        paragraphIds: Object.freeze([pId]),
        objectIds: Object.freeze([]),
      });
      continue;
    }

    if (blk.kind === 'callout') {
      const calloutId = reusableObjs.shift() || allocFreshId('callout');
      const cfg = GFM_CALLOUT_PRESETS[blk.gfmType] ?? GFM_CALLOUT_PRESETS.NOTE!;
      const displayText = blk.bodyText
        ? blk.title.toUpperCase() !== blk.gfmType
          ? `${blk.title}: ${blk.bodyText}`
          : blk.bodyText
        : blk.title;
      const cStart = dataStream.length;
      const inlineObjs: string[] = [];
      await emitInlineAsync(
        displayText,
        { cl: { rgb: cfg.text }, fs: 10.5 },
        blk.source,
        reusableObjs,
        inlineObjs
      );
      const cEnd = Math.max(cStart, dataStream.length - 1);
      const entry: IDocCalloutBlock & { gfmType?: string } = {
        id: calloutId,
        preset: cfg.preset,
        title: blk.title,
        text: blk.bodyText || blk.title,
        backgroundColor: cfg.bg,
        borderColor: cfg.border,
        textColor: cfg.text,
        startIndex: cStart,
        endIndex: cEnd,
        gfmType: blk.gfmType,
      };
      customRanges.push({
        rangeId: calloutId,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: cStart,
        endIndex: cEnd,
        properties: {
          yudaoBlockKind: 'callout',
          gfmType: blk.gfmType,
          callout: Tools.deepClone(entry),
        },
      });
      calloutsMeta.push(entry);
      const pId = finishParagraphWithId(reusableParas.shift(), {
        indentStart: { v: 12 },
        yudaoBorderShading: {
          leftBorder: cfg.border,
          shadingFill: cfg.bg,
          paddingPt: 6,
        },
      });
      sourceMapEntries.push({
        id: plan.id,
        kind: 'callout',
        source: blk.source,
        paragraphIds: Object.freeze([pId]),
        objectIds: Object.freeze([calloutId, ...inlineObjs]),
      });
      continue;
    }

    if (blk.kind === 'blockquote') {
      const quoteId = reusableObjs.shift() || allocFreshId('quote');
      const qStart = dataStream.length;
      const inlineObjs: string[] = [];
      await emitInlineAsync(
        blk.inlineText,
        { it: 1, cl: { rgb: '#4E5565' } },
        blk.source,
        reusableObjs,
        inlineObjs
      );
      const qEnd = Math.max(qStart, dataStream.length - 1);
      const qEntry: IDocQuoteBlock = {
        id: quoteId,
        text: blk.inlineText,
        lineColor: '#2C53F1',
        textColor: '#4E5565',
        startIndex: qStart,
        endIndex: qEnd,
      };
      customRanges.push({
        rangeId: quoteId,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: qStart,
        endIndex: qEnd,
        properties: {
          yudaoBlockKind: 'quote',
          quote: Tools.deepClone(qEntry),
        },
      });
      quotesMeta.push(qEntry);
      const pId = finishParagraphWithId(reusableParas.shift(), { indentStart: { v: 18 } });
      sourceMapEntries.push({
        id: plan.id,
        kind: 'blockquote',
        source: blk.source,
        paragraphIds: Object.freeze([pId]),
        objectIds: Object.freeze([quoteId, ...inlineObjs]),
      });
      continue;
    }

    if (blk.kind === 'table') {
      const tableId = reusableObjs.shift() || allocFreshId('tbl');
      const colCount = Math.max(
        1,
        blk.headerCells.length,
        blk.aligns.length,
        ...blk.bodyRows.map((r) => r.length)
      );
      const allRows = [blk.headerCells, ...blk.bodyRows];
      mdTableAligns[tableId] = Array.from({ length: colCount }, (_, c) => blk.aligns[c] ?? 'none');

      const tblStart = dataStream.length;
      dataStream += DataStreamTreeTokenType.TABLE_START;
      const tableRows: ITableRow[] = [];
      const colW = Math.floor(460 / colCount);
      const cellBorder = {
        color: { rgb: '#CBD5E1' },
        width: { v: 1, u: NumberUnitType.POINT },
      };
      const cellParaIds: string[] = [];
      const inlineObjs: string[] = [];

      for (let rIdx = 0; rIdx < allRows.length; rIdx++) {
        const rowCells = allRows[rIdx]!;
        dataStream += DataStreamTreeTokenType.TABLE_ROW_START;
        const cellDefs: ITableCell[] = [];
        for (let cIdx = 0; cIdx < colCount; cIdx++) {
          const cellRaw = rowCells[cIdx] ?? '';
          const colAlign = blk.aligns[cIdx] ?? 'none';
          const hAlign = colAlign === 'center' ? 2 : colAlign === 'right' ? 3 : 1;
          dataStream += DataStreamTreeTokenType.TABLE_CELL_START;
          await emitInlineAsync(
            cellRaw,
            rIdx === 0 ? { bl: 1, cl: { rgb: '#1B1C1F' } } : undefined,
            blk.source,
            reusableObjs,
            inlineObjs
          );
          const cellPId = finishParagraphWithId(reusableParas.shift(), {
            horizontalAlign: hAlign,
          });
          cellParaIds.push(cellPId);
          const sPos = dataStream.length;
          dataStream += DataStreamTreeTokenType.SECTION_BREAK;
          sectionBreaks.push({
            startIndex: sPos,
            sectionId: allocFreshId('s_tc'),
          });
          dataStream += DataStreamTreeTokenType.TABLE_CELL_END;
          cellDefs.push({
            margin: {
              start: { v: 8, u: NumberUnitType.POINT },
              end: { v: 8, u: NumberUnitType.POINT },
              top: { v: 4, u: NumberUnitType.POINT },
              bottom: { v: 4, u: NumberUnitType.POINT },
            },
            rowSpan: 1,
            columnSpan: 1,
            ...(rIdx === 0 ? { backgroundColor: { rgb: '#F9FAFB' } } : {}),
            borderTop: cellBorder,
            borderBottom: cellBorder,
            borderLeft: cellBorder,
            borderRight: cellBorder,
          });
        }
        dataStream += DataStreamTreeTokenType.TABLE_ROW_END;
        tableRows.push({
          tableCells: cellDefs,
          trHeight: {
            val: { v: 24, u: NumberUnitType.POINT },
            hRule: TableRowHeightRule.AT_LEAST,
          },
          isFirstRow: rIdx === 0 ? 1 : 0,
          repeatHeaderRow: rIdx === 0 ? 1 : 0,
        });
      }

      dataStream += DataStreamTreeTokenType.TABLE_END;
      tables.push({
        tableId,
        startIndex: tblStart,
        endIndex: dataStream.length,
      });
      tableSource[tableId] = {
        tableId,
        tableRows,
        tableColumns: Array.from({ length: colCount }, () => ({
          size: { width: { v: colW, u: NumberUnitType.POINT }, type: 0 as any },
        })),
        align: TableAlignmentType.START,
        indent: { v: 0, u: NumberUnitType.POINT },
        textWrap: TableTextWrapType.NONE,
        position: {
          positionH: { relativeFrom: 0 as any, posOffset: 0 },
          positionV: { relativeFrom: 0 as any, posOffset: 0 },
        },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: { width: { v: colW * colCount, u: NumberUnitType.POINT }, type: 0 as any },
      };

      sourceMapEntries.push({
        id: plan.id,
        kind: 'table',
        source: blk.source,
        paragraphIds: Object.freeze(cellParaIds),
        objectIds: Object.freeze([tableId, ...inlineObjs]),
      });
      continue;
    }

    if (blk.kind === 'list') {
      const rootGlyph = blk.items[0]?.glyphType ?? 'bullet';
      const listId = reusableObjs.shift() || allocFreshId(`list_${rootGlyph}`);
      const allListParaIds: string[] = [];
      const allListObjIds: string[] = [listId];
      const childEntries: DocMarkdownSourceMapEntry[] = [];

      for (let iIdx = 0; iIdx < blk.items.length; iIdx++) {
        const item = blk.items[iIdx]!;
        const childPlan = plan.childItemIdentities?.[iIdx] ?? {
          id: allocFreshId('item'),
          paragraphIds: [],
          objectIds: [],
        };
        const itemObjs: string[] = [];
        await emitInlineAsync(
          item.inlineText,
          undefined,
          item.source,
          [...childPlan.objectIds],
          itemObjs
        );
        const pId = finishParagraphWithId(
          childPlan.paragraphIds[0],
          { indentStart: { v: (item.nestingLevel + 1) * 18 } },
          {
            listId,
            listType: item.glyphType,
            nestingLevel: item.nestingLevel,
            textStyle: {},
          }
        );
        listDefinitions[listId] = {
          glyphType: listDefinitions[listId]?.glyphType ?? item.glyphType,
          levels: {
            ...(listDefinitions[listId]?.levels ?? {}),
            [item.nestingLevel]: item.glyphType,
          },
        };
        if (item.checked !== undefined) {
          listParagraphChecks[pId] = item.checked;
        }
        allListParaIds.push(pId);
        allListObjIds.push(...itemObjs);
        childEntries.push({
          id: childPlan.id,
          kind: 'list-item',
          source: item.source,
          parentId: plan.id,
          paragraphIds: Object.freeze([pId]),
          objectIds: Object.freeze(itemObjs),
        });
      }

      sourceMapEntries.push({
        id: plan.id,
        kind: 'list',
        source: blk.source,
        paragraphIds: Object.freeze(allListParaIds),
        objectIds: Object.freeze(allListObjIds),
      });
      sourceMapEntries.push(...childEntries);
      continue;
    }
  }

  // Ensure at least one top-level paragraph before trailing section break (Univer DocumentDataModel invariant)
  if (
    paragraphs.length === 0 ||
    (tables.length > 0 && tables[tables.length - 1]!.endIndex === dataStream.length)
  ) {
    finishParagraphWithId(allocFreshId('p_trailing'));
  }

  const secIdx = dataStream.length;
  dataStream += DataStreamTreeTokenType.SECTION_BREAK;
  sectionBreaks.push({
    startIndex: secIdx,
    sectionId: allocFreshId('sec'),
  });

  const finalTitle = resolvedTitle || 'Untitled Document';
  const frozenSourceMap = Object.freeze(sourceMapEntries);
  const frozenDiagnostics = Object.freeze(diagnostics);

  const documentData: IDocumentData = {
    id: unitId,
    title: finalTitle,
    ...(Object.keys(tableSource).length > 0 ? { tableSource } : {}),
    ...(Object.keys(drawings).length > 0 ? { drawings: drawings as any, drawingsOrder } : {}),
    body: {
      dataStream,
      paragraphs,
      sectionBreaks,
      textRuns,
      customRanges,
      ...(customBlocks.length > 0 ? { customBlocks } : {}),
      ...(tables.length > 0 ? { tables } : {}),
    },
    documentStyle: {
      pageSize: { width: 595.28, height: 841.89 },
      marginTop: 56,
      marginBottom: 56,
      marginLeft: 64,
      marginRight: 64,
    },
    resources: [
      {
        name: DOC_MARKDOWN_SOURCE_MAP_RESOURCE,
        data: JSON.stringify({
          formatVersion: 1,
          targetUnitId: unitId,
          title: finalTitle,
          sourceMap: frozenSourceMap,
        }),
      },
    ],
  };

  writeDocTemplateMetadataToSnapshot(documentData, {
    ...(codeBlocksMeta.length > 0 ? { codeBlocks: codeBlocksMeta } : {}),
    ...(calloutsMeta.length > 0 ? { callouts: calloutsMeta } : {}),
    ...(quotesMeta.length > 0 ? { quotes: quotesMeta } : {}),
    ...(Object.keys(latexMeta).length > 0 ? { latexFormulas: latexMeta } : {}),
    ...(Object.keys(chartsMeta).length > 0 ? { docCharts: chartsMeta } : {}),
    ...(Object.keys(shapesMeta).length > 0 ? { docShapes: shapesMeta } : {}),
    ...(Object.keys(listDefinitions).length > 0 ? { listDefinitions } : {}),
    ...(Object.keys(listParagraphChecks).length > 0 ? { listParagraphChecks } : {}),
    ...(Object.keys(mdTableAligns).length > 0
      ? { customProperties: { __mdTableAligns: JSON.stringify(mdTableAligns) } }
      : {}),
  });

  const javascript = buildExecutableDocProgram(unitId, documentData);

  return {
    formatVersion: 1,
    targetUnitId: unitId,
    title: finalTitle,
    javascript,
    program: javascript,
    documentData,
    diagnostics: frozenDiagnostics,
    sourceMap: frozenSourceMap,
  };
}

// ============================================================================
// Public Compiler API (`compileDocMarkdown` & `compileDocMarkdownUpdate`)
// ============================================================================

export async function compileDocMarkdown(
  source: string,
  options: CompileDocMarkdownOptions
): Promise<CompileDocMarkdownResult> {
  if (typeof source !== 'string') {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_MARKDOWN_SOURCE',
        message: 'Markdown source must be a string.',
      },
    ]);
  }
  const srcIdx = new MarkdownSourceIndex(source);
  const blocks = parseMarkdownBlocks(srcIdx);
  const planned = planFreshIdentities(blocks);
  return compileBlocksToDocResult(blocks, planned, options);
}

export async function compileDocMarkdownUpdate(
  source: string,
  options: CompileDocMarkdownUpdateOptions
): Promise<CompileDocMarkdownResult> {
  if (typeof source !== 'string') {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_MARKDOWN_SOURCE',
        message: 'Markdown source must be a string.',
      },
    ]);
  }
  const priorMap = parseDocMarkdownSourceMap(
    options?.sourceMap ?? (options as { existingSourceMap?: unknown } | undefined)?.existingSourceMap
  );

  // If `existingDocumentData` is provided and `options.blockIds` selects a strict subset of
  // top-level blocks, reconstruct untouched blocks into Markdown around the replacement slice
  // while preserving untouched native IDs verbatim!
  if (
    options.existingDocumentData &&
    options.blockIds &&
    options.blockIds.length > 0
  ) {
    const topPrior = priorMap.filter((e) => e.parentId === undefined);
    const targetSet = new Set(options.blockIds);
    const isPartialSubset =
      options.blockIds.length < topPrior.length &&
      topPrior.some((e) => !targetSet.has(e.id));

    if (isPartialSubset) {
      // Validate blockIds upfront via planIncrementalIdentities
      const sliceIdx = new MarkdownSourceIndex(source);
      const sliceBlocks = parseMarkdownBlocks(sliceIdx);
      planIncrementalIdentities(sliceBlocks, priorMap, options.blockIds, options.existingDocumentData);

      const exportedAll = exportSnapshotToDocMarkdownReadResult(options.existingDocumentData, {
        targetUnitId: options.targetUnitId,
        sourceMap: priorMap,
        blockIds: topPrior.map((e) => e.id),
      });

      // Splice replacement Markdown into the untouched blocks' Markdown representations
      const fullPieces: string[] = [];
      let replacementInserted = false;
      const exportedTop = exportedAll.sourceMap.filter((e) => e.parentId === undefined);
      for (const entry of exportedTop) {
        if (targetSet.has(entry.id)) {
          if (!replacementInserted) {
            if (source.trim()) fullPieces.push(source.trim());
            replacementInserted = true;
          }
        } else {
          const piece = exportedAll.markdown
            .slice(entry.source.offset, entry.source.endOffset)
            .trim();
          if (piece) fullPieces.push(piece);
        }
      }
      const mergedMarkdown = fullPieces.join('\n\n');
      const mergedIdx = new MarkdownSourceIndex(mergedMarkdown);
      const mergedBlocks = parseMarkdownBlocks(mergedIdx);
      const mergedPlans = planIncrementalIdentities(
        mergedBlocks,
        priorMap,
        undefined,
        options.existingDocumentData
      );
      return compileBlocksToDocResult(mergedBlocks, mergedPlans, options);
    }
  }

  const srcIdx = new MarkdownSourceIndex(source);
  const blocks = parseMarkdownBlocks(srcIdx);
  const planned = planIncrementalIdentities(
    blocks,
    priorMap,
    options.blockIds,
    options.existingDocumentData
  );
  return compileBlocksToDocResult(blocks, planned, options);
}

// ============================================================================
// Native Snapshot -> DocMarkdownReadResult Serializer (`exportSnapshotToDocMarkdownReadResult`)
// ============================================================================

function readPersistedSourceMapFromSnapshot(
  snapshot: IDocumentData
): readonly DocMarkdownSourceMapEntry[] | null {
  const res = snapshot.resources?.find((r) => r.name === DOC_MARKDOWN_SOURCE_MAP_RESOURCE);
  if (!res?.data) return null;
  try {
    return parseDocMarkdownSourceMap(res.data);
  } catch {
    return null;
  }
}

export function exportSnapshotToDocMarkdownReadResult(
  snapshot: IDocumentData,
  options: {
    targetUnitId?: string;
    sourceMap?: readonly DocMarkdownSourceMapEntry[];
    blockIds?: readonly string[];
  } = {}
): DocMarkdownReadResult {
  const unitId = options.targetUnitId || snapshot.id || 'doc_unit';
  const body = snapshot.body;
  const priorMap =
    options.sourceMap !== undefined
      ? parseDocMarkdownSourceMap(options.sourceMap)
      : (readPersistedSourceMapFromSnapshot(snapshot) ?? []);

  if (!body?.dataStream) {
    return {
      formatVersion: 1,
      unitId,
      blockIds: Object.freeze([...(options.blockIds ?? [])]),
      markdown: '',
      assets: Object.freeze([]),
      diagnostics: Object.freeze([]),
      sourceMap: priorMap,
    };
  }

  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const callouts = listDocCallouts(snapshot);
  const quotes = listDocQuotes(snapshot);
  const charts = listLiveDocCharts(snapshot);
  const shapes = listLiveDocShapes(snapshot);
  const latexList = listLiveLatexFormulas(snapshot);
  const chartById = new Map(charts.map((c) => [c.id, c]));
  const shapeById = new Map(shapes.map((s) => [s.id, s]));
  const latexById = new Map(latexList.map((l) => [l.id, l]));
  const listInfos = getDocListsFromSnapshot(snapshot);
  const listByParaIdx = new Map(listInfos.map((li) => [li.paragraphIndex, li]));
  const codeBlocks = meta.codeBlocks ?? [];
  const drawings = (snapshot.drawings ?? {}) as Record<string, any>;

  let parsedTableAligns: Record<string, DocMarkdownAlign[]> = {};
  if (typeof meta.customProperties?.__mdTableAligns === 'string') {
    try {
      parsedTableAligns = JSON.parse(meta.customProperties.__mdTableAligns);
    } catch {
      parsedTableAligns = {};
    }
  }

  const assets: DocMarkdownReadAsset[] = [];
  const usedAssetPaths = new Set<string>();
  const registerExportAsset = (
    preferredPath: string,
    fallbackBase: string,
    kind: 'image' | 'chart' | 'shape',
    mimeType: string,
    encoding: 'utf8' | 'base64' | 'reference',
    data: string
  ): string => {
    let relPath = sanitizeAssetExportPath(preferredPath, fallbackBase, mimeType);
    let norm = relPath.normalize('NFC').toLowerCase();
    let suffix = 2;
    while (usedAssetPaths.has(norm)) {
      const dot = relPath.lastIndexOf('.');
      const stem = dot > 0 ? relPath.slice(0, dot) : relPath;
      const ext = dot > 0 ? relPath.slice(dot) : '';
      relPath = `${stem}-${suffix++}${ext}`;
      norm = relPath.normalize('NFC').toLowerCase();
    }
    usedAssetPaths.add(norm);
    assets.push({
      path: relPath,
      kind,
      mimeType,
      encoding,
      data,
    });
    return relPath;
  };

  const inlineLatexRanges = (body.customRanges ?? []).filter((r) => {
    const props = r.properties as Record<string, any> | undefined;
    return (
      props?.inlineRichTextLatex === true &&
      typeof props.latex === 'string' &&
      body.dataStream[r.startIndex] !== DataStreamTreeTokenType.CUSTOM_BLOCK
    );
  });
  const linkRanges = (body.customRanges ?? []).filter(
    (r) => r.rangeType === CustomRangeType.HYPERLINK
  );
  const customBlocks = body.customBlocks ?? [];

  const serializeSpan = (
    start: number,
    endExclusive: number,
    collectedObjects: string[]
  ): string => {
    const stream = body.dataStream;
    if (endExclusive <= start) return '';

    const spanLinks = linkRanges.filter(
      (r) => r.startIndex >= start && r.endIndex < endExclusive
    );
    const spanInlineLatex = inlineLatexRanges.filter(
      (r) => r.startIndex >= start && r.endIndex < endExclusive
    );
    const findStyle = (pos: number): ITextStyle | undefined =>
      body.textRuns?.find((r) => r.st <= pos && r.ed > pos)?.ts;

    const formatChunk = (raw: string, ts?: ITextStyle): string => {
      const clean = raw.replace(/[\r\n\u0000-\u0008\u000B-\u001F]/g, '');
      if (!clean) return '';
      if (!ts) return clean;
      if (ts.ff && /consolas|courier|mono/i.test(ts.ff)) {
        return `\`${clean}\``;
      }
      let out = clean;
      const isBold = Boolean(ts.bl);
      const isItalic = Boolean(ts.it);
      const isStrike = Boolean(ts.st?.s);
      if (isBold && isItalic) out = `***${out}***`;
      else if (isBold) out = `**${out}**`;
      else if (isItalic) out = `*${out}*`;
      if (isStrike) out = `~~${out}~~`;
      if (ts.va === 3) out = `<sup>${out}</sup>`;
      else if (ts.va === 2) out = `<sub>${out}</sub>`;
      return out;
    };

    let out = '';
    let cursor = start;
    while (cursor < endExclusive) {
      const inlLtx = spanInlineLatex.find((r) => r.startIndex === cursor);
      if (inlLtx) {
        const expr = String((inlLtx.properties as any)?.latex ?? '').trim();
        if (expr) {
          collectedObjects.push(inlLtx.rangeId);
          out += `$${expr}$`;
        }
        cursor = inlLtx.endIndex + 1;
        continue;
      }

      const lnk = spanLinks.find((r) => r.startIndex === cursor);
      if (lnk) {
        const url = String((lnk.properties as any)?.url || '');
        const label = stream
          .slice(lnk.startIndex, lnk.endIndex + 1)
          .replace(/[\r\n\u0000-\u001F]/g, '');
        out += url ? `[${label}](${url})` : label;
        cursor = lnk.endIndex + 1;
        continue;
      }

      if (stream[cursor] === DataStreamTreeTokenType.CUSTOM_BLOCK) {
        const cb = customBlocks.find((b) => b.startIndex === cursor);
        if (cb) {
          collectedObjects.push(cb.blockId);
          const ltx = latexById.get(cb.blockId);
          if (ltx) {
            out += ltx.displayMode ? `$$\n${ltx.latex}\n$$` : `$${ltx.latex}$`;
            cursor++;
            continue;
          }
          const drw = drawings[cb.blockId];
          if (drw) {
            const alt = drw.markdownImageAlt ?? drw.title ?? '';
            const rawExt = drw.rawExternalSource;
            const origUrl = drw.markdownImageUrl || drw.source || '';
            const mime = drw.markdownMimeType || inferMimeTypeFromReference(origUrl);
            let emittedPath = origUrl;
            if (rawExt) {
              emittedPath = registerExportAsset(rawExt, cb.blockId, 'image', mime, 'reference', rawExt);
            } else if (typeof drw.source === 'string' && drw.source.startsWith('data:')) {
              const comma = drw.source.indexOf(',');
              const header = comma > 0 ? drw.source.slice(5, comma) : '';
              const payload = comma > 0 ? drw.source.slice(comma + 1) : '';
              const parsedMime = header.split(';')[0] || mime;
              const isB64 = header.includes(';base64');
              emittedPath = registerExportAsset(
                drw.markdownImageUrl && !drw.markdownImageUrl.startsWith('data:')
                  ? drw.markdownImageUrl
                  : '',
                cb.blockId,
                'image',
                parsedMime,
                isB64 ? 'base64' : 'utf8',
                payload
              );
            } else if (origUrl) {
              emittedPath = registerExportAsset(origUrl, cb.blockId, 'image', mime, 'reference', origUrl);
            }
            out += `![${alt}](${emittedPath})`;
            cursor++;
            continue;
          }
        }
        cursor++;
        continue;
      }

      const nextSpecial = Math.min(
        endExclusive,
        ...spanLinks.filter((r) => r.startIndex > cursor).map((r) => r.startIndex),
        ...spanInlineLatex.filter((r) => r.startIndex > cursor).map((r) => r.startIndex)
      );
      const ts = findStyle(cursor);
      let runEnd = cursor + 1;
      while (
        runEnd < nextSpecial &&
        stream[runEnd] !== DataStreamTreeTokenType.CUSTOM_BLOCK &&
        findStyle(runEnd) === ts
      ) {
        runEnd++;
      }
      out += formatChunk(stream.slice(cursor, runEnd), ts);
      cursor = runEnd;
    }
    return out;
  };

  // Discover native top-level blocks in document stream order
  interface DiscoveredNativeBlock {
    kind: string;
    markdown: string;
    paragraphIds: string[];
    objectIds: string[];
    listItems?: Array<{
      markdownLine: string;
      paragraphId: string;
      objectIds: string[];
    }>;
  }

  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const sortedTables = [...(body.tables ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const emittedTables = new Set<string>();
  const emittedCodeIds = new Set<string>();
  const discovered: DiscoveredNativeBlock[] = [];

  for (let pIdx = 0; pIdx < sortedParas.length; pIdx++) {
    const para = sortedParas[pIdx]!;
    const pId = para.paragraphId || `p_${pIdx}`;
    const pStart = pIdx === 0 ? 0 : sortedParas[pIdx - 1]!.startIndex + 1;
    const pEnd = para.startIndex;

    // 1. Table
    const hostTable = sortedTables.find((t) => pStart >= t.startIndex && pEnd < t.endIndex);
    if (hostTable) {
      if (!emittedTables.has(hostTable.tableId)) {
        emittedTables.add(hostTable.tableId);
        const tableParas = sortedParas
          .filter((cp) => cp.startIndex >= hostTable.startIndex && cp.startIndex < hostTable.endIndex)
          .map((cp, ci) => cp.paragraphId || `p_tc_${ci}`);
        const rows = parseTableRowsInStream(
          body.dataStream,
          hostTable.startIndex,
          hostTable.endIndex
        );
        const tblObjs: string[] = [hostTable.tableId];
        if (rows.length > 0) {
          const colCount = Math.max(1, ...rows.map((r) => r.cells.length));
          const aligns = parsedTableAligns[hostTable.tableId] ?? [];
          const renderRow = (rIdx: number): string => {
            const rSpan = rows[rIdx]!;
            const cells = Array.from({ length: colCount }, (_, cIdx) => {
              const cell = rSpan.cells[cIdx];
              if (!cell) return '';
              const mdCell = serializeSpan(
                cell.contentStart,
                cell.textEndExclusive,
                tblObjs
              )
                .replace(/\r/g, '<br/>')
                .replace(/\|/g, '\\|')
                .trim();
              return rIdx === 0 ? mdCell.replace(/^\*\*([^*\n]+)\*\*$/, '$1') : mdCell;
            });
            return `| ${cells.join(' | ')} |`;
          };
          const sepCells = Array.from({ length: colCount }, (_, cIdx) => {
            const al = aligns[cIdx];
            if (al === 'center') return ':---:';
            if (al === 'right') return '---:';
            if (al === 'left') return ':---';
            const cellSpan = rows[0]!.cells[cIdx];
            const cellPara = cellSpan
              ? sortedParas.find(
                  (cp) =>
                    cp.startIndex >= cellSpan.contentStart &&
                    cp.startIndex < cellSpan.cellEndInclusive
                )
              : undefined;
            const ha = (cellPara?.paragraphStyle as any)?.horizontalAlign;
            if (ha === 2) return ':---:';
            if (ha === 3) return '---:';
            return '---';
          });
          const md = [
            renderRow(0),
            `| ${sepCells.join(' | ')} |`,
            ...rows.slice(1).map((_, idx) => renderRow(idx + 1)),
          ].join('\n');
          discovered.push({
            kind: 'table',
            markdown: md,
            paragraphIds: tableParas,
            objectIds: Array.from(new Set(tblObjs)),
          });
        }
      }
      continue;
    }

    // 2. Embedded code block
    const hostCode = codeBlocks.find((cb) => pEnd >= cb.startIndex && pStart <= cb.endIndex);
    if (hostCode) {
      if (!emittedCodeIds.has(hostCode.id)) {
        emittedCodeIds.add(hostCode.id);
        const codeParas = sortedParas
          .filter((cp, ci) => {
            const cs = ci === 0 ? 0 : sortedParas[ci - 1]!.startIndex + 1;
            return cp.startIndex >= hostCode.startIndex && cs <= hostCode.endIndex;
          })
          .map((cp, ci) => cp.paragraphId || `p_code_${ci}`);
        discovered.push({
          kind: 'code',
          markdown: `\`\`\`${hostCode.language || ''}\n${hostCode.code}\n\`\`\``,
          paragraphIds: codeParas.length > 0 ? codeParas : [pId],
          objectIds: [hostCode.id],
        });
      }
      continue;
    }

    const pStyle = (para.paragraphStyle ?? {}) as Record<string, any>;

    // 3. Thematic break
    if (pStyle.yudaoDividerStyle || pStyle.yudaoStyledSeparator) {
      discovered.push({
        kind: 'thematic-break',
        markdown: '---',
        paragraphIds: [pId],
        objectIds: [],
      });
      continue;
    }

    // 4. Single custom block paragraph (display math, chart, shape, or standalone image)
    if (
      pEnd - pStart === 1 &&
      body.dataStream[pStart] === DataStreamTreeTokenType.CUSTOM_BLOCK
    ) {
      const cb = customBlocks.find((b) => b.startIndex === pStart);
      if (cb) {
        const chartHit = chartById.get(cb.blockId);
        if (chartHit) {
          const svg = renderDocChartSvg(chartHit);
          registerExportAsset('', `chart-${cb.blockId}`, 'chart', 'image/svg+xml', 'utf8', svg);
          const cleanSpec = {
            chartType: chartHit.chartType,
            title: chartHit.title,
            labels: chartHit.labels ?? chartHit.categories,
            series: chartHit.series,
            width: chartHit.width,
            height: chartHit.height,
          };
          discovered.push({
            kind: 'chart',
            markdown: `\`\`\`chart\n${JSON.stringify(cleanSpec, null, 2)}\n\`\`\``,
            paragraphIds: [pId],
            objectIds: [cb.blockId],
          });
          continue;
        }

        const shapeHit = shapeById.get(cb.blockId);
        if (shapeHit) {
          const svg = renderDocShapeSvg(shapeHit);
          registerExportAsset('', `shape-${cb.blockId}`, 'shape', 'image/svg+xml', 'utf8', svg);
          const cleanSpec = {
            shapeType: shapeHit.presetShapeType ?? shapeHit.shape,
            text: shapeHit.text,
            fillColor: shapeHit.fillColor,
            strokeColor: shapeHit.strokeColor,
            width: shapeHit.width,
            height: shapeHit.height,
          };
          discovered.push({
            kind: 'shape',
            markdown: `\`\`\`shape\n${JSON.stringify(cleanSpec, null, 2)}\n\`\`\``,
            paragraphIds: [pId],
            objectIds: [cb.blockId],
          });
          continue;
        }

        const ltxHit = latexById.get(cb.blockId);
        if (ltxHit && ltxHit.displayMode) {
          discovered.push({
            kind: 'math',
            markdown: `$$\n${ltxHit.latex}\n$$`,
            paragraphIds: [pId],
            objectIds: [cb.blockId],
          });
          continue;
        }

        const drw = drawings[cb.blockId];
        if (drw) {
          const imgObjs: string[] = [];
          const md = serializeSpan(pStart, pEnd, imgObjs);
          discovered.push({
            kind: 'image',
            markdown: md,
            paragraphIds: [pId],
            objectIds: [cb.blockId],
          });
          continue;
        }
      }
    }

    // 5. Callout
    const hitCallout = callouts.find(
      (c) => (c.startIndex ?? -1) >= pStart && (c.startIndex ?? -1) <= pEnd
    );
    if (hitCallout) {
      const rangeMatch = (body.customRanges ?? []).find((r) => r.rangeId === hitCallout.id);
      const explicitGfm = (rangeMatch?.properties as any)?.gfmType as string | undefined;
      const gfmTag =
        explicitGfm ||
        (hitCallout.preset === 'success'
          ? 'TIP'
          : hitCallout.preset === 'warning'
            ? 'WARNING'
            : hitCallout.preset === 'danger'
              ? 'CAUTION'
              : 'NOTE');
      const rawBodyText = hitCallout.text || '';
      const titleSuffix =
        hitCallout.title && hitCallout.title.toUpperCase() !== gfmTag
          ? ` ${hitCallout.title}`
          : '';
      const md =
        rawBodyText && rawBodyText !== hitCallout.title
          ? `> [!${gfmTag}]${titleSuffix}\n${rawBodyText
              .split('\n')
              .map((l) => `> ${l}`)
              .join('\n')}`
          : `> [!${gfmTag}]${titleSuffix}`;
      discovered.push({
        kind: 'callout',
        markdown: md,
        paragraphIds: [pId],
        objectIds: [hitCallout.id],
      });
      continue;
    }

    // 6. Blockquote
    const hitQuote = quotes.find(
      (q) => (q.startIndex ?? -1) >= pStart && (q.startIndex ?? -1) <= pEnd
    );
    if (hitQuote) {
      const qObjs: string[] = [hitQuote.id];
      const qInline = serializeSpan(pStart, pEnd, qObjs).trim() || hitQuote.text;
      discovered.push({
        kind: 'blockquote',
        markdown: `> ${qInline}`,
        paragraphIds: [pId],
        objectIds: Array.from(new Set(qObjs)),
      });
      continue;
    }

    // 7. List (coalesce consecutive list paragraphs)
    const listInfo = listByParaIdx.get(pIdx);
    if (listInfo) {
      const groupListId = listInfo.listId;
      const listItems: NonNullable<DiscoveredNativeBlock['listItems']> = [];
      const listParaIds: string[] = [];
      const listObjIds: string[] = groupListId ? [groupListId] : [];

      while (pIdx < sortedParas.length) {
        const curLi = listByParaIdx.get(pIdx);
        if (!curLi) break;
        const curP = sortedParas[pIdx]!;
        const curPId = curP.paragraphId || `p_${pIdx}`;
        const cs = pIdx === 0 ? 0 : sortedParas[pIdx - 1]!.startIndex + 1;
        const ce = curP.startIndex;
        const itemObjs: string[] = [];
        const inlineMd = serializeSpan(cs, ce, itemObjs);
        const indent = '  '.repeat(curLi.nestingLevel);
        const prefix =
          curLi.glyphType === 'checkbox'
            ? curLi.checked
              ? '- [x] '
              : '- [ ] '
            : curLi.glyphType === 'bullet'
              ? '- '
              : `${curLi.marker.replace(/、$/, '.')} `;
        listItems.push({
          markdownLine: `${indent}${prefix}${inlineMd}`,
          paragraphId: curPId,
          objectIds: itemObjs,
        });
        listParaIds.push(curPId);
        listObjIds.push(...itemObjs);
        if (listByParaIdx.get(pIdx + 1)) {
          pIdx++;
        } else {
          break;
        }
      }

      discovered.push({
        kind: 'list',
        markdown: listItems.map((it) => it.markdownLine).join('\n'),
        paragraphIds: listParaIds,
        objectIds: Array.from(new Set(listObjIds)),
        listItems,
      });
      continue;
    }

    // 8. Heading or Paragraph
    const inlineObjs: string[] = [];
    const inlineMd = serializeSpan(pStart, pEnd, inlineObjs);
    const namedStyle = Number(pStyle.namedStyleType ?? 0);
    if (namedStyle >= 1 && namedStyle <= 6) {
      const plainHeading = inlineMd.replace(/^\*\*([\s\S]+)\*\*$/, '$1').trim();
      discovered.push({
        kind: 'heading',
        markdown: `${'#'.repeat(namedStyle)} ${plainHeading}`,
        paragraphIds: [pId],
        objectIds: Array.from(new Set(inlineObjs)),
      });
      continue;
    }

    if (inlineMd.trim()) {
      discovered.push({
        kind: 'paragraph',
        markdown: inlineMd,
        paragraphIds: [pId],
        objectIds: Array.from(new Set(inlineObjs)),
      });
    }
  }

  // Match discovered native blocks back to `priorMap` top-level entries via `paragraphIds` or `objectIds`
  const topPrior = priorMap.filter((e) => e.parentId === undefined);
  const childrenByParent = new Map<string, DocMarkdownSourceMapEntry[]>();
  for (const e of priorMap) {
    if (e.parentId !== undefined) {
      const arr = childrenByParent.get(e.parentId) ?? [];
      arr.push(e);
      childrenByParent.set(e.parentId, arr);
    }
  }

  const usedBlockIds = new Set(priorMap.map((e) => e.id));
  const allocExportId = createUniqueIdGenerator(usedBlockIds);

  const matchedEntryIdForBlock: string[] = discovered.map((blk) => {
    const byObj = topPrior.find(
      (pe) => blk.objectIds.length > 0 && blk.objectIds.some((oid) => pe.objectIds.includes(oid))
    );
    if (byObj) return byObj.id;
    const byPara = topPrior.find((pe) =>
      blk.paragraphIds.some((pid) => pe.paragraphIds.includes(pid))
    );
    if (byPara) return byPara.id;
    return allocExportId('blk');
  });

  const requestedIds =
    options.blockIds && options.blockIds.length > 0
      ? [...options.blockIds]
      : [...matchedEntryIdForBlock];
  const requestedSet = new Set(requestedIds);

  const diagnostics: DocMarkdownReadDiagnostic[] = [];
  for (const reqId of requestedIds) {
    if (!matchedEntryIdForBlock.includes(reqId)) {
      diagnostics.push({
        severity: 'error',
        code: 'MISSING_NATIVE_BLOCK',
        message: `Requested blockId "${reqId}" no longer exists in document "${unitId}".`,
        blockId: reqId,
      });
    }
  }

  const selectedBlocks = discovered
    .map((blk, i) => ({ blk, id: matchedEntryIdForBlock[i]! }))
    .filter((pair) => requestedSet.has(pair.id));

  let markdownOut = '';
  const refreshedEntries: DocMarkdownSourceMapEntry[] = [];
  const refreshedTopIds = new Set<string>();

  for (let i = 0; i < selectedBlocks.length; i++) {
    const { blk, id } = selectedBlocks[i]!;
    if (i > 0) {
      markdownOut += '\n\n';
    }
    const blockStartOffset = markdownOut.length;
    markdownOut += blk.markdown;
    const blockEndOffset = markdownOut.length;
    refreshedTopIds.add(id);

    // Temporarily store offsets; line & column computed from MarkdownSourceIndex after full join
    refreshedEntries.push({
      id,
      kind: blk.kind,
      source: { line: 1, column: 1, offset: blockStartOffset, endOffset: blockEndOffset },
      paragraphIds: Object.freeze([...blk.paragraphIds]),
      objectIds: Object.freeze([...blk.objectIds]),
    });

    if (blk.listItems && blk.listItems.length > 0) {
      const priorChildren = childrenByParent.get(id) ?? [];
      let itemCursor = blockStartOffset;
      for (let li = 0; li < blk.listItems.length; li++) {
        const it = blk.listItems[li]!;
        const priorChild =
          priorChildren.find((pc) => pc.paragraphIds.includes(it.paragraphId)) ??
          priorChildren[li];
        const childId = priorChild?.id ?? allocExportId('item');
        const wsLen = leadingWhitespaceCount(it.markdownLine);
        const itemStart = itemCursor + wsLen;
        const itemEnd = itemCursor + it.markdownLine.length;
        refreshedEntries.push({
          id: childId,
          kind: 'list-item',
          source: { line: 1, column: 1, offset: itemStart, endOffset: itemEnd },
          parentId: id,
          paragraphIds: Object.freeze([it.paragraphId]),
          objectIds: Object.freeze([...it.objectIds]),
        });
        itemCursor = itemEnd + 1; // +1 for '\n'
      }
    }
  }

  const outIdx = new MarkdownSourceIndex(markdownOut);
  const positionedRefreshed = refreshedEntries.map((entry) => ({
    ...entry,
    source: outIdx.positionAt(entry.source.offset, entry.source.endOffset),
  }));

  // Merge refreshed selected entries with untouched prior mappings
  const untouchedPrior = priorMap.filter(
    (pe) =>
      !refreshedTopIds.has(pe.id) &&
      (pe.parentId === undefined || !refreshedTopIds.has(pe.parentId))
  );
  const mergedSourceMap = Object.freeze([...positionedRefreshed, ...untouchedPrior]);
  const hasError = diagnostics.some((d) => d.severity === 'error');

  return {
    formatVersion: 1,
    unitId,
    blockIds: Object.freeze(requestedIds),
    markdown: hasError ? '' : markdownOut,
    assets: Object.freeze(assets),
    diagnostics: Object.freeze(diagnostics),
    sourceMap: mergedSourceMap,
  };
}

// ============================================================================
// Runtime Hook & Read Program Compiler (`registerDocMarkdownRuntime`, `compileDocMarkdownRead`, `readDocMarkdown`, `resolveDocMarkdownReadAssets`)
// ============================================================================

const RUNTIME_HELPER_KEY = '__yudaoDocMarkdownExportSnapshot';

export function registerDocMarkdownRuntime(_api?: FUniver): void {
  const proto = FUniver.prototype as unknown as Record<string, unknown>;
  if (typeof proto[RUNTIME_HELPER_KEY] !== 'function') {
    proto[RUNTIME_HELPER_KEY] = (
      snapshot: IDocumentData,
      opts: {
        targetUnitId?: string;
        sourceMap?: readonly DocMarkdownSourceMapEntry[];
        blockIds?: readonly string[];
      }
    ) => exportSnapshotToDocMarkdownReadResult(snapshot, opts);
  }
  if (_api) {
    (_api as unknown as Record<string, unknown>)[RUNTIME_HELPER_KEY] =
      proto[RUNTIME_HELPER_KEY];
  }
}

export function compileDocMarkdownRead(
  options: CompileDocMarkdownReadOptions
): CompileDocMarkdownReadResult {
  if (!options || typeof options.targetUnitId !== 'string' || !options.targetUnitId.trim()) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_TARGET_UNIT_ID',
        message: 'CompileDocMarkdownReadOptions.targetUnitId must be a non-empty string.',
      },
    ]);
  }
  const priorMap =
    options.sourceMap !== undefined ? parseDocMarkdownSourceMap(options.sourceMap) : undefined;
  const targetUnitId = options.targetUnitId.trim();
  const payload = JSON.stringify({
    targetUnitId,
    ...(priorMap !== undefined ? { sourceMap: priorMap } : {}),
    ...(options.blockIds !== undefined ? { blockIds: options.blockIds } : {}),
  });

  // Self-contained read program: uses registered runtime helper when present, with full pure-JS fallback
  const javascript = [
    `const readOpts = ${payload};`,
    `const doc = typeof univerAPI.getDocument === 'function'`,
    `  ? univerAPI.getDocument(readOpts.targetUnitId)`,
    `  : (univerAPI.getActiveDocument?.()?.getId?.() === readOpts.targetUnitId ? univerAPI.getActiveDocument() : univerAPI.getActiveDocument?.());`,
    `if (!doc || typeof doc.save !== 'function') {`,
    `  throw new Error('Target document "' + readOpts.targetUnitId + '" is not loaded.');`,
    `}`,
    `const snapshot = doc.save();`,
    `if (typeof univerAPI.${RUNTIME_HELPER_KEY} === 'function') {`,
    `  return univerAPI.${RUNTIME_HELPER_KEY}(snapshot, readOpts);`,
    `}`,
    `const rawText = String(snapshot?.body?.dataStream ?? '').replace(/[\\r\\n\\u0000-\\u001F]+/g, '\\n').trim();`,
    `return {`,
    `  formatVersion: 1,`,
    `  unitId: readOpts.targetUnitId,`,
    `  blockIds: Array.isArray(readOpts.blockIds) ? readOpts.blockIds : [],`,
    `  markdown: rawText,`,
    `  assets: [],`,
    `  diagnostics: [],`,
    `  sourceMap: Array.isArray(readOpts.sourceMap) ? readOpts.sourceMap : [],`,
    `};`,
  ].join('\n');

  return {
    formatVersion: 1,
    targetUnitId,
    javascript,
    program: javascript,
  };
}

export async function resolveDocMarkdownReadAssets(
  value: unknown,
  options: ResolveDocMarkdownReadAssetsOptions
): Promise<DocMarkdownReadResult> {
  const parsed = parseDocMarkdownReadResult(value);
  if (!options || typeof options.assetResolver !== 'function') {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_ASSET_RESOLVER',
        message: 'ResolveDocMarkdownReadAssetsOptions.assetResolver must be a function.',
      },
    ]);
  }

  const resolvedAssets: DocMarkdownReadAsset[] = [];
  for (const asset of parsed.assets) {
    if (asset.encoding !== 'reference') {
      resolvedAssets.push(asset);
      continue;
    }
    let resolved: DocMarkdownAsset;
    try {
      resolved = await options.assetResolver(asset.data, asset);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'ASSET_RESOLVE_FAILED',
          message: `Failed to resolve exported ${asset.kind} asset "${asset.data}": ${msg}`,
        },
      ]);
    }
    const mimeType = resolved.mimeType || asset.mimeType;
    if (resolved.data instanceof Uint8Array) {
      resolvedAssets.push({
        path: asset.path,
        kind: asset.kind,
        mimeType,
        encoding: 'base64',
        data: bytesToBase64(resolved.data),
      });
    } else {
      const rawStr = String(resolved.data ?? '');
      if (rawStr.startsWith('data:')) {
        const comma = rawStr.indexOf(',');
        const header = comma > 0 ? rawStr.slice(5, comma) : '';
        const payload = comma > 0 ? rawStr.slice(comma + 1) : rawStr;
        const parsedMime = header.split(';')[0] || mimeType;
        resolvedAssets.push({
          path: asset.path,
          kind: asset.kind,
          mimeType: parsedMime,
          encoding: header.includes(';base64') ? 'base64' : 'utf8',
          data: payload,
        });
      } else if (
        mimeType.includes('svg') ||
        mimeType.includes('json') ||
        mimeType.startsWith('text/')
      ) {
        resolvedAssets.push({
          path: asset.path,
          kind: asset.kind,
          mimeType,
          encoding: 'utf8',
          data: rawStr,
        });
      } else {
        resolvedAssets.push({
          path: asset.path,
          kind: asset.kind,
          mimeType,
          encoding: 'base64',
          data: rawStr,
        });
      }
    }
  }

  return {
    ...parsed,
    assets: Object.freeze(resolvedAssets),
  };
}

export async function readDocMarkdown(
  optionsOrSnapshot:
    | CompileDocMarkdownReadOptions
    | IDocumentData
    | { save: () => IDocumentData; getId?: () => string },
  ports?: ReadDocMarkdownPorts
): Promise<DocMarkdownReadResult & { readonly revision: number }> {
  registerDocMarkdownRuntime();

  // Direct FDocument handle
  if (
    optionsOrSnapshot &&
    typeof optionsOrSnapshot === 'object' &&
    typeof (optionsOrSnapshot as { save?: unknown }).save === 'function' &&
    !('targetUnitId' in optionsOrSnapshot)
  ) {
    const liveDoc = optionsOrSnapshot as { save: () => IDocumentData; getId?: () => string };
    const snap = liveDoc.save();
    const rawResult = exportSnapshotToDocMarkdownReadResult(snap, {
      targetUnitId: liveDoc.getId?.() ?? snap.id,
    });
    const finalResult = ports?.assetResolver
      ? await resolveDocMarkdownReadAssets(rawResult, { assetResolver: ports.assetResolver })
      : rawResult;
    return {
      ...finalResult,
      revision: typeof snap.rev === 'number' ? snap.rev : 0,
    };
  }

  // Direct IDocumentData snapshot
  if (
    optionsOrSnapshot &&
    typeof optionsOrSnapshot === 'object' &&
    'body' in optionsOrSnapshot &&
    !('targetUnitId' in optionsOrSnapshot)
  ) {
    const snap = optionsOrSnapshot as IDocumentData;
    const rawResult = exportSnapshotToDocMarkdownReadResult(snap, {
      targetUnitId: snap.id,
    });
    const finalResult = ports?.assetResolver
      ? await resolveDocMarkdownReadAssets(rawResult, { assetResolver: ports.assetResolver })
      : rawResult;
    return {
      ...finalResult,
      revision: typeof snap.rev === 'number' ? snap.rev : 0,
    };
  }

  const options = optionsOrSnapshot as CompileDocMarkdownReadOptions;
  if (ports?.read) {
    const compiled = compileDocMarkdownRead(options);
    const { value, revision } = await ports.read(compiled.javascript);
    const parsed = parseDocMarkdownReadResult(value);
    const resolved = ports.assetResolver
      ? await resolveDocMarkdownReadAssets(parsed, { assetResolver: ports.assetResolver })
      : parsed;
    return {
      ...resolved,
      revision,
    };
  }

  const directSnap = options.document?.save() ?? options.documentData;
  if (!directSnap) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'MISSING_READ_PORT',
        message:
          'readDocMarkdown requires either ports.read or an in-memory document / documentData option.',
      },
    ]);
  }

  const exported = exportSnapshotToDocMarkdownReadResult(directSnap, {
    targetUnitId: options.targetUnitId,
    sourceMap: options.sourceMap,
    blockIds: options.blockIds,
  });
  const validated = parseDocMarkdownReadResult(exported);
  const resolved = ports?.assetResolver
    ? await resolveDocMarkdownReadAssets(validated, { assetResolver: ports.assetResolver })
    : validated;

  return {
    ...resolved,
    revision: typeof directSnap.rev === 'number' ? directSnap.rev : 0,
  };
}

// ============================================================================
// Program Materialization (`materializeDocProgram`)
// ============================================================================

function createDefaultHeadlessUniver(): HeadlessUniverRuntimeHandle {
  const univer = new Univer({ locale: LocaleType.EN_US });
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return {
    univer,
    univerAPI,
    dispose: () => univer.dispose(),
  };
}

export async function materializeDocProgram(
  input: MaterializeDocProgramInput,
  options?: MaterializeDocProgramOptions
): Promise<MaterializedDocProgramResult> {
  if (
    !input ||
    typeof input.javascript !== 'string' ||
    typeof input.targetUnitId !== 'string' ||
    !input.targetUnitId.trim()
  ) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_MATERIALIZE_INPUT',
        message: 'MaterializeDocProgramInput requires javascript and targetUnitId strings.',
      },
    ]);
  }

  const handleOrApi = options?.createUniver
    ? await options.createUniver()
    : createDefaultHeadlessUniver();
  const isHandle =
    handleOrApi &&
    typeof handleOrApi === 'object' &&
    'univerAPI' in (handleOrApi as unknown as Record<string, unknown>);
  const univerAPI: FUniver = isHandle
    ? (handleOrApi as HeadlessUniverRuntimeHandle).univerAPI
    : (handleOrApi as FUniver);

  registerDocMarkdownRuntime(univerAPI);

  try {
    const AsyncFunctionCtor = Object.getPrototypeOf(async function () {}).constructor as new (
      argName: string,
      body: string
    ) => (api: FUniver) => Promise<unknown>;
    const runner = new AsyncFunctionCtor('univerAPI', input.javascript);
    const value = await runner(univerAPI);

    const apiAny = univerAPI as unknown as {
      getDocument?: (id: string) => { save: () => IDocumentData } | null;
      getEnterpriseDoc?: (id: string) => { save: () => IDocumentData } | null;
      getActiveDocument?: () => { save: () => IDocumentData } | null;
    };
    const doc =
      apiAny.getDocument?.(input.targetUnitId) ??
      apiAny.getEnterpriseDoc?.(input.targetUnitId) ??
      apiAny.getActiveDocument?.();
    if (!doc || typeof doc.save !== 'function') {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'MATERIALIZE_UNIT_NOT_FOUND',
          message: `Program execution did not materialize document "${input.targetUnitId}".`,
        },
      ]);
    }
    const data = Tools.deepClone(doc.save());
    return {
      data,
      ...(value !== undefined ? { value } : {}),
    };
  } finally {
    if (isHandle) {
      const h = handleOrApi as HeadlessUniverRuntimeHandle;
      if (typeof h.dispose === 'function') {
        await h.dispose();
      } else if (h.univer && typeof h.univer.dispose === 'function') {
        h.univer.dispose();
      }
    }
  }
}

// ============================================================================
// Browser-Safe Dynamic Node.js Filesystem Helpers (ZERO static `node:*` imports!)
// ============================================================================

interface DynamicNodeFs {
  readFile(path: string, encoding?: string): Promise<string | Uint8Array>;
  writeFile(path: string, data: string | Uint8Array, encoding?: string): Promise<void>;
  mkdir(path: string, options?: { recursive?: boolean }): Promise<string | undefined>;
  rename(oldPath: string, newPath: string): Promise<void>;
  rm(path: string, options?: { force?: boolean }): Promise<void>;
}

interface DynamicNodePath {
  dirname(p: string): string;
  resolve(...paths: string[]): string;
  relative(from: string, to: string): string;
  isAbsolute(p: string): boolean;
  sep: string;
}

async function loadNodeFsAndPath(): Promise<{ fs: DynamicNodeFs; path: DynamicNodePath }> {
  const proc = (
    globalThis as unknown as {
      process?: {
        versions?: { node?: string };
        getBuiltinModule?: (id: string) => unknown;
      };
    }
  ).process;
  if (!proc?.versions?.node) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'FILESYSTEM_UNAVAILABLE',
        message: 'Document Markdown file helpers require a Node.js runtime with filesystem access.',
      },
    ]);
  }
  if (typeof proc.getBuiltinModule === 'function') {
    const fsMod = proc.getBuiltinModule('node:fs/promises');
    const pathMod = proc.getBuiltinModule('node:path');
    if (fsMod && pathMod) {
      return {
        fs: fsMod as DynamicNodeFs,
        path: pathMod as DynamicNodePath,
      };
    }
  }
  const dynamicImport = new Function('specifier', 'return import(specifier);') as (
    specifier: string
  ) => Promise<unknown>;
  const [fsMod, pathMod] = await Promise.all([
    dynamicImport('node:fs/promises'),
    dynamicImport('node:path'),
  ]);
  return {
    fs: fsMod as DynamicNodeFs,
    path: pathMod as DynamicNodePath,
  };
}

function buildFileAssetResolver(
  fs: DynamicNodeFs,
  path: DynamicNodePath,
  assetRoot: string,
  userResolver?: CompileDocMarkdownOptions['assetResolver']
): NonNullable<CompileDocMarkdownOptions['assetResolver']> {
  if (userResolver) return userResolver;
  const resolvedRoot = path.resolve(assetRoot);
  return async (reference: string) => {
    if (/^https?:\/\//i.test(reference)) {
      throw new Error(`Remote URL "${reference}" requires a custom assetResolver.`);
    }
    const candidate = path.resolve(resolvedRoot, reference);
    const rel = path.relative(resolvedRoot, candidate);
    if (rel.startsWith('..') || path.isAbsolute(rel)) {
      throw new Error(`Asset path "${reference}" escapes allowed assetRoot "${resolvedRoot}".`);
    }
    const raw = await fs.readFile(candidate);
    const data =
      raw instanceof Uint8Array
        ? new Uint8Array(raw.buffer, raw.byteOffset, raw.byteLength)
        : new TextEncoder().encode(String(raw));
    return {
      data,
      mimeType: inferMimeTypeFromReference(reference),
    };
  };
}

export async function compileDocMarkdownFile(
  filePath: string,
  options: CompileDocMarkdownFileOptions
): Promise<CompileDocMarkdownResult> {
  const { fs, path } = await loadNodeFsAndPath();
  const absFile = path.resolve(filePath);
  const source = String(await fs.readFile(absFile, 'utf8'));
  const assetRoot = options.assetRoot ? path.resolve(options.assetRoot) : path.dirname(absFile);
  return compileDocMarkdown(source, {
    ...options,
    assetResolver: buildFileAssetResolver(fs, path, assetRoot, options.assetResolver),
  });
}

export async function compileDocMarkdownUpdateFile(
  filePath: string,
  options: CompileDocMarkdownUpdateFileOptions
): Promise<CompileDocMarkdownResult> {
  const { fs, path } = await loadNodeFsAndPath();
  const absFile = path.resolve(filePath);
  const source = String(await fs.readFile(absFile, 'utf8'));
  const assetRoot = options.assetRoot ? path.resolve(options.assetRoot) : path.dirname(absFile);
  return compileDocMarkdownUpdate(source, {
    ...options,
    assetResolver: buildFileAssetResolver(fs, path, assetRoot, options.assetResolver),
  });
}

export async function writeDocMarkdownExport(
  value: DocMarkdownReadResult & { readonly revision: number },
  options: WriteDocMarkdownExportOptions
): Promise<void> {
  const { fs, path } = await loadNodeFsAndPath();
  const parsed = parseDocMarkdownReadResult(value);
  if (typeof value.revision !== 'number' || !Number.isFinite(value.revision)) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_REVISION',
        message: 'writeDocMarkdownExport requires a finite numeric revision.',
      },
    ]);
  }
  if (!options || typeof options.markdownPath !== 'string' || !options.markdownPath.trim()) {
    throw new DocMarkdownCompileError([
      {
        severity: 'error',
        code: 'INVALID_EXPORT_PATH',
        message: 'WriteDocMarkdownExportOptions.markdownPath must be a non-empty string.',
      },
    ]);
  }

  for (const asset of parsed.assets) {
    if (asset.encoding === 'reference') {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'UNRESOLVED_EXPORT_ASSET',
          message: `Asset "${asset.path}" still has encoding "reference"; call resolveDocMarkdownReadAssets before writing.`,
        },
      ]);
    }
  }

  const mdAbs = path.resolve(options.markdownPath);
  const outDir = path.dirname(mdAbs);
  const stagedWrites: Array<{ targetPath: string; content: string | Uint8Array }> = [
    { targetPath: mdAbs, content: parsed.markdown },
  ];

  if (options.sourceMapPath) {
    const smAbs = path.resolve(options.sourceMapPath);
    stagedWrites.push({
      targetPath: smAbs,
      content: JSON.stringify(
        {
          formatVersion: 1,
          unitId: parsed.unitId,
          revision: value.revision,
          sourceMap: parsed.sourceMap,
        },
        null,
        2
      ),
    });
  }

  for (const asset of parsed.assets) {
    const assetAbs = path.resolve(outDir, asset.path);
    const rel = path.relative(outDir, assetAbs);
    if (rel.startsWith('..') || path.isAbsolute(rel)) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'INVALID_ASSET_PATH',
          message: `Asset path "${asset.path}" escapes markdown output directory.`,
        },
      ]);
    }
    const payload =
      asset.encoding === 'base64' ? base64ToBytes(asset.data) : asset.data;
    stagedWrites.push({ targetPath: assetAbs, content: payload });
  }

  // Output names must remain distinct after NFC normalization and lowercasing
  const seenTargets = new Set<string>();
  for (const item of stagedWrites) {
    const key = item.targetPath.normalize('NFC').toLowerCase();
    if (seenTargets.has(key)) {
      throw new DocMarkdownCompileError([
        {
          severity: 'error',
          code: 'COLLIDING_OUTPUT_PATHS',
          message: `Colliding output file path after NFC/case normalization: "${item.targetPath}".`,
        },
      ]);
    }
    seenTargets.add(key);
  }

  const tempPairs: Array<{ tmpPath: string; targetPath: string }> = [];
  const token = generateRandomId(8);
  try {
    for (let i = 0; i < stagedWrites.length; i++) {
      const item = stagedWrites[i]!;
      await fs.mkdir(path.dirname(item.targetPath), { recursive: true });
      const tmpPath = `${item.targetPath}.stage-${token}-${i}.tmp`;
      if (typeof item.content === 'string') {
        await fs.writeFile(tmpPath, item.content, 'utf8');
      } else {
        await fs.writeFile(tmpPath, item.content);
      }
      tempPairs.push({ tmpPath, targetPath: item.targetPath });
    }
    for (const pair of tempPairs) {
      await fs.rename(pair.tmpPath, pair.targetPath);
    }
  } catch (err) {
    for (const pair of tempPairs) {
      try {
        await fs.rm(pair.tmpPath, { force: true });
      } catch {
        // ignore cleanup error
      }
    }
    throw err;
  }
}

void (undefined as unknown as IResourceHook);
