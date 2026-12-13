import {
  BorderStyleTypes,
  CellValueType,
  generateRandomId,
  type IBorderStyleData,
  type ICellData,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  LocaleType,
  type Nullable,
} from '@univerjs/core';
import {
  type ISheetCellNote,
  type ISheetConditionalRule,
  type ISheetDefinedName,
  type ISheetDiagonalHeaderConfig,
  type ISheetFilterCriterion,
  type ISheetFilterView,
  type ISheetFloatingChart,
  type ISheetFloatingShape,
  type ISheetImageResolvedPayload,
  type ISheetNamedFunction,
  type ISheetOutlineGroup,
  type ISheetPivotConfig,
  type ISheetPivotProvenance,
  type ISheetPrintConfig,
  type ISheetPrintMargins,
  type ISheetSlicerConfig,
  type ISheetSparklineConfig,
  type ISheetTimelineConfig,
  type SheetConditionalIconSetType,
  type SheetFloatingChartType,
  type SheetFloatingShapeType,
  type SheetPrintPaperSize,
  YUDAO_SHEETS_CHARTS,
  YUDAO_SHEETS_FILTER_VIEWS,
  YUDAO_SHEETS_NAMED_FUNCTIONS,
  YUDAO_SHEETS_OUTLINES,
  YUDAO_SHEETS_PIVOTS,
  YUDAO_SHEETS_SHAPES,
  YUDAO_SHEETS_SLICERS,
  YUDAO_SHEETS_SPARKLINES,
  YUDAO_SHEETS_TIMELINES,
} from '../types/sheet-report';
import {
  anchorCellToSheetPx,
  buildXlsxChartAnchorXml,
  buildXlsxChartPartXmlWithResult,
  formatQualifiedRangeRef,
  type IXlsxChartParseWarning,
  NATIVE_XLSX_CHART_TYPES,
  parseQualifiedRangeRef,
  parseXlsxChartPart,
  parseXlsxThemeColors,
  readXlsxAnchorCell,
  sheetPxToAnchorCell,
  XLSX_CHART_CONTENT_TYPE,
  XLSX_CHART_REL_TYPE,
} from './xlsx-chart-ooxml';
import {
  decryptXlsxBytes,
  encryptXlsxBytes,
  isEncryptedXlsxBytes,
  XlsxExportError,
  type XlsxExportErrorCode,
} from './xlsx-encryption';
import {
  buildXlsxPivotParts,
  parseXlsxPivotParts,
  XLSX_PIVOT_CACHE_DEF_CONTENT_TYPE,
  XLSX_PIVOT_CACHE_DEF_REL_TYPE,
  XLSX_PIVOT_CACHE_RECORDS_CONTENT_TYPE,
  XLSX_PIVOT_TABLE_CONTENT_TYPE,
  XLSX_PIVOT_TABLE_REL_TYPE,
} from './xlsx-pivot-ooxml';
import {
  decodeDataUriImageSync,
  renderBarcodeOrQrToPngBytes,
  renderIndustrialBarcodeSvg,
  renderQrCodeSvg,
  renderRichCellVisualToPngBytes,
  renderSheetRichCellHtml,
} from '../utils/sheet-barcode-encoder';
import {
  evaluateWorksheetConditionalVisuals,
  renderConditionalIconSvg,
} from '../utils/sheet-conditional-and-views';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  colIndexToLetter,
  compileWorkbookWithDataset,
  evaluateBasicSheetFormulas,
  letterToColIndex,
  parseA1Range,
} from '../utils/sheet-dataset-engine';
import {
  buildOoxmlHeaderFooterString,
  evaluatePageScopedExpressionsOnPages,
  formatPrintHeaderFooterSlots,
  parseOoxmlHeaderFooterSlots,
  rowHasPageScopedExpression,
} from '../utils/sheet-page-and-conditions';
import { buildChartSheetWorksheetData } from '../utils/sheet-chart-engine';
import { buildPivotLinkedChart, formatCnMoney, getCellYudaoMeta } from '../utils/sheet-pro-analytics';

export type XlsxImportErrorCode =
  | 'INVALID_ZIP'
  | 'MISSING_WORKBOOK_XML'
  | 'DECOMPRESSION_UNSUPPORTED'
  | 'CORRUPT_ARCHIVE';

export class XlsxImportError extends Error {
  readonly code: XlsxImportErrorCode;

  constructor(code: XlsxImportErrorCode, message: string) {
    super(message);
    this.name = 'XlsxImportError';
    this.code = code;
  }
}

export {
  decryptXlsxBytes,
  encryptXlsxBytes,
  isEncryptedXlsxBytes,
  XlsxExportError,
  type XlsxExportErrorCode,
};

export interface IXlsxExportWarning {
  code: string;
  message: string;
  count: number;
  ref?: string;
}

export interface IXlsxExportReport {
  bytes: Uint8Array;
  warnings: IXlsxExportWarning[];
}

export interface IXlsxFidelityDeclaration {
  readonly supportedChartTypes: readonly SheetFloatingChartType[];
  readonly charts: readonly SheetFloatingChartType[];
  readonly supportedPrintFields: readonly string[];
  readonly supportedFormulaFeatures: readonly string[];
  readonly supportedColorModes: readonly string[];
  readonly knownLimitations: readonly string[];
}

export const XLSX_FIDELITY_DECLARATION: IXlsxFidelityDeclaration = Object.freeze({
  supportedChartTypes: NATIVE_XLSX_CHART_TYPES,
  charts: NATIVE_XLSX_CHART_TYPES,
  supportedPrintFields: Object.freeze([
    'paperSize',
    'paperOrientation',
    'orientation',
    'scaleMode',
    'scale',
    'fitToWidth',
    'fitToHeight',
    'margins',
    'pageMargins',
    'horizontalCentered',
    'verticalCentered',
    'showGridlines',
    'headings',
    'showRowColHeaders',
    'printArea',
    'repeatHeaderRow',
    'repeatHeaderCol',
    'rowBreaks',
    'colBreaks',
    'headerLeft',
    'headerCenter',
    'headerRight',
    'footerLeft',
    'footerCenter',
    'footerRight',
    'bySheetId',
    'workbookDefaults',
  ]),
  supportedFormulaFeatures: Object.freeze([
    'standardFormulas',
    'sharedFormulas',
    'arrayFormulas',
    'crossSheetReferences',
    'definedNames',
    'cachedNumericValues',
    'cachedStringValues',
    'cachedBooleanValues',
    'cachedErrorValues',
  ]),
  supportedColorModes: Object.freeze([
    'srgbClr',
    'schemeClr',
    'prstClr',
    'sysClr',
    'lumMod',
    'lumOff',
    'tint',
    'shade',
  ]),
  knownLimitations: Object.freeze([
    '3D, stock, treemap, sunburst, funnel, and waterfall charts are not exported as native OOXML chart parts (reported as UNSUPPORTED_CHART).',
    'Non-worksheet external OLAP PivotTable caches without a <worksheetSource> are imported as static cell values (reported as UNSUPPORTED_PIVOT).',
    'Logarithmic/power trendlines and custom formula error bars in imported OOXML charts are reported as CHART_ELEMENT_DROPPED.',
    'VBA macro binaries, ActiveX controls, and external DDE links are not executed in browser mode.',
  ]),
});

export interface IXlsxImportWarning {
  code:
    | 'UNSUPPORTED_DRAWING_IMAGE'
    | 'UNSUPPORTED_CHART'
    | 'UNSUPPORTED_CONDITIONAL_FORMAT'
    | 'UNSUPPORTED_DATA_VALIDATION'
    | 'UNSUPPORTED_PIVOT'
    | 'CHART_THEME_COLOR_DROPPED'
    | 'CHART_ELEMENT_DROPPED';
  message: string;
  count?: number;
}

export interface IXlsxImportReport {
  workbookData: Partial<IWorkbookData>;
  warnings: IXlsxImportWarning[];
}

export interface IWorkbookExportCapabilitiesReport {
  drawingImageCount: number;
  chartCount: number;
  nativeChartCount: number;
  unsupportedChartCount: number;
  skippedChartCount: number;
  conditionalFormatCount: number;
  dataValidationCount: number;
  formulaCount: number;
  snapshotByteSize: number;
  warnings: string[];
  structuredWarnings: IXlsxExportWarning[];
}

const EMU_PER_PIXEL = 9525;
const BASE64_ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

function bytesToBase64(bytes: Uint8Array): string {
  let out = '';
  const len = bytes.length;
  for (let i = 0; i < len; i += 3) {
    const b0 = bytes[i];
    const b1 = i + 1 < len ? bytes[i + 1] : 0;
    const b2 = i + 2 < len ? bytes[i + 2] : 0;
    const triplet = (b0 << 16) | (b1 << 8) | b2;
    out += BASE64_ALPHABET[(triplet >>> 18) & 0x3f];
    out += BASE64_ALPHABET[(triplet >>> 12) & 0x3f];
    out += i + 1 < len ? BASE64_ALPHABET[(triplet >>> 6) & 0x3f] : '=';
    out += i + 2 < len ? BASE64_ALPHABET[triplet & 0x3f] : '=';
  }
  return out;
}

function base64ToBytes(b64: string): Uint8Array {
  const clean = b64.replace(/[^A-Za-z0-9+/=]/g, '');
  if (!clean) return new Uint8Array(0);
  const pad = clean.endsWith('==') ? 2 : clean.endsWith('=') ? 1 : 0;
  const outLen = Math.max(0, Math.floor((clean.length * 3) / 4) - pad);
  const out = new Uint8Array(outLen);
  const rev = new Int16Array(128).fill(-1);
  for (let i = 0; i < BASE64_ALPHABET.length; i++) {
    rev[BASE64_ALPHABET.charCodeAt(i)] = i;
  }
  let outIdx = 0;
  for (let i = 0; i < clean.length; i += 4) {
    const c0 = rev[clean.charCodeAt(i)] ?? 0;
    const c1 = rev[clean.charCodeAt(i + 1)] ?? 0;
    const c2 = clean[i + 2] === '=' ? 0 : (rev[clean.charCodeAt(i + 2)] ?? 0);
    const c3 = clean[i + 3] === '=' ? 0 : (rev[clean.charCodeAt(i + 3)] ?? 0);
    const triplet = (c0 << 18) | (c1 << 12) | (c2 << 6) | c3;
    if (outIdx < outLen) out[outIdx++] = (triplet >>> 16) & 0xff;
    if (outIdx < outLen) out[outIdx++] = (triplet >>> 8) & 0xff;
    if (outIdx < outLen) out[outIdx++] = triplet & 0xff;
  }
  return out;
}

/** Template charts carried by a snapshot (`__templateMetadata.charts`, `YUDAO_SHEETS_CHARTS`, or standalone `sheet.custom.chartConfig`) */
function collectTemplateCharts(
  snapshot: Partial<IWorkbookData> | null | undefined
): ISheetFloatingChart[] {
  const out: ISheetFloatingChart[] = [];
  const seen = new Set<string>();
  const pushList = (list: unknown) => {
    if (!Array.isArray(list)) return;
    for (const item of list as ISheetFloatingChart[]) {
      if (!item || typeof item !== 'object') continue;
      const key =
        item.id ||
        `${item.sheetId ?? ''}:${item.chartType ?? ''}:${item.categoryRange ?? ''}:${item.valueRange ?? ''}`;
      if (seen.has(key)) continue;
      seen.add(key);
      out.push(item);
    }
  };

  const direct = (snapshot as Record<string, any> | null | undefined)?.__templateMetadata?.charts;
  pushList(direct);

  const chartsRes = snapshot?.resources?.find((r) => r?.name === YUDAO_SHEETS_CHARTS);
  if (chartsRes?.data) {
    try {
      pushList(JSON.parse(chartsRes.data));
    } catch {
      // Ignore malformed resource JSON
    }
  }

  const res = snapshot?.resources?.find(
    (r) =>
      r?.name === 'SHEET_TEMPLATE_METADATA_PLUGIN' ||
      r?.name === 'YUDAO_SHEET_TEMPLATE_META' ||
      r?.name === 'YUDAO_SHEETS_TEMPLATE_RESOURCE'
  );
  if (res?.data) {
    try {
      pushList(JSON.parse(res.data)?.charts);
    } catch {
      // Ignore malformed resource JSON
    }
  }

  for (const [sid, sh] of Object.entries(snapshot?.sheets ?? {})) {
    const customObj = (sh?.custom ?? {}) as Record<string, any>;
    if (customObj.isChartSheet === true && customObj.chartConfig) {
      const cfg = customObj.chartConfig as ISheetFloatingChart;
      pushList([
        {
          ...cfg,
          id: String(customObj.chartId || cfg.id || `chart_${sid}`),
          sheetId: sid,
          sourceSheetId: String(customObj.sourceSheetId || cfg.sourceSheetId || ''),
          isChartSheet: true,
        },
      ]);
    }
  }

  return out;
}

function findWorksheetInWorkbook(
  workbook: Partial<IWorkbookData> | null | undefined,
  idOrName: string | undefined
): Partial<IWorksheetData> | undefined {
  if (!workbook?.sheets || !idOrName) return undefined;
  if (workbook.sheets[idOrName]) return workbook.sheets[idOrName];
  return Object.values(workbook.sheets).find((sh) => sh?.id === idOrName || sh?.name === idOrName);
}

function recordExportWarning(
  list: IXlsxExportWarning[],
  entry: { code: string; message: string; count?: number; ref?: string }
): void {
  const addCount = entry.count ?? 1;
  const existing = list.find((w) => w.code === entry.code && w.ref === entry.ref);
  if (existing) {
    existing.count += addCount;
    return;
  }
  list.push({
    code: entry.code,
    message: entry.message,
    count: addCount,
    ...(entry.ref !== undefined ? { ref: entry.ref } : {}),
  });
}

function isUniverChartDrawingItem(item: Record<string, any> | null | undefined): boolean {
  if (!item || typeof item !== 'object') return false;
  if (item.chart || item.chartOptions || item.drawingType === 'chart' || item.drawingType === 2) {
    return true;
  }
  if (item.drawingType === 8) {
    const compKey = String(item.componentKey ?? '').toLowerCase();
    if (compKey.includes('chart')) return true;
    const d = item.data;
    if (d && typeof d === 'object') {
      if (d.chart || d.chartOptions || d.chartType || d.chartId || d.series) return true;
    } else if (typeof d === 'string' && /"chart(?:Type|Id|Options)?"/i.test(d)) {
      return true;
    }
  }
  return false;
}

/**
 * Pre-export capability scanner for host UI menus (e.g. "服务端处理 / 浏览器处理" selector).
 * Browser XLSX exporter natively supports floating images, conditional formatting, data validations and
 * common template charts; chart drawings and other chart types emit a browser export degradation warning.
 */
export function inspectWorkbookExportCapabilities(
  snapshot: Partial<IWorkbookData> | null | undefined
): IWorkbookExportCapabilitiesReport {
  let drawingImageCount = 0;
  let drawingChartCount = 0;
  let nativeChartCount = 0;
  let pureUnsupportedChartCount = 0;
  let skippedChartCount = 0;
  let conditionalFormatCount = 0;
  let dataValidationCount = 0;
  let formulaCount = 0;

  for (const res of snapshot?.resources ?? []) {
    if (!res?.data) continue;
    try {
      const parsed = JSON.parse(res.data);
      if (res.name === 'SHEET_DRAWING_PLUGIN' && parsed && typeof parsed === 'object') {
        for (const sheetDrawings of Object.values(parsed as Record<string, any>)) {
          const dataMap = sheetDrawings?.data ?? sheetDrawings;
          if (dataMap && typeof dataMap === 'object') {
            for (const item of Object.values(dataMap as Record<string, any>)) {
              if (isUniverChartDrawingItem(item)) {
                drawingChartCount++;
              } else if (item && typeof item === 'object' && item.drawingType !== 8) {
                drawingImageCount++;
              }
            }
          }
        }
      } else if (res.name.includes('CONDITIONAL_FORMATTING') && parsed && typeof parsed === 'object') {
        for (const arr of Object.values(parsed as Record<string, unknown>)) {
          if (Array.isArray(arr)) conditionalFormatCount += arr.length;
        }
      } else if (res.name.includes('DATA_VALIDATION') && parsed && typeof parsed === 'object') {
        for (const arr of Object.values(parsed as Record<string, unknown>)) {
          if (Array.isArray(arr)) dataValidationCount += arr.length;
        }
      }
    } catch {
      // Ignore malformed resource JSON
    }
  }

  for (const sheet of Object.values(snapshot?.sheets ?? {})) {
    for (const rowObj of Object.values(sheet?.cellData ?? {})) {
      for (const cell of Object.values((rowObj ?? {}) as Record<string, Nullable<ICellData>>)) {
        if (cell?.f || cell?.si) formulaCount++;
      }
    }
  }

  const structuredWarnings: IXlsxExportWarning[] = [];
  const orderedSids =
    snapshot?.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot?.sheets ?? {});
  const defaultSheet = orderedSids[0] ? snapshot?.sheets?.[orderedSids[0]] : undefined;

  for (const chart of collectTemplateCharts(snapshot)) {
    let ownerSheet = defaultSheet;
    if (chart?.sheetId) {
      ownerSheet = findWorksheetInWorkbook(snapshot, chart.sheetId);
      if (!ownerSheet) {
        skippedChartCount++;
        recordExportWarning(structuredWarnings, {
          code: 'CHART_REF_SHEET_MISSING',
          message: `图表挂载的工作表 "${chart.sheetId}" 不存在`,
          ref: chart.sheetId,
        });
        continue;
      }
    }
    const buildRes = buildXlsxChartPartXmlWithResult(
      chart,
      ownerSheet ?? {},
      snapshot ?? {}
    );
    if (buildRes.ok) {
      nativeChartCount++;
    } else if (buildRes.reason.code === 'UNSUPPORTED_CHART') {
      pureUnsupportedChartCount++;
    } else {
      skippedChartCount++;
      recordExportWarning(structuredWarnings, {
        code: buildRes.reason.code,
        message: buildRes.reason.message,
        ref: buildRes.reason.ref,
      });
    }
  }

  const totalUnsupportedTypeCount = drawingChartCount + pureUnsupportedChartCount;
  if (totalUnsupportedTypeCount > 0) {
    structuredWarnings.unshift({
      code: 'UNSUPPORTED_CHART',
      message: `图表 ${totalUnsupportedTypeCount} 项在浏览器端导出将忽略`,
      count: totalUnsupportedTypeCount,
    });
  }

  const unsupportedChartCount = totalUnsupportedTypeCount + skippedChartCount;
  const chartCount = unsupportedChartCount;

  const normalizedPrint = normalizeWorkbookPrintConfig(snapshot);
  for (const pw of normalizedPrint.warnings) {
    recordExportWarning(structuredWarnings, pw);
  }

  const warnings = structuredWarnings.map((w) => w.message);

  let snapshotByteSize = 0;
  try {
    snapshotByteSize = new TextEncoder().encode(JSON.stringify(snapshot ?? {})).byteLength;
  } catch {
    snapshotByteSize = 0;
  }

  return {
    drawingImageCount,
    chartCount,
    nativeChartCount,
    unsupportedChartCount,
    skippedChartCount,
    conditionalFormatCount,
    dataValidationCount,
    formulaCount,
    snapshotByteSize,
    warnings,
    structuredWarnings,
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

function shiftSharedFormulaBody(formulaBody: string, dRow: number, dCol: number): string {
  if (!formulaBody || (dRow === 0 && dCol === 0)) return formulaBody;
  return formulaBody
    .split(/("(?:""|[^"])*")/g)
    .map((segment, idx) => {
      if (idx % 2 === 1) return segment;
      return segment.replace(
        /(^|[^A-Za-z0-9_.$!])((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fa5]+)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?!\s*\()/g,
        (full, prefix: string, sheetPart: string | undefined, colDollar: string, colStr: string, rowDollar: string, rowStr: string) => {
          const rawColIdx = letterToColIndex(colStr.toUpperCase());
          if (rawColIdx < 0 || rawColIdx > 16383) return full;
          const nextCol = colDollar ? colStr : colIndexToLetter(Math.max(0, rawColIdx + dCol));
          const nextRow = rowDollar ? rowStr : String(Math.max(1, Number(rowStr) + dRow));
          return `${prefix}${sheetPart ?? ''}${colDollar}${nextCol}${rowDollar}${nextRow}`;
        }
      );
    })
    .join('');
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

function packStoreZip(files: Array<{ name: string; content: string | Uint8Array }>): Uint8Array {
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

  const out = new Uint8Array(localTotal + centralTotal + 22);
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

  const cdStart = pos;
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
  view.setUint32(pos + 16, cdStart, true);
  view.setUint16(pos + 20, 0, true);

  return out;
}

function resolveCellStyle(
  cell: Nullable<ICellData>,
  stylesMap: Record<string, Nullable<IStyleData>>
): Nullable<IStyleData> {
  if (!cell?.s) return null;
  if (typeof cell.s === 'string') {
    return stylesMap[cell.s] ?? null;
  }
  return cell.s;
}

function toArgbHex(rgb?: Nullable<string>): string | null {
  if (!rgb) return null;
  const clean = rgb.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) {
    return `FF${clean.toUpperCase()}`;
  }
  if (/^[0-9a-fA-F]{8}$/.test(clean)) {
    return clean.toUpperCase();
  }
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return `FF${clean
      .split('')
      .map((c) => c + c)
      .join('')
      .toUpperCase()}`;
  }
  return null;
}

function mapBorderStyleToOoxml(style?: BorderStyleTypes): string {
  switch (style) {
    case BorderStyleTypes.NONE:
      return 'none';
    case BorderStyleTypes.HAIR:
      return 'hair';
    case BorderStyleTypes.DOTTED:
      return 'dotted';
    case BorderStyleTypes.DASHED:
      return 'dashed';
    case BorderStyleTypes.DASH_DOT:
      return 'dashDot';
    case BorderStyleTypes.DASH_DOT_DOT:
      return 'dashDotDot';
    case BorderStyleTypes.DOUBLE:
      return 'double';
    case BorderStyleTypes.MEDIUM:
      return 'medium';
    case BorderStyleTypes.MEDIUM_DASHED:
      return 'mediumDashed';
    case BorderStyleTypes.MEDIUM_DASH_DOT:
      return 'mediumDashDot';
    case BorderStyleTypes.MEDIUM_DASH_DOT_DOT:
      return 'mediumDashDotDot';
    case BorderStyleTypes.SLANT_DASH_DOT:
      return 'slantDashDot';
    case BorderStyleTypes.THICK:
      return 'thick';
    case BorderStyleTypes.THIN:
    default:
      return 'thin';
  }
}

function mapOoxmlToBorderStyle(ooxmlStyle?: string): BorderStyleTypes {
  switch (ooxmlStyle) {
    case 'medium':
      return BorderStyleTypes.MEDIUM;
    case 'thick':
      return BorderStyleTypes.THICK;
    case 'double':
      return BorderStyleTypes.DOUBLE;
    case 'dashed':
      return BorderStyleTypes.DASHED;
    case 'dotted':
      return BorderStyleTypes.DOTTED;
    case 'hair':
      return BorderStyleTypes.HAIR;
    case 'dashDot':
      return BorderStyleTypes.DASH_DOT;
    case 'dashDotDot':
      return BorderStyleTypes.DASH_DOT_DOT;
    case 'mediumDashed':
      return BorderStyleTypes.MEDIUM_DASHED;
    default:
      return BorderStyleTypes.THIN;
  }
}

function buildBorderEdgeXml(tagName: string, edge?: Nullable<IBorderStyleData>): string {
  if (!edge || edge.s === BorderStyleTypes.NONE) return `<${tagName}/>`;
  const ooxmlStyle = mapBorderStyleToOoxml(edge.s);
  const argb = toArgbHex(edge.cl?.rgb) || 'FF000000';
  return `<${tagName} style="${ooxmlStyle}"><color rgb="${argb}"/></${tagName}>`;
}

function rangesToSqref(ranges?: IRange[], fallbackSqref?: string): string {
  if (Array.isArray(ranges) && ranges.length > 0) {
    return ranges
      .map((r) => {
        const startRef = cellCoordsToA1(r.startRow, r.startColumn);
        const endRef = cellCoordsToA1(r.endRow, r.endColumn);
        return startRef === endRef ? startRef : `${startRef}:${endRef}`;
      })
      .join(' ');
  }
  return fallbackSqref?.trim() ?? '';
}

function sqrefToRanges(sqref: string): IRange[] {
  const ranges: IRange[] = [];
  for (const part of sqref.trim().split(/\s+/)) {
    if (!part) continue;
    const parsed = parseA1Range(part);
    if (parsed) ranges.push(parsed);
  }
  return ranges;
}

function normalizeOoxmlOperator(op?: string): string | undefined {
  switch (op) {
    case 'between':
    case 'notBetween':
    case 'equal':
    case 'notEqual':
    case 'greaterThan':
    case 'lessThan':
    case 'greaterThanOrEqual':
    case 'lessThanOrEqual':
      return op;
    case 'gt':
      return 'greaterThan';
    case 'lt':
      return 'lessThan';
    case 'gte':
      return 'greaterThanOrEqual';
    case 'lte':
      return 'lessThanOrEqual';
    case 'eq':
      return 'equal';
    case 'neq':
      return 'notEqual';
    default:
      return undefined;
  }
}

function mapErrorStyleToOoxml(style?: unknown): string | undefined {
  if (style === 'stop' || style === 1) return 'stop';
  if (style === 'warning' || style === 2) return 'warning';
  if (style === 'information' || style === 'info' || style === 3) return 'information';
  return undefined;
}

function resolveZipRelativePath(baseFilePath: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const baseParts = baseFilePath.split('/');
  baseParts.pop(); // remove filename
  for (const seg of target.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') baseParts.pop();
    else baseParts.push(seg);
  }
  return baseParts.join('/');
}

function getRelsPathForPart(partPath: string): string {
  const idx = partPath.lastIndexOf('/');
  if (idx < 0) return `_rels/${partPath}.rels`;
  return `${partPath.slice(0, idx)}/_rels/${partPath.slice(idx + 1)}.rels`;
}

export interface IXlsxExportOptions {
  maxRowsPerSheet?: number;
  repeatHeaderRow?: number | null;
  printConfig?: Partial<ISheetPrintConfig>;
  resolvedImages?: Map<string, ISheetImageResolvedPayload>;
  charts?: ISheetFloatingChart[];
  outlines?: ISheetOutlineGroup[];
  shapes?: ISheetFloatingShape[];
  pivots?: ISheetPivotConfig[];
  sparklines?: Record<string, ISheetSparklineConfig[]>;
  strict?: boolean;
  strictCharts?: boolean;
  warningsOut?: IXlsxExportWarning[];
  /** Optional password to encrypt the exported `.xlsx` bytes via PBKDF2-HMAC-SHA256 + AES-256-CTR + HMAC-SHA256 */
  password?: string;
}

export interface IXlsxImportOptions {
  workbookName?: string;
  /** Password required when opening an encrypted `.xlsx` workbook */
  password?: string;
}

const KNOWN_XLSX_EXPORT_OPTION_KEYS = new Set<string>([
  'maxRowsPerSheet',
  'repeatHeaderRow',
  'printConfig',
  'resolvedImages',
  'charts',
  'outlines',
  'shapes',
  'pivots',
  'sparklines',
  'strict',
  'strictCharts',
  'warningsOut',
  'password',
]);

const ARRAY_XLSX_EXPORT_OPTION_KEYS = new Set<string>([
  'warningsOut',
  'charts',
  'outlines',
  'shapes',
  'pivots',
]);

function resolveExportDataAndOptions(
  dataOrOptions?: Record<string, unknown> | IXlsxExportOptions,
  maybeOptions?: IXlsxExportOptions
): { data?: Record<string, unknown>; options?: IXlsxExportOptions } {
  if (maybeOptions !== undefined) {
    return {
      data: dataOrOptions as Record<string, unknown> | undefined,
      options: maybeOptions,
    };
  }
  if (!dataOrOptions || typeof dataOrOptions !== 'object') {
    return {};
  }
  const keys = Object.keys(dataOrOptions);
  if (
    keys.length > 0 &&
    keys.every((k) => KNOWN_XLSX_EXPORT_OPTION_KEYS.has(k)) &&
    !keys.some(
      (k) =>
        Array.isArray((dataOrOptions as Record<string, unknown>)[k]) &&
        !ARRAY_XLSX_EXPORT_OPTION_KEYS.has(k)
    )
  ) {
    return { options: dataOrOptions as IXlsxExportOptions };
  }
  return { data: dataOrOptions as Record<string, unknown> };
}

const EXCEL_FORMULA_ERROR_STRINGS = new Set<string>([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
  '#CALC!',
  '#SPILL!',
]);

const PAPER_SIZE_TO_OOXML_CODE: Record<SheetPrintPaperSize, number> = {
  Letter: 1,
  Legal: 5,
  A3: 8,
  A4: 9,
  A5: 11,
  B5: 13,
};

const OOXML_CODE_TO_PAPER_SIZE: Record<number, SheetPrintPaperSize> = {
  1: 'Letter',
  5: 'Legal',
  8: 'A3',
  9: 'A4',
  11: 'A5',
  13: 'B5',
};

function cleanFloat12(n: number): number {
  return Number(n.toPrecision(12));
}

function toInchesFromMargin(val: number | undefined, unit: 'mm' | 'in' | 'px', fallbackIn: number): number {
  if (typeof val !== 'number' || !Number.isFinite(val)) return fallbackIn;
  if (unit === 'in') return cleanFloat12(val);
  if (unit === 'px') return cleanFloat12(val / 96);
  return cleanFloat12(val / 25.4);
}

function buildOoxmlPageMarginsXml(cfg: Partial<ISheetPrintConfig>): string {
  const m = cfg.margins;
  const pm = cfg.pageMargins;
  if (!m && !pm) return '';

  // Prefer `margins` unless only `pageMargins` is supplied or `margins` matches `pageMargins`
  let src: ISheetPrintMargins;
  let unit: 'mm' | 'in' | 'px';
  if (m && !pm) {
    src = m;
    unit = m.unit ?? cfg.marginUnit ?? 'mm';
  } else if (pm && !m) {
    src = pm;
    unit = pm.unit ?? 'in';
  } else {
    // Both exist: check if `m` was customized away from `pm`
    const pmUnit = pm!.unit ?? 'in';
    const mUnit = m!.unit ?? cfg.marginUnit ?? 'mm';
    const pmLeftIn = toInchesFromMargin(pm!.left, pmUnit, 0.7);
    const mLeftIn = toInchesFromMargin(m!.left, mUnit, 0.7);
    if (Math.abs(pmLeftIn - mLeftIn) > 1e-6) {
      src = m!;
      unit = mUnit;
    } else {
      src = pm!;
      unit = pmUnit;
    }
  }

  const left = toInchesFromMargin(src.left, unit, 0.7);
  const right = toInchesFromMargin(src.right, unit, 0.7);
  const top = toInchesFromMargin(src.top, unit, 0.75);
  const bottom = toInchesFromMargin(src.bottom, unit, 0.75);
  const header = toInchesFromMargin(src.header, unit, 0.3);
  const footer = toInchesFromMargin(src.footer, unit, 0.3);
  return `<pageMargins left="${left}" right="${right}" top="${top}" bottom="${bottom}" header="${header}" footer="${footer}"/>`;
}

export const PRINT_CONFIG_CONFLICT_WARNING_CODE = 'PRINT_CONFIG_CONFLICT' as const;

export interface INormalizedWorkbookPrintConfig {
  /** Normalized effective per-worksheet print configuration keyed by worksheet `id` */
  bySheetId: Record<string, Partial<ISheetPrintConfig>>;
  /** Explicit workbook-level defaults (only populated when `workbookDefaults` was explicitly set) */
  workbookDefaults?: Partial<ISheetPrintConfig>;
  /** True when normalized from a legacy snapshot containing only a root workbook-level `printConfig` */
  migratedFromLegacyWorkbookConfig: boolean;
  /** Structured conflict warnings (`code: 'PRINT_CONFIG_CONFLICT'`) when multiple snapshot sources disagree */
  warnings: IXlsxExportWarning[];
}

const PRINT_CONTAINER_META_KEYS = new Set(['bySheetId', 'workbookDefaults', 'printConfig']);

function stripPrintMetaFields(raw: unknown): Partial<ISheetPrintConfig> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return {};
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(raw as Record<string, unknown>)) {
    if (PRINT_CONTAINER_META_KEYS.has(k) || v === undefined) continue;
    out[k] = v;
  }
  return out as Partial<ISheetPrintConfig>;
}

interface IExtractedPrintContainer {
  label: string;
  rootFields: Partial<ISheetPrintConfig>;
  bySheetId?: Record<string, Partial<ISheetPrintConfig>>;
  workbookDefaults?: Partial<ISheetPrintConfig>;
}

function extractPrintContainer(label: string, raw: unknown): IExtractedPrintContainer | null {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const obj = raw as Record<string, unknown>;
  const innerPrint =
    obj.printConfig && typeof obj.printConfig === 'object' && !Array.isArray(obj.printConfig)
      ? (obj.printConfig as Record<string, unknown>)
      : null;

  const rootFields: Partial<ISheetPrintConfig> = {
    ...(innerPrint ? stripPrintMetaFields(innerPrint) : {}),
    ...stripPrintMetaFields(obj),
  };

  const rawBySheet =
    (obj.bySheetId && typeof obj.bySheetId === 'object' && !Array.isArray(obj.bySheetId)
      ? (obj.bySheetId as Record<string, unknown>)
      : undefined) ??
    (innerPrint?.bySheetId &&
    typeof innerPrint.bySheetId === 'object' &&
    !Array.isArray(innerPrint.bySheetId)
      ? (innerPrint.bySheetId as Record<string, unknown>)
      : undefined);

  let bySheetId: Record<string, Partial<ISheetPrintConfig>> | undefined;
  if (rawBySheet !== undefined) {
    bySheetId = {};
    for (const [sid, val] of Object.entries(rawBySheet)) {
      if (val && typeof val === 'object' && !Array.isArray(val)) {
        bySheetId[sid] = stripPrintMetaFields(val);
      }
    }
  }

  const rawDefaults =
    (obj.workbookDefaults &&
    typeof obj.workbookDefaults === 'object' &&
    !Array.isArray(obj.workbookDefaults)
      ? obj.workbookDefaults
      : undefined) ??
    (innerPrint?.workbookDefaults &&
    typeof innerPrint.workbookDefaults === 'object' &&
    !Array.isArray(innerPrint.workbookDefaults)
      ? innerPrint.workbookDefaults
      : undefined);

  const workbookDefaults =
    rawDefaults !== undefined ? stripPrintMetaFields(rawDefaults) : undefined;

  if (
    Object.keys(rootFields).length === 0 &&
    bySheetId === undefined &&
    workbookDefaults === undefined
  ) {
    return null;
  }

  return { label, rootFields, bySheetId, workbookDefaults };
}

function extractEffectiveOrientation(
  cfg: Partial<ISheetPrintConfig> | undefined
): 'portrait' | 'landscape' | undefined {
  if (!cfg) return undefined;
  if (cfg.orientation === 'portrait' || cfg.orientation === 'landscape') return cfg.orientation;
  if (cfg.paperOrientation === 'portrait' || cfg.paperOrientation === 'A4_PORTRAIT') {
    return 'portrait';
  }
  if (
    cfg.paperOrientation === 'landscape' ||
    cfg.paperOrientation === 'A4_LANDSCAPE' ||
    cfg.paperOrientation === 'A3_LANDSCAPE'
  ) {
    return 'landscape';
  }
  return undefined;
}

function canonicalizePrintFieldValue(val: unknown): string {
  if (val === null) return 'null';
  if (typeof val !== 'object') return JSON.stringify(val);
  if (Array.isArray(val)) return `[${val.map(canonicalizePrintFieldValue).join(',')}]`;
  const entries = Object.entries(val as Record<string, unknown>)
    .filter(([, v]) => v !== undefined)
    .sort(([a], [b]) => a.localeCompare(b));
  return `{${entries.map(([k, v]) => `${JSON.stringify(k)}:${canonicalizePrintFieldValue(v)}`).join(',')}}`;
}

function arePrintFieldValuesEqual(_key: string, a: unknown, b: unknown): boolean {
  if (a === b) return true;
  return canonicalizePrintFieldValue(a) === canonicalizePrintFieldValue(b);
}

function applyPrintConfigLayer(
  target: Partial<ISheetPrintConfig>,
  layer: Partial<ISheetPrintConfig> | undefined
): void {
  if (!layer) return;
  for (const [key, val] of Object.entries(layer)) {
    if (PRINT_CONTAINER_META_KEYS.has(key) || val === undefined) continue;
    (target as Record<string, unknown>)[key] = Array.isArray(val)
      ? [...val]
      : val && typeof val === 'object'
        ? { ...(val as Record<string, unknown>) }
        : val;

    if (key === 'repeatHeaderRow' && (val === null || val === 0) && layer.repeatHeaderRowRange === undefined) {
      target.repeatHeaderRowRange = null;
    } else if (
      key === 'repeatHeaderRowRange' &&
      (val === null || val === '') &&
      layer.repeatHeaderRow === undefined
    ) {
      target.repeatHeaderRow = null;
    } else if (key === 'headerCenter' && (val === null || val === '') && layer.headerTitle === undefined) {
      target.headerTitle = '';
    } else if (key === 'headerTitle' && (val === null || val === '') && layer.headerCenter === undefined) {
      target.headerCenter = '';
    } else if (key === 'margins' && val === null && layer.pageMargins === undefined) {
      target.pageMargins = null;
    } else if (key === 'pageMargins' && val === null && layer.margins === undefined) {
      target.margins = null;
    } else if (
      key === 'orientation' &&
      (val === 'portrait' || val === 'landscape') &&
      layer.paperOrientation === undefined
    ) {
      if (
        val === 'portrait' &&
        (target.paperOrientation === 'landscape' ||
          target.paperOrientation === 'A4_LANDSCAPE' ||
          target.paperOrientation === 'A3_LANDSCAPE')
      ) {
        target.paperOrientation =
          target.paperSize === 'A4' || target.paperOrientation === 'A4_LANDSCAPE'
            ? 'A4_PORTRAIT'
            : 'portrait';
      } else if (
        val === 'landscape' &&
        (target.paperOrientation === 'portrait' || target.paperOrientation === 'A4_PORTRAIT')
      ) {
        target.paperOrientation =
          target.paperSize === 'A3'
            ? 'A3_LANDSCAPE'
            : target.paperSize === 'A4' || target.paperOrientation === 'A4_PORTRAIT'
              ? 'A4_LANDSCAPE'
              : 'landscape';
      }
    } else if (key === 'paperOrientation' && val !== undefined && layer.orientation === undefined) {
      if (val === 'portrait' || val === 'A4_PORTRAIT') {
        target.orientation = 'portrait';
      } else if (val === 'landscape' || val === 'A4_LANDSCAPE' || val === 'A3_LANDSCAPE') {
        target.orientation = 'landscape';
      }
    } else if (
      key === 'scaleMode' &&
      val === 'actual' &&
      layer.fitToWidth === undefined &&
      layer.fitToHeight === undefined
    ) {
      delete target.fitToWidth;
      delete target.fitToHeight;
    }
  }
}

function detectConflictsAcrossPrintLayers(
  layersHighToLow: Array<{ label: string; cfg: Partial<ISheetPrintConfig> }>
): string[] {
  if (layersHighToLow.length < 2) return [];
  const conflictKeys = new Set<string>();
  const seenWinner = new Map<string, unknown>();

  for (const { cfg } of layersHighToLow) {
    for (const [k, v] of Object.entries(cfg)) {
      if (PRINT_CONTAINER_META_KEYS.has(k) || v === undefined) continue;
      if (!seenWinner.has(k)) {
        seenWinner.set(k, v);
      } else if (!arePrintFieldValuesEqual(k, seenWinner.get(k), v)) {
        conflictKeys.add(k);
      }
    }
  }

  let winnerOrient: 'portrait' | 'landscape' | undefined;
  for (const { cfg } of layersHighToLow) {
    const orient = extractEffectiveOrientation(cfg);
    if (!orient) continue;
    if (!winnerOrient) {
      winnerOrient = orient;
    } else if (orient !== winnerOrient) {
      conflictKeys.add('orientation');
    }
  }

  return Array.from(conflictKeys);
}

/**
 * Normalizes multi-source print settings on a workbook snapshot into isolated per-worksheet configurations.
 *
 * Precedence (highest -> lowest):
 * 1. Runtime call override `options?.printConfig` (`bySheetId[sid]` > scalar fields)
 * 2. `snapshot.sheets[sid].custom.printConfig`
 * 3. `snapshot.__templateMetadata.printConfig` (then `snapshot.printConfig` / `SHEET_TEMPLATE_METADATA_PLUGIN`)
 * 4. `snapshot.resources[YUDAO_SHEETS_PRINT_CONFIG]`
 * 5. Explicit `workbookDefaults` (inherited only when explicitly set, or migrated from a legacy workbook-only snapshot)
 */
export function normalizeWorkbookPrintConfig(
  snapshot: Partial<IWorkbookData> | null | undefined,
  options?: { printConfig?: Partial<ISheetPrintConfig> }
): INormalizedWorkbookPrintConfig {
  const warnings: IXlsxExportWarning[] = [];
  if (!snapshot || typeof snapshot !== 'object') {
    return {
      bySheetId: {},
      migratedFromLegacyWorkbookConfig: false,
      warnings,
    };
  }

  const snapshotAny = snapshot as Record<string, any>;
  const sheetIds =
    Array.isArray(snapshot.sheetOrder) && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder.filter((sid) => Boolean(sid))
      : Object.keys(snapshot.sheets ?? {});

  let resTemplatePrintRaw: unknown;
  let resPrintConfigRaw: unknown;
  for (const res of snapshot.resources ?? []) {
    if (!res?.data) continue;
    try {
      const parsed = JSON.parse(res.data);
      if (!parsed || typeof parsed !== 'object') continue;
      if (
        res.name === 'SHEET_TEMPLATE_METADATA_PLUGIN' ||
        res.name === 'YUDAO_SHEET_TEMPLATE_META' ||
        res.name === 'YUDAO_SHEETS_TEMPLATE_RESOURCE'
      ) {
        resTemplatePrintRaw = (parsed as Record<string, unknown>).printConfig;
      } else if (res.name === 'YUDAO_SHEETS_PRINT_CONFIG') {
        resPrintConfigRaw = parsed;
      }
    } catch {
      // Ignore malformed resource JSON
    }
  }

  const containersHighToLow: IExtractedPrintContainer[] = [
    extractPrintContainer('__templateMetadata.printConfig', snapshotAny.__templateMetadata?.printConfig),
    extractPrintContainer('snapshot.printConfig', snapshotAny.printConfig),
    extractPrintContainer('resources[SHEET_TEMPLATE_METADATA_PLUGIN].printConfig', resTemplatePrintRaw),
    extractPrintContainer('resources[YUDAO_SHEETS_PRINT_CONFIG]', resPrintConfigRaw),
  ].filter((c): c is IExtractedPrintContainer => c !== null);

  const sheetCustomBySid: Record<string, Partial<ISheetPrintConfig>> = {};
  let hasAnySheetCustom = false;
  for (const sid of sheetIds) {
    const rawCustom = (snapshot.sheets?.[sid]?.custom as Record<string, unknown> | undefined)
      ?.printConfig;
    const stripped = stripPrintMetaFields(rawCustom);
    if (Object.keys(stripped).length > 0) {
      sheetCustomBySid[sid] = stripped;
      hasAnySheetCustom = true;
    }
  }

  const hasAnyPerSheetOrExplicitDefault =
    hasAnySheetCustom ||
    containersHighToLow.some((c) => c.bySheetId !== undefined || c.workbookDefaults !== undefined);

  const migratedFromLegacyWorkbookConfig =
    !hasAnyPerSheetOrExplicitDefault &&
    containersHighToLow.some((c) => Object.keys(c.rootFields).length > 0);

  // Resolve explicit `workbookDefaults` (lowest -> highest among snapshot containers, then runtime options)
  const wbDefaultLayersHighToLow = containersHighToLow
    .filter((c) => c.workbookDefaults && Object.keys(c.workbookDefaults).length > 0)
    .map((c) => ({ label: `${c.label}.workbookDefaults`, cfg: c.workbookDefaults! }));

  const defaultConflicts = detectConflictsAcrossPrintLayers(wbDefaultLayersHighToLow);
  if (defaultConflicts.length > 0) {
    recordExportWarning(warnings, {
      code: PRINT_CONFIG_CONFLICT_WARNING_CODE,
      ref: 'workbookDefaults',
      count: defaultConflicts.length,
      message: `工作簿默认打印配置（workbookDefaults）在多处存储间存在冲突字段（${defaultConflicts.join(', ')}），已按优先级 __templateMetadata.printConfig > resources[YUDAO_SHEETS_PRINT_CONFIG] 取值`,
    });
  }

  const optContainer = extractPrintContainer('options.printConfig', options?.printConfig);
  const resolvedWorkbookDefaults: Partial<ISheetPrintConfig> = {};
  for (let i = wbDefaultLayersHighToLow.length - 1; i >= 0; i--) {
    applyPrintConfigLayer(resolvedWorkbookDefaults, wbDefaultLayersHighToLow[i].cfg);
  }
  if (optContainer?.workbookDefaults) {
    applyPrintConfigLayer(resolvedWorkbookDefaults, optContainer.workbookDefaults);
  }
  const hasExplicitWorkbookDefaults = Object.keys(resolvedWorkbookDefaults).length > 0;

  // Check for ambiguous unscoped root fields on multi-sheet workbooks when sheet[0] has no custom printConfig
  const firstSid = sheetIds[0];
  const firstSheetHasCustom = Boolean(firstSid && sheetCustomBySid[firstSid]);
  if (sheetIds.length > 1 && hasAnyPerSheetOrExplicitDefault && !firstSheetHasCustom) {
    for (const c of containersHighToLow) {
      if (c.bySheetId === undefined && Object.keys(c.rootFields).length > 0) {
        const keys = Object.keys(c.rootFields);
        recordExportWarning(warnings, {
          code: PRINT_CONFIG_CONFLICT_WARNING_CODE,
          ref: c.label,
          count: keys.length,
          message: `${c.label} 存在未绑定工作表的根级打印字段（${keys.join(', ')}），当前工作簿已启用按表隔离打印配置，已忽略该根级副本以防跨表串入（如需全局默认请配置 workbookDefaults）`,
        });
      }
    }
  }

  const lookupSheetEntry = (
    map: Record<string, Partial<ISheetPrintConfig>>,
    sid: string,
    sheetName?: string
  ): Partial<ISheetPrintConfig> | undefined => {
    if (map[sid] !== undefined) return map[sid];
    if (sheetName && map[sheetName] !== undefined) return map[sheetName];
    return undefined;
  };

  const bySheetId: Record<string, Partial<ISheetPrintConfig>> = {};

  sheetIds.forEach((sid, idx) => {
    const sheetObj = snapshot.sheets?.[sid];
    const sheetName = sheetObj?.name;
    const sheetLabel = sheetName || sid;

    const perSheetLayersHighToLow: Array<{ label: string; cfg: Partial<ISheetPrintConfig> }> = [];
    if (sheetCustomBySid[sid]) {
      perSheetLayersHighToLow.push({
        label: `sheets[${sid}].custom.printConfig`,
        cfg: sheetCustomBySid[sid],
      });
    }

    for (const c of containersHighToLow) {
      if (c.bySheetId !== undefined) {
        const hit = lookupSheetEntry(c.bySheetId, sid, sheetName);
        if (hit && Object.keys(hit).length > 0) {
          perSheetLayersHighToLow.push({ label: `${c.label}.bySheetId[${sid}]`, cfg: hit });
        } else if (sheetIds.length === 1 && idx === 0 && Object.keys(c.rootFields).length > 0) {
          perSheetLayersHighToLow.push({ label: c.label, cfg: c.rootFields });
        }
      } else if (Object.keys(c.rootFields).length > 0) {
        if (migratedFromLegacyWorkbookConfig) {
          perSheetLayersHighToLow.push({ label: c.label, cfg: c.rootFields });
        } else if (sheetIds.length === 1 && idx === 0) {
          perSheetLayersHighToLow.push({ label: c.label, cfg: c.rootFields });
        } else if (idx === 0 && firstSheetHasCustom) {
          perSheetLayersHighToLow.push({ label: c.label, cfg: c.rootFields });
        }
      }
    }

    const sheetConflicts = detectConflictsAcrossPrintLayers(perSheetLayersHighToLow);
    if (sheetConflicts.length > 0) {
      recordExportWarning(warnings, {
        code: PRINT_CONFIG_CONFLICT_WARNING_CODE,
        ref: sheetLabel,
        count: sheetConflicts.length,
        message: `工作表 "${sheetLabel}" 在多处打印配置中存在冲突字段（${sheetConflicts.join(', ')}），已按优先级 sheets[sid].custom.printConfig > __templateMetadata.printConfig > resources[YUDAO_SHEETS_PRINT_CONFIG] 取值`,
      });
    }

    const merged: Partial<ISheetPrintConfig> = {};
    if (hasExplicitWorkbookDefaults) {
      applyPrintConfigLayer(merged, resolvedWorkbookDefaults);
    }
    for (let i = perSheetLayersHighToLow.length - 1; i >= 0; i--) {
      applyPrintConfigLayer(merged, perSheetLayersHighToLow[i].cfg);
    }
    if (optContainer) {
      if (Object.keys(optContainer.rootFields).length > 0) {
        applyPrintConfigLayer(merged, optContainer.rootFields);
      }
      if (optContainer.bySheetId) {
        const optSheetHit = lookupSheetEntry(optContainer.bySheetId, sid, sheetName);
        if (optSheetHit) {
          applyPrintConfigLayer(merged, optSheetHit);
        }
      }
    }

    if (Object.keys(merged).length > 0) {
      bySheetId[sid] = merged;
    }
  });

  return {
    bySheetId,
    ...(hasExplicitWorkbookDefaults ? { workbookDefaults: resolvedWorkbookDefaults } : {}),
    migratedFromLegacyWorkbookConfig,
    warnings,
  };
}

/**
 * Resolves the effective isolated print configuration for a single target worksheet `sheetId`.
 */
export function resolveWorksheetPrintConfig(
  snapshot: Partial<IWorkbookData> | null | undefined,
  sheetId?: string,
  options?: { printConfig?: Partial<ISheetPrintConfig> }
): Partial<ISheetPrintConfig> {
  const normalized = normalizeWorkbookPrintConfig(snapshot, options);
  const sheetIds =
    Array.isArray(snapshot?.sheetOrder) && snapshot!.sheetOrder.length > 0
      ? snapshot!.sheetOrder
      : Object.keys(snapshot?.sheets ?? {});
  const targetSid =
    sheetId && normalized.bySheetId[sheetId]
      ? sheetId
      : sheetId
        ? (sheetIds.find((sid) => snapshot?.sheets?.[sid]?.name === sheetId) ?? sheetId)
        : sheetIds[0];
  return targetSid ? { ...(normalized.bySheetId[targetSid] ?? {}) } : {};
}

function formatOoxmlPrintAreaRef(sheetTitle: string, rawPrintArea: string): string | null {
  const cleaned = rawPrintArea.trim().replace(/^=/, '');
  if (!cleaned) return null;
  const parts = cleaned
    .split(',')
    .map((p) => p.trim())
    .filter(Boolean);
  const formatted: string[] = [];
  for (const part of parts) {
    const parsed = parseQualifiedRangeRef(part);
    if (!parsed) return null;
    formatted.push(formatQualifiedRangeRef(parsed.sheetName ?? sheetTitle, parsed.range));
  }
  return formatted.length > 0 ? formatted.join(',') : null;
}

function formatOoxmlPrintTitlesRef(
  sheetTitle: string,
  cfg: Partial<ISheetPrintConfig>
): string | null {
  const quotedTitle = `'${sheetTitle.replace(/'/g, "''")}'`;
  const segments: string[] = [];

  if (cfg.repeatHeaderCol !== undefined && cfg.repeatHeaderCol !== null && cfg.repeatHeaderCol !== '') {
    if (typeof cfg.repeatHeaderCol === 'number' && cfg.repeatHeaderCol >= 1) {
      const endColLetter = colIndexToLetter(Math.floor(cfg.repeatHeaderCol) - 1);
      segments.push(`${quotedTitle}!$A:$${endColLetter}`);
    } else if (typeof cfg.repeatHeaderCol === 'string') {
      const colStr = cfg.repeatHeaderCol.trim().replace(/^=/, '');
      const stripSheet = colStr.includes('!') ? colStr.slice(colStr.indexOf('!') + 1) : colStr;
      const cm = stripSheet.match(/^\$?([A-Za-z]+)(?::\$?([A-Za-z]+))?$/);
      if (cm) {
        const c1 = cm[1].toUpperCase();
        const c2 = (cm[2] ?? cm[1]).toUpperCase();
        segments.push(`${quotedTitle}!$${c1}:$${c2}`);
      }
    }
  }

  if (typeof cfg.repeatHeaderRowRange === 'string' && cfg.repeatHeaderRowRange.trim() !== '') {
    const rrStr = cfg.repeatHeaderRowRange.trim().replace(/^=/, '');
    const stripSheet = rrStr.includes('!') ? rrStr.slice(rrStr.indexOf('!') + 1) : rrStr;
    const rm = stripSheet.match(/^\$?(\d+)(?::\$?(\d+))?$/);
    if (rm) {
      segments.push(`${quotedTitle}!$${rm[1]}:$${rm[2] ?? rm[1]}`);
    }
  } else if (
    typeof cfg.repeatHeaderRow === 'number' &&
    Number.isFinite(cfg.repeatHeaderRow) &&
    cfg.repeatHeaderRow >= 1
  ) {
    const endRow1Based = Math.floor(cfg.repeatHeaderRow);
    segments.push(`${quotedTitle}!$1:$${endRow1Based}`);
  }

  return segments.length > 0 ? segments.join(',') : null;
}

function splitWorkbookSheetsByMaxRows(
  srcWb: IWorkbookData,
  maxRows: number,
  repeatHeaderRow?: number | null
): IWorkbookData {
  if (!Number.isFinite(maxRows) || maxRows < 1) return srcWb;
  const limit = Math.max(1, Math.floor(maxRows));
  const srcOrder =
    srcWb.sheetOrder && srcWb.sheetOrder.length > 0
      ? srcWb.sheetOrder
      : Object.keys(srcWb.sheets ?? {});
  const nextOrder: string[] = [];
  const nextSheets: Record<string, Partial<IWorksheetData>> = {};
  let changed = false;

  for (const sid of srcOrder) {
    const sh = srcWb.sheets?.[sid];
    if (!sh?.cellData) {
      if (sh) {
        nextOrder.push(sid);
        nextSheets[sid] = sh;
      }
      continue;
    }

    const headerCount =
      repeatHeaderRow != null && repeatHeaderRow >= 1
        ? repeatHeaderRow
        : sh.freeze?.ySplit && sh.freeze.ySplit > 0
          ? sh.freeze.ySplit
          : 0;

    const allRows = Object.keys(sh.cellData)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
      .sort((a, b) => a - b);
    const maxR = allRows.length > 0 ? allRows[allRows.length - 1] : -1;
    const bodyRowList: number[] = [];
    for (let r = headerCount; r <= maxR; r++) {
      bodyRowList.push(r);
    }

    if (bodyRowList.length <= limit) {
      nextOrder.push(sid);
      nextSheets[sid] = sh;
      continue;
    }

    changed = true;
    const baseName = sh.name || 'Sheet';
    const totalChunks = Math.ceil(bodyRowList.length / limit);
    for (let chunkIdx = 0; chunkIdx < totalChunks; chunkIdx++) {
      const sliceRows = bodyRowList.slice(chunkIdx * limit, (chunkIdx + 1) * limit);
      const partSid = `${sid}_${chunkIdx + 1}`;
      const partName = `${baseName}_${chunkIdx + 1}`.slice(0, 31);
      const partCells: Record<number, Record<number, ICellData>> = {};
      const partRowData: Record<number, any> = {};

      for (let hr = 0; hr < headerCount; hr++) {
        if (sh.cellData[hr]) partCells[hr] = { ...sh.cellData[hr] };
        if (sh.rowData?.[hr]) partRowData[hr] = { ...sh.rowData[hr] };
      }

      const rowRemap = new Map<number, number>();
      sliceRows.forEach((origR, localIdx) => {
        const dstR = headerCount + localIdx;
        rowRemap.set(origR, dstR);
        if (sh.cellData?.[origR]) partCells[dstR] = { ...sh.cellData[origR] };
        if (sh.rowData?.[origR]) partRowData[dstR] = { ...sh.rowData[origR] };
      });

      const partMerges: IRange[] = [];
      for (const m of sh.mergeData ?? []) {
        if (m.endRow < headerCount) {
          partMerges.push({ ...m });
        } else if (rowRemap.has(m.startRow) && rowRemap.has(m.endRow)) {
          partMerges.push({
            ...m,
            startRow: rowRemap.get(m.startRow)!,
            endRow: rowRemap.get(m.endRow)!,
          });
        }
      }

      nextOrder.push(partSid);
      nextSheets[partSid] = {
        ...sh,
        id: partSid,
        name: partName,
        cellData: partCells,
        rowData: partRowData,
        mergeData: partMerges,
        rowCount: Math.max(50, headerCount + sliceRows.length + 10),
      };
    }
  }

  if (!changed) return srcWb;
  return {
    ...srcWb,
    sheetOrder: nextOrder,
    sheets: nextSheets as Record<string, IWorksheetData>,
  };
}

/**
 * Clean-room zero-dependency OpenXML `.xlsx` binary generator supporting multi-sheet workbooks,
 * `maxRowsPerSheet` automatic tab splitting, `hidden`/`tabColor` fidelity, custom number formats,
 * true fonts, fills, borders, alignments, freeze panes, column widths, row heights, merged cells,
 * formulas, `<dataValidations>`, `<conditionalFormatting>`, floating drawings, and inline
 * `qrcode` / `barcode` / `image` cell media (`xl/drawings/drawingN.xml` + `xl/media/imageK.*`).
 */
export function exportXlsxBytes(
  rawSnapshot: IWorkbookData,
  options?: IXlsxExportOptions
): Uint8Array;
export function exportXlsxBytes(
  rawSnapshot: IWorkbookData,
  data?: Record<string, unknown>,
  options?: IXlsxExportOptions
): Uint8Array;
export function exportXlsxBytes(
  rawSnapshot: IWorkbookData,
  dataOrOptions?: Record<string, unknown> | IXlsxExportOptions,
  maybeOptions?: IXlsxExportOptions
): Uint8Array {
  const { data, options } = resolveExportDataAndOptions(dataOrOptions, maybeOptions);
  const strictMode = Boolean(options?.strict || options?.strictCharts);
  const exportWarnings: IXlsxExportWarning[] = [];

  const compiled = data
    ? compileWorkbookWithDataset(rawSnapshot, data, { printConfig: options?.printConfig })
    : rawSnapshot;
  const maxRowsLimit = options?.maxRowsPerSheet ?? options?.printConfig?.maxRowsPerSheet;
  const snapshot =
    typeof maxRowsLimit === 'number' && maxRowsLimit >= 1
      ? splitWorkbookSheetsByMaxRows(
          compiled,
          maxRowsLimit,
          options?.repeatHeaderRow ?? options?.printConfig?.repeatHeaderRow
        )
      : compiled;
  const stylesMap = snapshot.styles ?? {};
  const sheetIds =
    snapshot.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot.sheets ?? {});

  // Parse workbook plugin resources (Data Validation, Conditional Formatting, AutoFilter, Drawings, Print, Template Metadata)
  const dvBySheet: Record<string, any[]> = {};
  const cfBySheet: Record<string, any[]> = {};
  const autoFilterBySheet: Record<string, any> = {};
  const drawingBySheet: Record<string, any> = {};
  const sparklinesResBySheet: Record<string, ISheetSparklineConfig[]> = {};
  const outlinesResList: ISheetOutlineGroup[] = [];
  const shapesResList: ISheetFloatingShape[] = [];
  const pivotsResList: ISheetPivotConfig[] = [];
  const slicersResList: ISheetSlicerConfig[] = [];
  const timelinesResList: ISheetTimelineConfig[] = [];
  const namedFunctionsResList: ISheetNamedFunction[] = [];
  const filterViewsResList: ISheetFilterView[] = [];
  const snapshotAny = snapshot as Record<string, any>;
  let resourceTemplateMeta: Record<string, any> | undefined;

  for (const res of snapshot.resources ?? []) {
    if (!res?.data) continue;
    try {
      const parsed = JSON.parse(res.data);
      if (!parsed || typeof parsed !== 'object') continue;
      if (res.name === 'SHEET_DATA_VALIDATION_PLUGIN' || res.name.includes('DATA_VALIDATION')) {
        for (const [sid, list] of Object.entries(parsed as Record<string, unknown>)) {
          if (Array.isArray(list)) dvBySheet[sid] = list;
        }
      } else if (
        res.name === 'SHEET_CONDITIONAL_FORMATTING_PLUGIN' ||
        res.name.includes('CONDITIONAL_FORMATTING')
      ) {
        for (const [sid, list] of Object.entries(parsed as Record<string, unknown>)) {
          if (Array.isArray(list)) cfBySheet[sid] = [...list];
        }
      } else if (res.name === 'SHEET_AUTO_FILTER_PLUGIN' || res.name.includes('AUTO_FILTER')) {
        Object.assign(autoFilterBySheet, parsed);
      } else if (res.name === 'SHEET_DRAWING_PLUGIN') {
        Object.assign(drawingBySheet, parsed);
      } else if (res.name === YUDAO_SHEETS_SPARKLINES) {
        if (Array.isArray(parsed)) {
          for (const item of parsed as ISheetSparklineConfig[]) {
            const sid = item?.sheetId || sheetIds[0] || '';
            if (sid) (sparklinesResBySheet[sid] ??= []).push(item);
          }
        } else {
          for (const [sid, list] of Object.entries(parsed as Record<string, unknown>)) {
            if (Array.isArray(list)) {
              sparklinesResBySheet[sid] = [
                ...(sparklinesResBySheet[sid] ?? []),
                ...(list as ISheetSparklineConfig[]),
              ];
            }
          }
        }
      } else if (res.name === YUDAO_SHEETS_OUTLINES) {
        if (Array.isArray(parsed)) {
          outlinesResList.push(...(parsed as ISheetOutlineGroup[]));
        } else {
          for (const [sid, list] of Object.entries(parsed as Record<string, unknown>)) {
            if (Array.isArray(list)) {
              for (const g of list as ISheetOutlineGroup[]) {
                outlinesResList.push({ ...g, sheetId: g.sheetId || sid });
              }
            }
          }
        }
      } else if (res.name === YUDAO_SHEETS_SHAPES) {
        if (Array.isArray(parsed)) {
          shapesResList.push(...(parsed as ISheetFloatingShape[]));
        } else {
          for (const [sid, list] of Object.entries(parsed as Record<string, unknown>)) {
            if (Array.isArray(list)) {
              for (const sh of list as ISheetFloatingShape[]) {
                shapesResList.push({ ...sh, sheetId: sh.sheetId || sid });
              }
            }
          }
        }
      } else if (res.name === YUDAO_SHEETS_PIVOTS) {
        if (Array.isArray(parsed)) {
          pivotsResList.push(...(parsed as ISheetPivotConfig[]));
        } else {
          for (const [sid, list] of Object.entries(parsed as Record<string, unknown>)) {
            if (Array.isArray(list)) {
              for (const pv of list as ISheetPivotConfig[]) {
                pivotsResList.push({ ...pv, targetSheetId: pv.targetSheetId || sid });
              }
            }
          }
        }
      } else if (res.name === YUDAO_SHEETS_SLICERS) {
        if (Array.isArray(parsed)) {
          slicersResList.push(...(parsed as ISheetSlicerConfig[]));
        }
      } else if (res.name === YUDAO_SHEETS_TIMELINES) {
        if (Array.isArray(parsed)) {
          timelinesResList.push(...(parsed as ISheetTimelineConfig[]));
        }
      } else if (res.name === YUDAO_SHEETS_NAMED_FUNCTIONS) {
        if (Array.isArray(parsed)) {
          namedFunctionsResList.push(...(parsed as ISheetNamedFunction[]));
        }
      } else if (res.name === YUDAO_SHEETS_FILTER_VIEWS) {
        if (Array.isArray(parsed)) {
          filterViewsResList.push(...(parsed as ISheetFilterView[]));
        } else if (Array.isArray((parsed as { filterViews?: ISheetFilterView[] }).filterViews)) {
          filterViewsResList.push(
            ...(parsed as { filterViews: ISheetFilterView[] }).filterViews
          );
        }
      } else if (
        res.name === 'SHEET_TEMPLATE_METADATA_PLUGIN' ||
        res.name === 'YUDAO_SHEET_TEMPLATE_META' ||
        res.name === 'YUDAO_SHEETS_TEMPLATE_RESOURCE'
      ) {
        resourceTemplateMeta = parsed;
      }
    } catch {
      // Ignore malformed JSON resource
    }
  }

  // Also merge typed `ISheetConditionalRule[]` from `snapshot.conditionalRules`, `__templateMetadata`, or `sheet.custom`
  const convertConditionalRuleToRaw = (rule: ISheetConditionalRule) => {
    if (rule.ruleType === 'dataBar') {
      return {
        cfId: rule.id,
        sqref: rule.range,
        priority: rule.priority,
        stopIfTrue: rule.stopIfTrue,
        rule: {
          type: 'dataBar',
          config: {
            positiveColor: rule.dataBar?.color ?? '#2C53F1',
            negativeColor: rule.dataBar?.negativeColor ?? '#EF4444',
            isShowValue: rule.dataBar?.showValue !== false,
            min:
              rule.dataBar?.min !== undefined
                ? { type: 'num', value: rule.dataBar.min }
                : { type: 'min' },
            max:
              rule.dataBar?.max !== undefined
                ? { type: 'num', value: rule.dataBar.max }
                : { type: 'max' },
          },
        },
      };
    }
    if (rule.ruleType === 'colorScale') {
      const stops: any[] = [
        {
          value:
            rule.colorScale?.min !== undefined
              ? { type: 'num', value: rule.colorScale.min }
              : { type: 'min' },
          color: rule.colorScale?.minColor ?? '#F87171',
        },
      ];
      if (rule.colorScale?.midColor) {
        stops.push({
          value:
            rule.colorScale.mid !== undefined
              ? { type: 'num', value: rule.colorScale.mid }
              : { type: 'percentile', value: 50 },
          color: rule.colorScale.midColor,
        });
      }
      stops.push({
        value:
          rule.colorScale?.max !== undefined
            ? { type: 'num', value: rule.colorScale.max }
            : { type: 'max' },
        color: rule.colorScale?.maxColor ?? '#34D399',
      });
      return {
        cfId: rule.id,
        sqref: rule.range,
        priority: rule.priority,
        stopIfTrue: rule.stopIfTrue,
        rule: {
          type: 'colorScale',
          config: stops,
        },
      };
    }
    if (rule.ruleType === 'iconSet') {
      const iconSetName = rule.iconSet?.iconSet ?? '3TrafficLights1';
      const count = iconSetName.startsWith('5') ? 5 : iconSetName.startsWith('4') ? 4 : 3;
      const defaultThresholds =
        count === 5
          ? [0, 20, 40, 60, 80]
          : count === 4
            ? [0, 25, 50, 75]
            : [0, 33, 67];
      const cfvos = defaultThresholds.map((pct, idx) => {
        const explicit = idx > 0 ? rule.iconSet?.thresholds?.[idx - 1] : undefined;
        return explicit !== undefined
          ? { type: 'num', value: explicit }
          : { type: 'percent', value: pct };
      });
      return {
        cfId: rule.id,
        sqref: rule.range,
        priority: rule.priority,
        stopIfTrue: rule.stopIfTrue,
        rule: {
          type: 'iconSet',
          iconSetType: iconSetName,
          reverse: Boolean(rule.iconSet?.reverse),
          isShowValue: rule.iconSet?.showValue !== false,
          cfvos,
        },
      };
    }
    return {
      cfId: rule.id,
      sqref: rule.range,
      priority: rule.priority,
      stopIfTrue: rule.stopIfTrue,
      style: {
        ...(rule.style?.bg ? { bg: { rgb: rule.style.bg } } : {}),
        ...(rule.style?.fg ? { cl: { rgb: rule.style.fg } } : {}),
        ...(rule.style?.bold ? { bl: 1 } : {}),
        ...(rule.style?.italic ? { it: 1 } : {}),
      } as Partial<IStyleData>,
      rule: {
        type: rule.ruleType,
        operator:
          rule.operator === '>'
            ? 'greaterThan'
            : rule.operator === '>='
              ? 'greaterThanOrEqual'
              : rule.operator === '<'
                ? 'lessThan'
                : rule.operator === '<='
                  ? 'lessThanOrEqual'
                  : rule.operator === '=='
                    ? 'equal'
                    : rule.operator === '!='
                      ? 'notEqual'
                      : rule.operator,
        value: rule.value,
        text: rule.ruleType === 'containsText' ? String(rule.value ?? '') : undefined,
        formula: rule.formula,
      },
    };
  };

  const pushTypedRulesToSheet = (sid: string, list: unknown[]) => {
    const existingIds = new Set((cfBySheet[sid] ?? []).map((x) => x?.cfId).filter(Boolean));
    for (const item of list) {
      if (!item || typeof item !== 'object') continue;
      const converted =
        'ruleType' in (item as Record<string, unknown>)
          ? convertConditionalRuleToRaw(item as ISheetConditionalRule)
          : item;
      const cid = (converted as Record<string, any>)?.cfId;
      if (cid && existingIds.has(cid)) continue;
      if (cid) existingIds.add(cid);
      cfBySheet[sid] = [...(cfBySheet[sid] ?? []), converted];
    }
  };

  if (snapshotAny.conditionalRules && typeof snapshotAny.conditionalRules === 'object') {
    if (Array.isArray(snapshotAny.conditionalRules)) {
      const firstSid = sheetIds[0];
      if (firstSid) pushTypedRulesToSheet(firstSid, snapshotAny.conditionalRules);
    } else {
      for (const [sid, list] of Object.entries(snapshotAny.conditionalRules as Record<string, unknown>)) {
        if (Array.isArray(list)) pushTypedRulesToSheet(sid, list);
      }
    }
  }
  const metaCondRules =
    snapshotAny.__templateMetadata?.conditionalRules ?? resourceTemplateMeta?.conditionalRules;
  if (Array.isArray(metaCondRules) && sheetIds[0]) {
    for (const r of metaCondRules as Array<ISheetConditionalRule & { sheetId?: string }>) {
      const targetSid = r.sheetId && snapshot.sheets?.[r.sheetId] ? r.sheetId : sheetIds[0];
      pushTypedRulesToSheet(targetSid, [r]);
    }
  }
  for (const sid of sheetIds) {
    const shCustomRules = (snapshot.sheets?.[sid]?.custom as Record<string, any> | undefined)
      ?.conditionalRules;
    if (Array.isArray(shCustomRules)) {
      pushTypedRulesToSheet(sid, shCustomRules);
    }
  }

  const sharedStrings: string[] = [];
  const sharedStringIndex = new Map<string, number>();
  const getSharedStringIdx = (s: string): number => {
    const existing = sharedStringIndex.get(s);
    if (existing !== undefined) return existing;
    const idx = sharedStrings.length;
    sharedStrings.push(s);
    sharedStringIndex.set(s, idx);
    return idx;
  };

  // Custom number formats (IDs >= 164 per ECMA-376)
  const numFmtsXml: string[] = [];
  const numFmtMap = new Map<string, number>();
  let nextNumFmtId = 164;
  const resolveNumFmtId = (pattern?: string | null): number => {
    if (!pattern || pattern === 'General' || pattern === '@') return pattern === '@' ? 49 : 0;
    const hit = numFmtMap.get(pattern);
    if (hit !== undefined) return hit;
    const id = nextNumFmtId++;
    numFmtMap.set(pattern, id);
    numFmtsXml.push(`<numFmt numFmtId="${id}" formatCode="${escapeXml(pattern)}"/>`);
    return id;
  };

  const fontsXml: string[] = ['<font><sz val="11"/><name val="Calibri"/></font>'];
  const fontMap = new Map<string, number>();

  const fillsXml: string[] = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
  ];
  const fillMap = new Map<string, number>();

  const bordersXml: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const borderMap = new Map<string, number>();

  const cellXfsXml: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const xfCache = new Map<string, number>();

  // Differential formatting entries (`<dxfs>`) for conditional formatting rules
  const dxfsXml: string[] = [];
  const dxfCache = new Map<string, number>();
  const getDxfIndex = (st?: Partial<IStyleData> | null): number | undefined => {
    if (!st) return undefined;
    const fParts: string[] = [];
    if (st.bl === 1 || (st.bl as unknown) === true) fParts.push('<b/>');
    if (st.it === 1 || (st.it as unknown) === true) fParts.push('<i/>');
    const fontArgb = toArgbHex(st.cl?.rgb);
    if (fontArgb) fParts.push(`<color rgb="${fontArgb}"/>`);
    const fontXml = fParts.length > 0 ? `<font>${fParts.join('')}</font>` : '';

    const bgArgb = toArgbHex(st.bg?.rgb);
    const fillXml = bgArgb
      ? `<fill><patternFill patternType="solid"><fgColor rgb="${bgArgb}"/><bgColor rgb="${bgArgb}"/></patternFill></fill>`
      : '';

    if (!fontXml && !fillXml) return undefined;
    const dxfXml = `<dxf>${fontXml}${fillXml}</dxf>`;
    const cached = dxfCache.get(dxfXml);
    if (cached !== undefined) return cached;
    const idx = dxfsXml.length;
    dxfsXml.push(dxfXml);
    dxfCache.set(dxfXml, idx);
    return idx;
  };

  const getStyleXfIndex = (st: Nullable<IStyleData>): number => {
    if (!st) return 0;
    const numFmtId = resolveNumFmtId(st.n?.pattern);

    const fontSig = JSON.stringify({
      ff: st.ff || 'Calibri',
      fs: st.fs || 11,
      bl: st.bl,
      it: st.it,
      ul: st.ul?.s,
      strike: st.st?.s,
      cl: st.cl?.rgb,
    });
    let fontId = fontMap.get(fontSig);
    if (fontId === undefined) {
      const fontParts: string[] = [];
      if (st.bl === 1) fontParts.push('<b/>');
      if (st.it === 1) fontParts.push('<i/>');
      if (st.ul?.s === 1) fontParts.push('<u/>');
      if (st.st?.s === 1) fontParts.push('<strike/>');
      fontParts.push(`<sz val="${st.fs || 11}"/>`);
      const fontArgb = toArgbHex(st.cl?.rgb);
      if (fontArgb) fontParts.push(`<color rgb="${fontArgb}"/>`);
      fontParts.push(`<name val="${escapeXml(st.ff || 'Calibri')}"/>`);
      fontId = fontsXml.length;
      fontsXml.push(`<font>${fontParts.join('')}</font>`);
      fontMap.set(fontSig, fontId);
    }

    let fillId = 0;
    const bgArgb = toArgbHex(st.bg?.rgb);
    if (bgArgb) {
      const cachedFill = fillMap.get(bgArgb);
      if (cachedFill !== undefined) {
        fillId = cachedFill;
      } else {
        fillId = fillsXml.length;
        fillsXml.push(
          `<fill><patternFill patternType="solid"><fgColor rgb="${bgArgb}"/><bgColor indexed="64"/></patternFill></fill>`
        );
        fillMap.set(bgArgb, fillId);
      }
    }

    let borderId = 0;
    if (st.bd && (st.bd.l || st.bd.r || st.bd.t || st.bd.b)) {
      const bXml = `<border>${buildBorderEdgeXml('left', st.bd.l)}${buildBorderEdgeXml('right', st.bd.r)}${buildBorderEdgeXml('top', st.bd.t)}${buildBorderEdgeXml('bottom', st.bd.b)}<diagonal/></border>`;
      const cachedBorder = borderMap.get(bXml);
      if (cachedBorder !== undefined) {
        borderId = cachedBorder;
      } else {
        borderId = bordersXml.length;
        bordersXml.push(bXml);
        borderMap.set(bXml, borderId);
      }
    }

    const hAlign = st.ht === 2 ? 'center' : st.ht === 3 ? 'right' : st.ht === 1 ? 'left' : '';
    const vAlign = st.vt === 1 ? 'top' : st.vt === 3 ? 'bottom' : 'center';
    const wrapAttr = st.tb === 3 ? ' wrapText="1"' : '';
    const alignXml = `<alignment${hAlign ? ` horizontal="${hAlign}"` : ''} vertical="${vAlign}"${wrapAttr}/>`;

    const xfKey = `${numFmtId}|${fontId}|${fillId}|${borderId}|${alignXml}`;
    const cachedXf = xfCache.get(xfKey);
    if (cachedXf !== undefined) return cachedXf;

    const xfId = cellXfsXml.length;
    cellXfsXml.push(
      `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0" applyNumberFormat="${numFmtId > 0 ? 1 : 0}" applyFont="1" applyFill="${fillId > 0 ? 1 : 0}" applyBorder="${borderId > 0 ? 1 : 0}" applyAlignment="1">${alignXml}</xf>`
    );
    xfCache.set(xfKey, xfId);
    return xfId;
  };

  const worksheetFiles: Array<{
    name: string;
    content: string;
    title: string;
    sheetIdx: number;
    hidden?: boolean;
    isChartSheet?: boolean;
    printCfg: Partial<ISheetPrintConfig>;
  }> = [];
  const extraZipFiles: Array<{ name: string; content: string | Uint8Array }> = [];
  const drawingPartNames: string[] = [];
  const commentPartNames: string[] = [];
  const chartPartNames: string[] = [];
  const usedImageExts = new Set<string>();
  let nextMediaIdx = 1;
  let nextDrawingIdx = 1;
  let nextChartIdx = 1;
  let nextCfPriority = 1;

  // Collect outlines, shapes, sparklines, and pivots from resources + `__templateMetadata` + `options`
  const metaOutlines = (snapshotAny.__templateMetadata?.outlines ??
    resourceTemplateMeta?.outlines ??
    []) as ISheetOutlineGroup[];
  const allOutlines: ISheetOutlineGroup[] = [];
  const seenOutlineIds = new Set<string>();
  for (const g of [
    ...outlinesResList,
    ...(Array.isArray(metaOutlines) ? metaOutlines : []),
    ...(Array.isArray(options?.outlines) ? options.outlines : []),
  ]) {
    if (!g) continue;
    const key = g.id || `${g.sheetId}:${g.dimension}:${g.startIndex}:${g.endIndex}:${g.level}`;
    if (seenOutlineIds.has(key)) continue;
    seenOutlineIds.add(key);
    allOutlines.push(g);
  }

  const metaShapes = (snapshotAny.__templateMetadata?.shapes ??
    resourceTemplateMeta?.shapes ??
    []) as ISheetFloatingShape[];
  const allShapes: ISheetFloatingShape[] = [];
  const seenShapeIds = new Set<string>();
  for (const s of [
    ...shapesResList,
    ...(Array.isArray(metaShapes) ? metaShapes : []),
    ...(Array.isArray(options?.shapes) ? options.shapes : []),
  ]) {
    if (!s) continue;
    const key = s.id || `${s.sheetId}:${s.shapeType}:${s.left}:${s.top}`;
    if (seenShapeIds.has(key)) continue;
    seenShapeIds.add(key);
    allShapes.push(s);
  }

  const metaSparklines = (snapshotAny.__templateMetadata?.sparklines ??
    resourceTemplateMeta?.sparklines ??
    {}) as Record<string, ISheetSparklineConfig[]>;
  for (const [sid, list] of Object.entries(metaSparklines)) {
    if (Array.isArray(list)) {
      sparklinesResBySheet[sid] = [...(sparklinesResBySheet[sid] ?? []), ...list];
    }
  }
  if (options?.sparklines) {
    for (const [sid, list] of Object.entries(options.sparklines)) {
      if (Array.isArray(list)) {
        sparklinesResBySheet[sid] = [...(sparklinesResBySheet[sid] ?? []), ...list];
      }
    }
  }

  const metaPivots = (snapshotAny.__templateMetadata?.pivots ??
    resourceTemplateMeta?.pivots ??
    []) as ISheetPivotConfig[];
  const metaPivotSources = (snapshotAny.__templateMetadata?.pivotSources ??
    resourceTemplateMeta?.pivotSources ??
    {}) as Record<string, ISheetPivotProvenance>;
  const allPivots: ISheetPivotConfig[] = [];
  const seenPivotKeys = new Set<string>();
  for (const pv of [
    ...pivotsResList,
    ...(Array.isArray(metaPivots) ? metaPivots : []),
    ...(Array.isArray(options?.pivots) ? options.pivots : []),
  ]) {
    if (!pv) continue;
    const key = pv.id || `${pv.targetSheetId ?? ''}:${pv.targetRow ?? 0}:${pv.targetCol ?? 0}`;
    if (seenPivotKeys.has(key)) continue;
    seenPivotKeys.add(key);
    allPivots.push(pv);
  }
  for (const [targetSid, prov] of Object.entries(metaPivotSources)) {
    if (!prov?.config) continue;
    const key =
      prov.config.id || `${targetSid}:${prov.config.targetRow ?? 0}:${prov.config.targetCol ?? 0}`;
    if (seenPivotKeys.has(key)) continue;
    seenPivotKeys.add(key);
    allPivots.push({
      ...prov.config,
      sourceSheetId: prov.config.sourceSheetId || prov.sourceSheetId,
      targetSheetId: prov.config.targetSheetId || targetSid,
    });
  }

  // Clone sheets shallowly when materializing PivotTable summary cells so caller's snapshot is not mutated
  const workingSheets: Record<string, Partial<IWorksheetData>> = {};
  for (const [k, sh] of Object.entries(snapshot.sheets ?? {})) {
    workingSheets[k] = sh ? { ...sh, cellData: { ...(sh.cellData ?? {}) } } : sh;
  }
  const workingSnapshot: IWorkbookData = {
    ...snapshot,
    sheets: workingSheets as IWorkbookData['sheets'],
  };

  const generatedPivotBundles = buildXlsxPivotParts(allPivots, workingSnapshot);
  for (const pb of generatedPivotBundles) {
    extraZipFiles.push(
      { name: pb.pivotTablePath, content: pb.pivotTableXml },
      { name: pb.pivotTableRelsPath, content: pb.pivotTableRelsXml },
      { name: pb.cacheDefPath, content: pb.cacheDefXml },
      { name: pb.cacheDefRelsPath, content: pb.cacheDefRelsXml },
      { name: pb.cacheRecordsPath, content: pb.cacheRecordsXml }
    );
  }

  const rawCollectedCharts = [
    ...collectTemplateCharts(snapshot),
    ...(Array.isArray(options?.charts) ? options.charts : []),
  ];
  const seenExportChartIds = new Set<string>();
  const dedupedCharts = rawCollectedCharts.filter((c) => {
    if (!c) return false;
    const k = c.id || `${c.sheetId}:${c.chartType}:${c.categoryRange}:${c.valueRange}`;
    if (seenExportChartIds.has(k)) return false;
    seenExportChartIds.add(k);
    return true;
  });
  const allTemplateCharts = dedupedCharts.map((ch) => {
    if (!ch?.pivotId) return ch;
    const matchedPivot = allPivots.find((p) => p.id === ch.pivotId);
    const targetSid = matchedPivot?.targetSheetId ?? ch.sourceSheetId ?? ch.sheetId;
    const targetSh = targetSid ? findWorksheetInWorkbook(workingSnapshot, targetSid) : undefined;
    if (matchedPivot && targetSh && targetSh.id) {
      const rebuilt = buildPivotLinkedChart(targetSh, matchedPivot, targetSh.id);
      if (rebuilt && (!ch.valueRange || !ch.categoryRange)) {
        return {
          ...ch,
          sourceSheetId: ch.sourceSheetId || targetSh.id,
          categoryRange: ch.categoryRange || rebuilt.categoryRange,
          valueRange: ch.valueRange || rebuilt.valueRange,
        };
      }
    }
    return ch;
  });

  // Validate charts whose owner `sheetId` does not match any worksheet in `snapshot.sheets`
  for (const chart of allTemplateCharts) {
    if (chart?.sheetId && !findWorksheetInWorkbook(snapshot, chart.sheetId)) {
      const msg = `图表挂载的工作表 "${chart.sheetId}" 不存在`;
      if (strictMode) {
        throw new XlsxExportError('CHART_REF_SHEET_MISSING', msg, chart.sheetId);
      }
      recordExportWarning(exportWarnings, {
        code: 'CHART_REF_SHEET_MISSING',
        message: msg,
        ref: chart.sheetId,
      });
    }
  }

  // Collect slicers, timelines, and named functions from resources + `__templateMetadata`
  const metaSlicers = (snapshotAny.__templateMetadata?.slicers ??
    resourceTemplateMeta?.slicers ??
    snapshotAny.slicers ??
    []) as ISheetSlicerConfig[];
  const allSlicers: ISheetSlicerConfig[] = [];
  const seenSlicerIds = new Set<string>();
  for (const sl of [...slicersResList, ...(Array.isArray(metaSlicers) ? metaSlicers : [])]) {
    if (!sl) continue;
    const key = sl.id || `${sl.sheetId}:${sl.sourceRange}:${sl.columnIndex}`;
    if (seenSlicerIds.has(key)) continue;
    seenSlicerIds.add(key);
    allSlicers.push(sl);
  }

  const metaTimelines = (snapshotAny.__templateMetadata?.timelines ??
    resourceTemplateMeta?.timelines ??
    snapshotAny.timelines ??
    []) as ISheetTimelineConfig[];
  const allTimelines: ISheetTimelineConfig[] = [];
  const seenTimelineIds = new Set<string>();
  for (const tl of [...timelinesResList, ...(Array.isArray(metaTimelines) ? metaTimelines : [])]) {
    if (!tl) continue;
    const key = tl.id || `${tl.sheetId}:${tl.sourceRange}:${tl.dateColumnIndex}`;
    if (seenTimelineIds.has(key)) continue;
    seenTimelineIds.add(key);
    allTimelines.push(tl);
  }

  const metaNamedFunctions = (snapshotAny.__templateMetadata?.namedFunctions ??
    resourceTemplateMeta?.namedFunctions ??
    snapshotAny.namedFunctions ??
    []) as ISheetNamedFunction[];
  const allNamedFunctions: ISheetNamedFunction[] = [];
  const seenNamedFnNames = new Set<string>();
  for (const nf of [
    ...namedFunctionsResList,
    ...(Array.isArray(metaNamedFunctions) ? metaNamedFunctions : []),
  ]) {
    if (!nf?.name) continue;
    const key = nf.name.toUpperCase();
    if (seenNamedFnNames.has(key)) continue;
    seenNamedFnNames.add(key);
    allNamedFunctions.push(nf);
  }

  const resolveExportZeroSheetIdx = (
    idOrName?: string
  ): { zeroIdx?: number; sheetName?: string } => {
    if (!idOrName) return {};
    const byIdIdx = sheetIds.findIndex((k) => k === idOrName);
    if (byIdIdx >= 0) {
      return {
        zeroIdx: byIdIdx,
        sheetName: snapshot.sheets?.[sheetIds[byIdIdx]]?.name || `Sheet${byIdIdx + 1}`,
      };
    }
    const byNameIdx = sheetIds.findIndex((k) => snapshot.sheets?.[k]?.name === idOrName);
    if (byNameIdx >= 0) {
      return {
        zeroIdx: byNameIdx,
        sheetName: snapshot.sheets?.[sheetIds[byNameIdx]]?.name || idOrName,
      };
    }
    return { sheetName: idOrName };
  };

  const exportedChartSheetMeta: Array<{
    zeroSheetIdx: number;
    sheetName: string;
    sourceZeroIdx?: number;
    sourceSheetName?: string;
    chart: ISheetFloatingChart;
  }> = [];

  const normalizedPrintResult = normalizeWorkbookPrintConfig(snapshot, {
    printConfig: options?.printConfig,
  });
  for (const pw of normalizedPrintResult.warnings) {
    recordExportWarning(exportWarnings, pw);
  }

  sheetIds.forEach((sid, idx) => {
    const sheet: Partial<IWorksheetData> = workingSnapshot.sheets?.[sid] ?? {
      id: sid,
      name: `Sheet${idx + 1}`,
    };
    const sheetCustom = (sheet.custom ?? {}) as Record<string, any>;
    const metaChartSheetEntry =
      snapshotAny.__templateMetadata?.chartSheets?.[sid] ??
      resourceTemplateMeta?.chartSheets?.[sid];
    const matchedStandaloneChart =
      allTemplateCharts.find(
        (c) =>
          (c.isChartSheet &&
            (c.sheetId === sid || (Boolean(sheet.name) && c.sheetId === sheet.name))) ||
          (metaChartSheetEntry?.chartId && c.id === metaChartSheetEntry.chartId) ||
          (sheetCustom.chartId && c.id === sheetCustom.chartId)
      ) ??
      (sheetCustom.isChartSheet === true && sheetCustom.chartConfig
        ? (sheetCustom.chartConfig as ISheetFloatingChart)
        : undefined);
    const isChartSheetTab =
      sheetCustom.isChartSheet === true ||
      metaChartSheetEntry?.isChartSheet === true ||
      Boolean(matchedStandaloneChart?.isChartSheet);

    if (isChartSheetTab) {
      const sheetTitle = sheet.name || matchedStandaloneChart?.title || `Chart${idx + 1}`;
      const rawSourceSid =
        matchedStandaloneChart?.sourceSheetId ||
        String(sheetCustom.sourceSheetId || metaChartSheetEntry?.sourceSheetId || '');
      const fallbackDataSid = sheetIds.find((k) => k !== sid) ?? sheetIds[0] ?? sid;
      const effectiveSourceSid = rawSourceSid || fallbackDataSid;
      const sourceSheetRef = resolveExportZeroSheetIdx(effectiveSourceSid);
      const effectiveChartCfg: ISheetFloatingChart = {
        ...(matchedStandaloneChart ?? {}),
        id:
          matchedStandaloneChart?.id ||
          String(sheetCustom.chartId || metaChartSheetEntry?.chartId || `chart_${sid}`),
        sheetId: sid,
        sourceSheetId: effectiveSourceSid,
        isChartSheet: true,
        title:
          matchedStandaloneChart?.title ||
          String(sheet.cellData?.[0]?.[0]?.v || sheetTitle),
        chartType: matchedStandaloneChart?.chartType ?? 'column',
        categoryRange: matchedStandaloneChart?.categoryRange ?? '',
        valueRange: matchedStandaloneChart?.valueRange ?? '',
        left: matchedStandaloneChart?.left ?? 24,
        top: matchedStandaloneChart?.top ?? 24,
        width: matchedStandaloneChart?.width ?? 640,
        height: matchedStandaloneChart?.height ?? 380,
      };

      const sourceSheetObj =
        findWorksheetInWorkbook(workingSnapshot, effectiveSourceSid) ??
        workingSnapshot.sheets?.[fallbackDataSid] ??
        sheet;

      let csDrawingXmlTag = '';
      const csBuild = buildXlsxChartPartXmlWithResult(
        effectiveChartCfg,
        sourceSheetObj,
        workingSnapshot
      );
      if (csBuild.ok) {
        const chartIdx = nextChartIdx++;
        const chartPartPath = `xl/charts/chart${chartIdx}.xml`;
        const rIdChart = `rIdChart${chartIdx}`;
        chartPartNames.push(chartPartPath);
        extraZipFiles.push({ name: chartPartPath, content: csBuild.xml });

        const dIdx = nextDrawingIdx++;
        const drawingPartPath = `xl/drawings/drawing${dIdx}.xml`;
        drawingPartNames.push(drawingPartPath);
        const cxEmu = Math.round(Math.max(1, Number(effectiveChartCfg.width) || 640) * EMU_PER_PIXEL);
        const cyEmu = Math.round(Math.max(1, Number(effectiveChartCfg.height) || 380) * EMU_PER_PIXEL);
        const pivotDescrAttr = effectiveChartCfg.pivotId
          ? ` descr="${escapeXml(`yudao-pivot:${effectiveChartCfg.pivotId}`)}"`
          : '';
        const csDrawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:absoluteAnchor>
    <xdr:pos x="0" y="0"/>
    <xdr:ext cx="${cxEmu}" cy="${cyEmu}"/>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="2" name="${escapeXml(effectiveChartCfg.title || sheetTitle)}"${pivotDescrAttr}/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rIdChart}"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:absoluteAnchor>
</xdr:wsDr>`;
        const csDrawingRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="${rIdChart}" Type="${XLSX_CHART_REL_TYPE}" Target="../charts/chart${chartIdx}.xml"/>
</Relationships>`;
        const csRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdDrawing1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${dIdx}.xml"/>
</Relationships>`;
        extraZipFiles.push({ name: drawingPartPath, content: csDrawingXml });
        extraZipFiles.push({
          name: `xl/drawings/_rels/drawing${dIdx}.xml.rels`,
          content: csDrawingRelsXml,
        });
        extraZipFiles.push({
          name: `xl/chartsheets/_rels/sheet${idx + 1}.xml.rels`,
          content: csRelsXml,
        });
        csDrawingXmlTag = '<drawing r:id="rIdDrawing1"/>';
      }

      const csPayload = {
        zeroSheetIdx: idx,
        sheetName: sheetTitle,
        ...(sourceSheetRef.zeroIdx !== undefined ? { sourceZeroIdx: sourceSheetRef.zeroIdx } : {}),
        ...(sourceSheetRef.sheetName ? { sourceSheetName: sourceSheetRef.sheetName } : {}),
        chart: effectiveChartCfg,
      };
      exportedChartSheetMeta.push(csPayload);

      const csTabColorArgb = sheet.tabColor ? toArgbHex(sheet.tabColor) : null;
      const csSheetPrXml = csTabColorArgb
        ? `<sheetPr><tabColor rgb="${csTabColorArgb}"/></sheetPr>`
        : '<sheetPr/>';
      const csExtLstXml = `<extLst><ext uri="{7E8B9C10-2D3E-4F5A-8B9C-1D2E3F4A5B6C}"><yudaoChartSheet>${escapeXml(JSON.stringify(csPayload))}</yudaoChartSheet></ext></extLst>`;
      const csXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  ${csSheetPrXml}
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  ${csDrawingXmlTag}
  ${csExtLstXml}
</chartsheet>`;

      worksheetFiles.push({
        name: `xl/chartsheets/sheet${idx + 1}.xml`,
        content: csXml,
        title: sheetTitle,
        sheetIdx: idx + 1,
        hidden: Boolean(sheet.hidden),
        isChartSheet: true,
        printCfg: normalizedPrintResult.bySheetId[sid] ?? {},
      });
      return;
    }
    const cells = sheet.cellData ?? {};
    if (data) {
      evaluateBasicSheetFormulas(cells);
    }

    // Freeze panes
    let sheetViewsXml = '';
    if (sheet.freeze && ((sheet.freeze.xSplit ?? 0) > 0 || (sheet.freeze.ySplit ?? 0) > 0)) {
      const xSplit = sheet.freeze.xSplit ?? 0;
      const ySplit = sheet.freeze.ySplit ?? 0;
      const topLeft = cellCoordsToA1(ySplit, xSplit);
      sheetViewsXml = `<sheetViews><sheetView workbookViewId="0"><pane${xSplit > 0 ? ` xSplit="${xSplit}"` : ''}${ySplit > 0 ? ` ySplit="${ySplit}"` : ''} topLeftCell="${topLeft}" state="frozen"/></sheetView></sheetViews>`;
    }

    // Worksheet row & column outline grouping (`outlineLevel` & `collapsed`)
    const sheetOutlines = allOutlines.filter(
      (o) =>
        o.sheetId === sid ||
        (Boolean(sheet.name) && o.sheetId === sheet.name) ||
        (!o.sheetId && idx === 0)
    );
    const rowOutlineLevelMap = new Map<number, number>();
    const rowCollapsedSet = new Set<number>();
    const rowHiddenByOutlineSet = new Set<number>();
    let maxRowOutlineLevel = 0;

    const colOutlineLevelMap = new Map<number, number>();
    const colCollapsedSet = new Set<number>();
    const colHiddenByOutlineSet = new Set<number>();
    let maxColOutlineLevel = 0;

    for (const og of sheetOutlines) {
      const s = Math.max(0, Math.min(og.startIndex, og.endIndex));
      const e = Math.max(0, Math.max(og.startIndex, og.endIndex));
      const lvl = Math.max(1, Math.min(7, Math.round(Number(og.level) || 1)));
      if (og.dimension === 'row') {
        if (lvl > maxRowOutlineLevel) maxRowOutlineLevel = lvl;
        for (let r = s; r <= e; r++) {
          rowOutlineLevelMap.set(r, Math.max(rowOutlineLevelMap.get(r) ?? 0, lvl));
          if (og.collapsed) {
            rowCollapsedSet.add(r);
            rowHiddenByOutlineSet.add(r);
          }
        }
      } else if (og.dimension === 'column') {
        if (lvl > maxColOutlineLevel) maxColOutlineLevel = lvl;
        for (let c = s; c <= e; c++) {
          colOutlineLevelMap.set(c, Math.max(colOutlineLevelMap.get(c) ?? 0, lvl));
          if (og.collapsed) {
            colCollapsedSet.add(c);
            colHiddenByOutlineSet.add(c);
          }
        }
      }
    }

    const sheetFormatPrXml =
      maxRowOutlineLevel > 0 || maxColOutlineLevel > 0
        ? `<sheetFormatPr defaultRowHeight="18"${maxRowOutlineLevel > 0 ? ` outlineLevelRow="${maxRowOutlineLevel}"` : ''}${maxColOutlineLevel > 0 ? ` outlineLevelCol="${maxColOutlineLevel}"` : ''}/>`
        : '';

    const colIdxSet = new Set<number>();
    for (const [k, v] of Object.entries(sheet.columnData ?? {})) {
      const c = Number(k);
      if (!Number.isNaN(c) && (typeof v?.w === 'number' || v?.hd === 1)) {
        colIdxSet.add(c);
      }
    }
    for (const c of colOutlineLevelMap.keys()) {
      colIdxSet.add(c);
    }
    const sortedColIndices = Array.from(colIdxSet).sort((a, b) => a - b);
    const colsXml =
      sortedColIndices.length > 0
        ? `<cols>${sortedColIndices
            .map((c) => {
              const colInfo = sheet.columnData?.[c];
              const w = colInfo?.w ?? 88;
              const customWAttr = typeof colInfo?.w === 'number' ? ' customWidth="1"' : '';
              const oLvl = colOutlineLevelMap.get(c);
              const oAttr = oLvl ? ` outlineLevel="${oLvl}"` : '';
              const isColCollapsed = colCollapsedSet.has(c);
              const colCollAttr = isColCollapsed ? ' collapsed="1"' : '';
              const isColHidden = colInfo?.hd === 1 || colHiddenByOutlineSet.has(c);
              const colHidAttr = isColHidden ? ' hidden="1"' : '';
              return `<col min="${c + 1}" max="${c + 1}" width="${Math.max(4, Math.round((w / 7.5) * 100) / 100)}"${customWAttr}${oAttr}${colCollAttr}${colHidAttr}/>`;
            })
            .join('')}</cols>`
        : '';

    const rowNumberSet = new Set<number>();
    for (const k of Object.keys(cells)) {
      const n = Number(k);
      if (!Number.isNaN(n)) rowNumberSet.add(n);
    }
    for (const [rk, rv] of Object.entries(sheet.rowData ?? {})) {
      const n = Number(rk);
      if (!Number.isNaN(n) && (typeof rv?.h === 'number' || rv?.hd === 1)) {
        rowNumberSet.add(n);
      }
    }
    for (const r of rowOutlineLevelMap.keys()) {
      rowNumberSet.add(r);
    }
    const rowNumbers = Array.from(rowNumberSet).sort((a, b) => a - b);

    const sharedFormulaMasters = new Map<string, { row: number; col: number; formula: string }>();
    for (const r of rowNumbers) {
      const rowObj = cells[r];
      if (!rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell?.si || !cell.f) continue;
        if (!sharedFormulaMasters.has(cell.si)) {
          sharedFormulaMasters.set(cell.si, {
            row: r,
            col: c,
            formula: cell.f.startsWith('=') ? cell.f.slice(1) : cell.f,
          });
        }
      }
    }

    const rowXmlList: string[] = [];
    for (const r of rowNumbers) {
      const rowObj = cells[r];
      const colNumbers = rowObj
        ? Object.keys(rowObj)
            .map(Number)
            .filter((n) => !Number.isNaN(n))
            .sort((a, b) => a - b)
        : [];
      const rh = sheet.rowData?.[r]?.h;
      const rOutlineLvl = rowOutlineLevelMap.get(r);
      const rOutlineAttr = rOutlineLvl ? ` outlineLevel="${rOutlineLvl}"` : '';
      const rCollapsedAttr = rowCollapsedSet.has(r) ? ' collapsed="1"' : '';
      const hiddenAttr =
        sheet.rowData?.[r]?.hd === 1 || rowHiddenByOutlineSet.has(r) ? ' hidden="1"' : '';
      if (colNumbers.length === 0 && typeof rh !== 'number' && !hiddenAttr && !rOutlineAttr) {
        continue;
      }

      const cellXmlList: string[] = [];
      for (const c of colNumbers) {
        const cell = rowObj?.[c];
        if (!cell) continue;
        const ref = cellCoordsToA1(r, c);
        const st = resolveCellStyle(cell, stylesMap);
        const sIdx = getStyleXfIndex(st);
        const sAttr = sIdx > 0 ? ` s="${sIdx}"` : '';

        let formula = cell.f && cell.f.startsWith('=') ? cell.f.slice(1) : cell.f;
        if (!formula && cell.si) {
          const master = sharedFormulaMasters.get(cell.si);
          if (master) {
            formula = shiftSharedFormulaBody(master.formula, r - master.row, c - master.col);
          }
        }
        if (formula) {
          const arrayRef =
            (cell as Record<string, any>).arrayFormulaRef ??
            (cell.custom as Record<string, any> | undefined)?.arrayFormulaRef;
          const fOpen = arrayRef
            ? `<f t="array" ref="${escapeXml(String(arrayRef))}">`
            : '<f>';
          const isFormulaErrorVal =
            typeof cell.v === 'string' &&
            cell.t !== CellValueType.FORCE_STRING &&
            (EXCEL_FORMULA_ERROR_STRINGS.has(cell.v.trim().toUpperCase()) ||
              (cell.custom as Record<string, unknown> | undefined)?.__xlsxErrorValue === true);
          if (typeof cell.v === 'number' && Number.isFinite(cell.v)) {
            cellXmlList.push(`<c r="${ref}"${sAttr}>${fOpen}${escapeXml(formula)}</f><v>${cell.v}</v></c>`);
          } else if (isFormulaErrorVal) {
            cellXmlList.push(
              `<c r="${ref}"${sAttr} t="e">${fOpen}${escapeXml(formula)}</f><v>${escapeXml(String(cell.v).trim())}</v></c>`
            );
          } else if (typeof cell.v === 'string' && cell.v !== '') {
            cellXmlList.push(
              `<c r="${ref}"${sAttr} t="str">${fOpen}${escapeXml(formula)}</f><v>${escapeXml(cell.v)}</v></c>`
            );
          } else if (typeof cell.v === 'boolean' || cell.t === CellValueType.BOOLEAN) {
            cellXmlList.push(
              `<c r="${ref}"${sAttr} t="b">${fOpen}${escapeXml(formula)}</f><v>${cell.v ? 1 : 0}</v></c>`
            );
          } else {
            cellXmlList.push(`<c r="${ref}"${sAttr}>${fOpen}${escapeXml(formula)}</f></c>`);
          }
          continue;
        }

        if (cell.v === undefined || cell.v === null || cell.v === '') {
          if (sIdx > 0) {
            cellXmlList.push(`<c r="${ref}"${sAttr}/>`);
          }
          continue;
        }

        const isDirectErrorVal =
          typeof cell.v === 'string' &&
          cell.t !== CellValueType.FORCE_STRING &&
          (EXCEL_FORMULA_ERROR_STRINGS.has(cell.v.trim().toUpperCase()) ||
            (cell.custom as Record<string, unknown> | undefined)?.__xlsxErrorValue === true);

        if (isDirectErrorVal) {
          cellXmlList.push(`<c r="${ref}"${sAttr} t="e"><v>${escapeXml(String(cell.v).trim())}</v></c>`);
        } else if (typeof cell.v === 'number' || (cell.t === CellValueType.NUMBER && !Number.isNaN(Number(cell.v)))) {
          cellXmlList.push(`<c r="${ref}"${sAttr}><v>${Number(cell.v)}</v></c>`);
        } else if (typeof cell.v === 'boolean' || cell.t === CellValueType.BOOLEAN) {
          cellXmlList.push(`<c r="${ref}"${sAttr} t="b"><v>${cell.v ? 1 : 0}</v></c>`);
        } else {
          const sstIdx = getSharedStringIdx(String(cell.v));
          cellXmlList.push(`<c r="${ref}"${sAttr} t="s"><v>${sstIdx}</v></c>`);
        }
      }

      const htAttr = typeof rh === 'number' ? ` ht="${Math.round(rh * 0.75 * 10) / 10}" customHeight="1"` : '';
      rowXmlList.push(
        `<row r="${r + 1}"${htAttr}${rOutlineAttr}${rCollapsedAttr}${hiddenAttr}>${cellXmlList.join('')}</row>`
      );
    }

    const merges = sheet.mergeData ?? [];
    const mergeXml =
      merges.length > 0
        ? `<mergeCells count="${merges.length}">${merges
            .map(
              (m) =>
                `<mergeCell ref="${cellCoordsToA1(m.startRow, m.startColumn)}:${cellCoordsToA1(m.endRow, m.endColumn)}"/>`
            )
            .join('')}</mergeCells>`
        : '';

    // Conditional Formatting (`<conditionalFormatting>`)
    const sheetCfRules = cfBySheet[sid] ?? [];
    const cfBlocksXml: string[] = [];
    for (const cfItem of sheetCfRules) {
      const sqref = rangesToSqref(cfItem?.ranges, cfItem?.sqref);
      if (!sqref) continue;
      const rCfg = cfItem?.rule ?? cfItem;
      if (!rCfg || typeof rCfg !== 'object') continue;
      const priority = Number(cfItem?.priority) > 0 ? Number(cfItem.priority) : nextCfPriority++;
      const stopAttr = cfItem?.stopIfTrue ? ' stopIfTrue="1"' : '';
      const styleCandidate = (rCfg.style ?? cfItem?.style) as Partial<IStyleData> | undefined;

      if (rCfg.type === 'colorScale') {
        const rawStops: any[] = Array.isArray(rCfg.config)
          ? rCfg.config
          : Array.isArray(rCfg.stops)
            ? rCfg.stops
            : [
                { value: { type: 'min' }, color: '#f87171' },
                { value: { type: 'max' }, color: '#34d399' },
              ];
        const cfvosXml = rawStops
          .map((s) => {
            const vType = s?.value?.type ?? s?.type ?? 'min';
            const vVal = s?.value?.value ?? s?.val;
            return `<cfvo type="${escapeXml(String(vType))}"${vVal !== undefined && vVal !== null ? ` val="${escapeXml(String(vVal))}"` : ''}/>`;
          })
          .join('');
        const colorsXml = rawStops
          .map((s) => `<color rgb="${toArgbHex(s?.color) || 'FF34D399'}"/>`)
          .join('');
        cfBlocksXml.push(
          `<conditionalFormatting sqref="${escapeXml(sqref)}"><cfRule type="colorScale" priority="${priority}">${`<colorScale>${cfvosXml}${colorsXml}</colorScale>`}</cfRule></conditionalFormatting>`
        );
      } else if (rCfg.type === 'dataBar') {
        const dbCfg = rCfg.config ?? rCfg;
        const minType = dbCfg?.min?.type ?? 'min';
        const minVal = dbCfg?.min?.value ?? dbCfg?.min?.val;
        const maxType = dbCfg?.max?.type ?? 'max';
        const maxVal = dbCfg?.max?.value ?? dbCfg?.max?.val;
        const barArgb = toArgbHex(dbCfg?.positiveColor ?? dbCfg?.color) || 'FF3B82F6';
        const showValAttr =
          dbCfg?.isShowValue === false || dbCfg?.showValue === false ? ' showValue="0"' : '';
        cfBlocksXml.push(
          `<conditionalFormatting sqref="${escapeXml(sqref)}"><cfRule type="dataBar" priority="${priority}"><dataBar${showValAttr}><cfvo type="${escapeXml(String(minType))}"${minVal !== undefined && minVal !== null ? ` val="${escapeXml(String(minVal))}"` : ''}/><cfvo type="${escapeXml(String(maxType))}"${maxVal !== undefined && maxVal !== null ? ` val="${escapeXml(String(maxVal))}"` : ''}/><color rgb="${barArgb}"/></dataBar></cfRule></conditionalFormatting>`
        );
      } else if (rCfg.type === 'iconSet') {
        const iconSetName = String(
          rCfg.iconSetType ??
            rCfg.iconType ??
            rCfg.config?.iconSet ??
            rCfg.config?.iconType ??
            rCfg.iconSet ??
            '3TrafficLights1'
        );
        const isReverse = Boolean(rCfg.reverse ?? rCfg.config?.reverse);
        const isShowVal =
          rCfg.isShowValue !== false &&
          rCfg.showValue !== false &&
          rCfg.config?.isShowValue !== false &&
          rCfg.config?.showValue !== false;
        const count = iconSetName.startsWith('5') ? 5 : iconSetName.startsWith('4') ? 4 : 3;
        const defaultPcts =
          count === 5 ? [0, 20, 40, 60, 80] : count === 4 ? [0, 25, 50, 75] : [0, 33, 67];
        const rawCfvos: any[] = Array.isArray(rCfg.cfvos)
          ? rCfg.cfvos
          : Array.isArray(rCfg.config)
            ? rCfg.config.map((step: any, i: number) => ({
                type: step?.value?.type ?? 'percent',
                value: step?.value?.value ?? defaultPcts[i] ?? 0,
              }))
            : defaultPcts.map((pct) => ({ type: 'percent', value: pct }));
        const cfvosXml = rawCfvos
          .slice(0, count)
          .map((v, i) => {
            const vt = v?.type ?? 'percent';
            const vv = v?.value ?? v?.val ?? defaultPcts[i] ?? 0;
            return `<cfvo type="${escapeXml(String(vt))}" val="${escapeXml(String(vv))}"/>`;
          })
          .join('');
        const revAttr = isReverse ? ' reverse="1"' : '';
        const showAttr = !isShowVal ? ' showValue="0"' : '';
        cfBlocksXml.push(
          `<conditionalFormatting sqref="${escapeXml(sqref)}"><cfRule type="iconSet" priority="${priority}"><iconSet iconSet="${escapeXml(iconSetName)}"${revAttr}${showAttr}>${cfvosXml}</iconSet></cfRule></conditionalFormatting>`
        );
      } else if (
        rCfg.type === 'containsText' ||
        (rCfg.type === 'highlightCell' &&
          (rCfg.subType === 'text' || rCfg.operator === 'containsText'))
      ) {
        const textVal = String(rCfg.text ?? rCfg.value ?? '');
        const dxfId = getDxfIndex(styleCandidate);
        const firstCell = sqref.split(/[\s:]/)[0] || 'A1';
        const rawFormula = rCfg.formula
          ? String(rCfg.formula).replace(/^=/, '')
          : `NOT(ISERROR(SEARCH("${textVal.replace(/"/g, '""')}",${firstCell})))`;
        cfBlocksXml.push(
          `<conditionalFormatting sqref="${escapeXml(sqref)}"><cfRule type="containsText" operator="containsText" text="${escapeXml(textVal)}"${dxfId !== undefined ? ` dxfId="${dxfId}"` : ''} priority="${priority}"${stopAttr}><formula>${escapeXml(rawFormula)}</formula></cfRule></conditionalFormatting>`
        );
      } else if (
        rCfg.type === 'expression' ||
        (rCfg.type === 'highlightCell' && rCfg.subType === 'formula')
      ) {
        const rawFormula = String(rCfg.formula ?? rCfg.formula1 ?? rCfg.value ?? '').replace(
          /^=/,
          ''
        );
        const dxfId = getDxfIndex(styleCandidate);
        cfBlocksXml.push(
          `<conditionalFormatting sqref="${escapeXml(sqref)}"><cfRule type="expression"${dxfId !== undefined ? ` dxfId="${dxfId}"` : ''} priority="${priority}"${stopAttr}><formula>${escapeXml(rawFormula)}</formula></cfRule></conditionalFormatting>`
        );
      } else if (rCfg.type === 'cellIs' || rCfg.type === 'highlightCell') {
        const op = normalizeOoxmlOperator(rCfg.operator) ?? 'greaterThan';
        const dxfId = getDxfIndex(styleCandidate);
        const f1 = Array.isArray(rCfg.value)
          ? rCfg.value[0]
          : (rCfg.formula1 ?? rCfg.formula ?? rCfg.value);
        const f2 = Array.isArray(rCfg.value) ? rCfg.value[1] : rCfg.formula2;
        const fXml = [
          f1 !== undefined && f1 !== null
            ? `<formula>${escapeXml(String(f1).replace(/^=/, ''))}</formula>`
            : '',
          f2 !== undefined && f2 !== null
            ? `<formula>${escapeXml(String(f2).replace(/^=/, ''))}</formula>`
            : '',
        ].join('');
        cfBlocksXml.push(
          `<conditionalFormatting sqref="${escapeXml(sqref)}"><cfRule type="cellIs" operator="${op}"${dxfId !== undefined ? ` dxfId="${dxfId}"` : ''} priority="${priority}"${stopAttr}>${fXml}</cfRule></conditionalFormatting>`
        );
      }
    }
    const conditionalFormattingXml = cfBlocksXml.join('');

    // Data Validations (`<dataValidations>`)
    const sheetDvRules = dvBySheet[sid] ?? [];
    const dvXmlItems: string[] = [];
    for (const rule of sheetDvRules) {
      const sqref = rangesToSqref(rule?.ranges, rule?.sqref);
      if (!sqref) continue;
      const rawType = String(rule?.type ?? 'any');
      const ooxmlType =
        rawType === 'listMultiple'
          ? 'list'
          : rawType === 'any' || rawType === 'none'
            ? ''
            : rawType;
      const op =
        ooxmlType && ooxmlType !== 'list' && ooxmlType !== 'custom'
          ? normalizeOoxmlOperator(rule?.operator) ??
            (rule?.formula2 !== undefined && rule?.formula2 !== null ? 'between' : 'greaterThanOrEqual')
          : undefined;
      const errStyle = mapErrorStyleToOoxml(rule?.errorStyle);
      const allowBlank = rule?.allowBlank === false ? 0 : 1;
      const showInput =
        rule?.showInputMessage === true || Boolean(rule?.promptTitle || rule?.prompt) ? 1 : 0;
      const showError = rule?.showErrorMessage === false ? 0 : 1;
      const errorMsg = rule?.error ?? rule?.errorMessage;

      const attrs: string[] = [];
      if (ooxmlType) attrs.push(`type="${escapeXml(ooxmlType)}"`);
      if (op) attrs.push(`operator="${op}"`);
      if (errStyle) attrs.push(`errorStyle="${errStyle}"`);
      attrs.push(`allowBlank="${allowBlank}"`);
      attrs.push(`showInputMessage="${showInput}"`);
      attrs.push(`showErrorMessage="${showError}"`);
      if (rule?.errorTitle) attrs.push(`errorTitle="${escapeXml(String(rule.errorTitle))}"`);
      if (errorMsg) attrs.push(`error="${escapeXml(String(errorMsg))}"`);
      if (rule?.promptTitle) attrs.push(`promptTitle="${escapeXml(String(rule.promptTitle))}"`);
      if (rule?.prompt) attrs.push(`prompt="${escapeXml(String(rule.prompt))}"`);
      attrs.push(`sqref="${escapeXml(sqref)}"`);

      const formulasXml: string[] = [];
      if (rule?.formula1 !== undefined && rule?.formula1 !== null && String(rule.formula1) !== '') {
        const rawF1 = String(rule.formula1);
        if (ooxmlType === 'list') {
          if (rawF1.startsWith('=')) {
            formulasXml.push(`<formula1>${escapeXml(rawF1.slice(1))}</formula1>`);
          } else if (rawF1.startsWith('"') && rawF1.endsWith('"')) {
            formulasXml.push(`<formula1>${escapeXml(rawF1)}</formula1>`);
          } else {
            formulasXml.push(`<formula1>${escapeXml(`"${rawF1}"`)}</formula1>`);
          }
        } else {
          formulasXml.push(
            `<formula1>${escapeXml(rawF1.startsWith('=') ? rawF1.slice(1) : rawF1)}</formula1>`
          );
        }
      }
      if (rule?.formula2 !== undefined && rule?.formula2 !== null && String(rule.formula2) !== '') {
        const rawF2 = String(rule.formula2);
        formulasXml.push(
          `<formula2>${escapeXml(rawF2.startsWith('=') ? rawF2.slice(1) : rawF2)}</formula2>`
        );
      }

      dvXmlItems.push(
        formulasXml.length > 0
          ? `<dataValidation ${attrs.join(' ')}>${formulasXml.join('')}</dataValidation>`
          : `<dataValidation ${attrs.join(' ')}/>`
      );
    }
    const dataValidationsXml =
      dvXmlItems.length > 0
        ? `<dataValidations count="${dvXmlItems.length}">${dvXmlItems.join('')}</dataValidations>`
        : '';

    // Floating Images (`SHEET_DRAWING_PLUGIN`) + Inline Cell `qrcode` / `barcode` / `image` Media
    let drawingTagXml = '';
    const anchorXmlList: string[] = [];
    const drawingRelsList: string[] = [];
    let picSeq = 1;

    const rawSheetDrawings = drawingBySheet[sid];
    const drawingDataMap = rawSheetDrawings?.data ?? rawSheetDrawings;
    if (drawingDataMap && typeof drawingDataMap === 'object') {
      const orderedIds: string[] = Array.isArray(rawSheetDrawings?.order)
        ? rawSheetDrawings.order
        : Object.keys(drawingDataMap);

      for (const dId of orderedIds) {
        const item = drawingDataMap[dId];
        if (!item) continue;
        if (isUniverChartDrawingItem(item)) {
          const msg = '检测到暂不支持浏览器原生 OOXML 导出的浮动图表组件，已跳过导出';
          if (strictMode) {
            throw new XlsxExportError('UNSUPPORTED_CHART', msg);
          }
          recordExportWarning(exportWarnings, {
            code: 'UNSUPPORTED_CHART',
            message: msg,
          });
          continue;
        }
        const srcUri = String(item.source ?? item.src ?? item.dataUri ?? '').trim();
        const dataUriMatch = srcUri.match(/^data:image\/(png|jpe?g|gif|webp|bmp);base64,([\s\S]+)$/i);
        if (!dataUriMatch) continue;

        const rawMimeSub = dataUriMatch[1].toLowerCase();
        const ext = rawMimeSub === 'jpeg' || rawMimeSub === 'jpg' ? 'jpg' : rawMimeSub;
        const imgBytes = base64ToBytes(dataUriMatch[2]);
        if (imgBytes.length === 0) continue;

        const mediaIdx = nextMediaIdx++;
        const rIdImg = `rIdImg${picSeq}`;
        usedImageExts.add(ext);

        extraZipFiles.push({
          name: `xl/media/image${mediaIdx}.${ext}`,
          content: imgBytes,
        });
        drawingRelsList.push(
          `<Relationship Id="${rIdImg}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${mediaIdx}.${ext}"/>`
        );

        const st = item.sheetTransform ?? item.docTransform ?? item;
        const t = item.transform ?? {};
        const fromCol =
          typeof st?.from?.column === 'number'
            ? st.from.column
            : Math.max(0, Math.floor((Number(t.left) || 0) / 88));
        const fromColOff = Math.round(
          ((typeof st?.from?.columnOffset === 'number'
            ? st.from.columnOffset
            : (Number(t.left) || 0) % 88) || 0) * EMU_PER_PIXEL
        );
        const fromRow =
          typeof st?.from?.row === 'number'
            ? st.from.row
            : Math.max(0, Math.floor((Number(t.top) || 0) / 24));
        const fromRowOff = Math.round(
          ((typeof st?.from?.rowOffset === 'number'
            ? st.from.rowOffset
            : (Number(t.top) || 0) % 24) || 0) * EMU_PER_PIXEL
        );

        const widthEmu = Math.round((Number(t.width ?? item.width) || 160) * EMU_PER_PIXEL);
        const heightEmu = Math.round((Number(t.height ?? item.height) || 120) * EMU_PER_PIXEL);
        const picName = escapeXml(String(item.drawingId || dId || `Picture ${picSeq}`));

        const picXml = `<xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="${picSeq}" name="${picName}"/>
        <xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="${rIdImg}"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthEmu}" cy="${heightEmu}"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      </xdr:spPr>
    </xdr:pic>`;

        const fromXml = `<xdr:from><xdr:col>${fromCol}</xdr:col><xdr:colOff>${fromColOff}</xdr:colOff><xdr:row>${fromRow}</xdr:row><xdr:rowOff>${fromRowOff}</xdr:rowOff></xdr:from>`;

        if (st?.to && typeof st.to.column === 'number' && typeof st.to.row === 'number') {
          const toCol = st.to.column;
          const toColOff = Math.round((Number(st.to.columnOffset) || 0) * EMU_PER_PIXEL);
          const toRow = st.to.row;
          const toRowOff = Math.round((Number(st.to.rowOffset) || 0) * EMU_PER_PIXEL);
          const toXml = `<xdr:to><xdr:col>${toCol}</xdr:col><xdr:colOff>${toColOff}</xdr:colOff><xdr:row>${toRow}</xdr:row><xdr:rowOff>${toRowOff}</xdr:rowOff></xdr:to>`;
          anchorXmlList.push(
            `<xdr:twoCellAnchor editAs="oneCell">${fromXml}${toXml}${picXml}<xdr:clientData/></xdr:twoCellAnchor>`
          );
        } else {
          anchorXmlList.push(
            `<xdr:oneCellAnchor>${fromXml}<xdr:ext cx="${widthEmu}" cy="${heightEmu}"/>${picXml}<xdr:clientData/></xdr:oneCellAnchor>`
          );
        }

        picSeq++;
      }
    }

    // Inline Cell Media (`renderType: 'qrcode' | 'barcode' | 'image'`)
    for (const r of rowNumbers) {
      const rowObj = cells[r];
      if (!rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell) continue;
        // Skip covered follower cells of merges so we only emit one anchor on the master cell
        const enclosingMerge = merges.find(
          (m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn
        );
        if (enclosingMerge && (r !== enclosingMerge.startRow || c !== enclosingMerge.startColumn)) {
          continue;
        }
        const meta = getCellYudaoMeta(cell);
        if (
          !meta?.renderType ||
          (meta.renderType !== 'qrcode' &&
            meta.renderType !== 'barcode' &&
            meta.renderType !== 'image' &&
            meta.renderType !== 'progress' &&
            meta.renderType !== 'rate' &&
            meta.renderType !== 'tag')
        ) {
          continue;
        }
        const rawText = cell.v !== undefined && cell.v !== null ? String(cell.v).trim() : '';
        if (!rawText) continue;

        let imgBytes: Uint8Array | null = null;
        let ext = 'png';
        if (meta.renderType === 'qrcode' || meta.renderType === 'barcode') {
          const resolvedLogo = meta.qrLogoDataUrl
            ? options?.resolvedImages?.get(meta.qrLogoDataUrl)
            : undefined;
          const raster = renderBarcodeOrQrToPngBytes({
            text: rawText,
            renderType: meta.renderType,
            barcodeFormat: meta.barcodeFormat,
            qrErrorLevel: meta.qrErrorLevel,
            qrLogoDataUrl: meta.qrLogoDataUrl,
            qrLogoSizeRatio: meta.qrLogoSizeRatio,
            resolvedLogo: resolvedLogo
              ? { bytes: resolvedLogo.bytes, mimeType: resolvedLogo.mimeType }
              : undefined,
            color: meta.barcodeColor,
            bgColor: meta.barcodeBgColor,
          });
          imgBytes = raster.bytes;
          ext = 'png';
        } else if (
          meta.renderType === 'progress' ||
          meta.renderType === 'rate' ||
          meta.renderType === 'tag'
        ) {
          const cellWForRich = Math.max(48, Math.round(sheet.columnData?.[c]?.w ?? 100));
          const cellHForRich = Math.max(20, Math.round(sheet.rowData?.[r]?.h ?? 26));
          const raster = renderRichCellVisualToPngBytes(
            meta.renderType,
            cell.v,
            meta,
            cellWForRich,
            cellHForRich
          );
          if (raster && raster.bytes.byteLength > 0) {
            imgBytes = raster.bytes;
            ext = 'png';
          }
        } else if (meta.renderType === 'image') {
          const resolved = options?.resolvedImages?.get(rawText) ?? decodeDataUriImageSync(rawText);
          if (resolved && resolved.bytes.byteLength > 0 && resolved.mimeType !== 'image/svg+xml') {
            imgBytes = resolved.bytes;
            ext =
              resolved.mimeType === 'image/jpeg'
                ? 'jpg'
                : resolved.mimeType === 'image/gif'
                  ? 'gif'
                  : 'png';
          }
        }
        if (!imgBytes || imgBytes.byteLength === 0) continue;

        const mediaIdx = nextMediaIdx++;
        const rIdImg = `rIdImg${picSeq}`;
        usedImageExts.add(ext);
        extraZipFiles.push({
          name: `xl/media/image${mediaIdx}.${ext}`,
          content: imgBytes,
        });
        drawingRelsList.push(
          `<Relationship Id="${rIdImg}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${mediaIdx}.${ext}"/>`
        );

        const endCol = enclosingMerge ? enclosingMerge.endColumn + 1 : c + 1;
        const endRow = enclosingMerge ? enclosingMerge.endRow + 1 : r + 1;
        const padEmu = 2 * EMU_PER_PIXEL;
        const cellW = Math.max(24, sheet.columnData?.[c]?.w ?? 100);
        const cellH = Math.max(20, sheet.rowData?.[r]?.h ?? 26);
        const cxEmu = Math.round(cellW * EMU_PER_PIXEL);
        const cyEmu = Math.round(cellH * EMU_PER_PIXEL);

        const picXml = `<xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="${picSeq}" name="CellMedia_${r}_${c}"/>
        <xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="${rIdImg}"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cxEmu}" cy="${cyEmu}"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      </xdr:spPr>
    </xdr:pic>`;

        const fromXml = `<xdr:from><xdr:col>${c}</xdr:col><xdr:colOff>${padEmu}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${padEmu}</xdr:rowOff></xdr:from>`;
        const toXml = `<xdr:to><xdr:col>${endCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${endRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`;
        anchorXmlList.push(
          `<xdr:twoCellAnchor editAs="oneCell">${fromXml}${toXml}${picXml}<xdr:clientData/></xdr:twoCellAnchor>`
        );
        picSeq++;
      }
    }

    // Native charts (`xl/charts/chartN.xml`) from template `ISheetFloatingChart`s on this sheet
    for (const chart of allTemplateCharts) {
      if (chart.isChartSheet) continue;
      const belongsHere = chart.sheetId
        ? chart.sheetId === sid || (Boolean(sheet.name) && chart.sheetId === sheet.name)
        : idx === 0;
      if (!belongsHere) continue;
      const chartBuild = buildXlsxChartPartXmlWithResult(chart, sheet, workingSnapshot);
      if (!chartBuild.ok) {
        if (strictMode) {
          throw new XlsxExportError(
            chartBuild.reason.code,
            chartBuild.reason.message,
            chartBuild.reason.ref
          );
        }
        recordExportWarning(exportWarnings, {
          code: chartBuild.reason.code,
          message: chartBuild.reason.message,
          ref: chartBuild.reason.ref,
        });
        continue;
      }
      const chartXml = chartBuild.xml;
      const chartIdx = nextChartIdx++;
      const chartPartPath = `xl/charts/chart${chartIdx}.xml`;
      const rIdChart = `rIdChart${chartIdx}`;
      chartPartNames.push(chartPartPath);
      extraZipFiles.push({ name: chartPartPath, content: chartXml });
      drawingRelsList.push(
        `<Relationship Id="${rIdChart}" Type="${XLSX_CHART_REL_TYPE}" Target="../charts/chart${chartIdx}.xml"/>`
      );
      anchorXmlList.push(buildXlsxChartAnchorXml(chart, sheet, picSeq++, rIdChart));
    }

    // Native Floating Shapes (`<xdr:sp>` / `<xdr:cxnSp>`) from `YUDAO_SHEETS_SHAPES` / `__templateMetadata.shapes`
    const sheetShapes = allShapes.filter(
      (s) =>
        s.sheetId === sid ||
        (Boolean(sheet.name) && s.sheetId === sheet.name) ||
        (!s.sheetId && idx === 0)
    );
    for (const sh of sheetShapes) {
      const leftPx = Math.max(0, Number(sh.left) || 0);
      const topPx = Math.max(0, Number(sh.top) || 0);
      const widthPx = Math.max(1, Number(sh.width) || 120);
      const heightPx = Math.max(1, Number(sh.height) || 60);
      const fromAnchor = sheetPxToAnchorCell(sheet, leftPx, topPx);
      const toAnchor = sheetPxToAnchorCell(sheet, leftPx + widthPx, topPx + heightPx);
      const fromXml = `<xdr:from><xdr:col>${fromAnchor.col}</xdr:col><xdr:colOff>${fromAnchor.colOffEmu}</xdr:colOff><xdr:row>${fromAnchor.row}</xdr:row><xdr:rowOff>${fromAnchor.rowOffEmu}</xdr:rowOff></xdr:from>`;
      const toXml = `<xdr:to><xdr:col>${toAnchor.col}</xdr:col><xdr:colOff>${toAnchor.colOffEmu}</xdr:colOff><xdr:row>${toAnchor.row}</xdr:row><xdr:rowOff>${toAnchor.rowOffEmu}</xdr:rowOff></xdr:to>`;

      const wEmu = Math.round(widthPx * EMU_PER_PIXEL);
      const hEmu = Math.round(heightPx * EMU_PER_PIXEL);
      const rotAttr =
        typeof sh.rotation === 'number' && sh.rotation !== 0
          ? ` rot="${Math.round(sh.rotation * 60000)}"`
          : '';
      const fillHex = (toArgbHex(sh.fillColor) || 'FFF3F5FF').slice(-6);
      const strokeHex = (toArgbHex(sh.strokeColor) || 'FF2C53F1').slice(-6);
      const textHex = (toArgbHex(sh.textColor) || 'FF1B1C1F').slice(-6);
      const strokeWidthEmu = Math.max(6350, Math.round((Number(sh.strokeWidth) || 1.5) * 9525));
      const shapeIdNum = picSeq++;
      const shapeName = escapeXml(sh.id || `Shape ${shapeIdNum}`);
      const arrowXml =
        sh.arrowEnd || sh.shapeType === 'connector' ? '<a:tailEnd type="triangle"/>' : '';

      if (sh.shapeType === 'line' || sh.shapeType === 'connector') {
        const descrParts = [
          `yudao-shape:${sh.shapeType}`,
          sh.startShapeId ? `start=${sh.startShapeId}` : '',
          sh.endShapeId ? `end=${sh.endShapeId}` : '',
        ]
          .filter(Boolean)
          .join(';');
        const cxnXml = `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${shapeIdNum}" name="${shapeName}" descr="${escapeXml(descrParts)}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm${rotAttr}><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${strokeWidthEmu}"><a:solidFill><a:srgbClr val="${strokeHex}"/></a:solidFill>${sh.arrowEnd ? '<a:tailEnd type="triangle"/>' : ''}</a:ln></xdr:spPr></xdr:cxnSp>`;
        anchorXmlList.push(
          `<xdr:twoCellAnchor>${fromXml}${toXml}${cxnXml}<xdr:clientData/></xdr:twoCellAnchor>`
        );
      } else {
        const prstGeom =
          sh.shapeType === 'roundRect'
            ? 'roundRect'
            : sh.shapeType === 'ellipse'
              ? 'ellipse'
              : sh.shapeType === 'diamond'
                ? 'diamond'
                : sh.shapeType === 'arrow' || sh.shapeType === 'rightArrow'
                  ? 'rightArrow'
                  : sh.shapeType === 'callout' || sh.shapeType === 'wedgeRoundRectCallout'
                    ? 'wedgeRoundRectCallout'
                    : 'rect';
        const fontSzVal = Math.max(600, Math.round((Number(sh.fontSize) || 12) * 100));
        const hasTextBody =
          (sh.text !== undefined && sh.text !== '') ||
          sh.textColor !== undefined ||
          sh.fontSize !== undefined;
        const txBodyXml = hasTextBody
          ? `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="${fontSzVal}"><a:solidFill><a:srgbClr val="${textHex}"/></a:solidFill></a:rPr><a:t>${escapeXml(sh.text ?? '')}</a:t></a:r></a:p></xdr:txBody>`
          : '';
        const textLinkAttr = sh.formula
          ? ` textlink="${escapeXml(sh.formula.replace(/^=/, ''))}"`
          : '';
        const spXml = `<xdr:sp macro=""${textLinkAttr}><xdr:nvSpPr><xdr:cNvPr id="${shapeIdNum}" name="${shapeName}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm${rotAttr}><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm><a:prstGeom prst="${prstGeom}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill><a:ln w="${strokeWidthEmu}"><a:solidFill><a:srgbClr val="${strokeHex}"/></a:solidFill>${arrowXml}</a:ln></xdr:spPr>${txBodyXml}</xdr:sp>`;
        anchorXmlList.push(
          `<xdr:twoCellAnchor>${fromXml}${toXml}${spXml}<xdr:clientData/></xdr:twoCellAnchor>`
        );
      }
    }

    if (anchorXmlList.length > 0) {
      const dIdx = nextDrawingIdx++;
      const drawingPartPath = `xl/drawings/drawing${dIdx}.xml`;
      drawingPartNames.push(drawingPartPath);

      const drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  ${anchorXmlList.join('\n  ')}
</xdr:wsDr>`;

      const drawingRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${drawingRelsList.join('\n  ')}
</Relationships>`;

      extraZipFiles.push({ name: drawingPartPath, content: drawingXml });
      extraZipFiles.push({ name: `xl/drawings/_rels/drawing${dIdx}.xml.rels`, content: drawingRelsXml });
      drawingTagXml = `<drawing r:id="rIdDrawing1" data-target="../drawings/drawing${dIdx}.xml"/>`;
    }

    const sheetRelsItems: string[] = [];
    if (drawingTagXml) {
      const targetMatch = drawingTagXml.match(/data-target="([^"]+)"/);
      if (targetMatch) {
        sheetRelsItems.push(
          `<Relationship Id="rIdDrawing1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="${targetMatch[1]}"/>`
        );
      }
      drawingTagXml = '<drawing r:id="rIdDrawing1"/>';
    }

    // Static Cell Notes (`xl/commentsN.xml`)
    const sheetNotesMap = new Map<string, { ref: string; text: string; author?: string }>();
    const rawGlobalNotes = Array.isArray(snapshotAny.cellNotes)
      ? (snapshotAny.cellNotes as ISheetCellNote[])
      : [];
    for (const n of rawGlobalNotes) {
      if (n.sheetId === sid && n.text) {
        const ref = n.cellRef || cellCoordsToA1(n.row, n.col);
        sheetNotesMap.set(ref, { ref, text: n.text, author: n.author });
      }
    }
    for (const r of rowNumbers) {
      const rowObj = cells[r];
      if (!rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell) continue;
        const noteText = (cell.custom as Record<string, any> | undefined)?.yudaoNote;
        if (typeof noteText === 'string' && noteText.trim() !== '') {
          const ref = cellCoordsToA1(r, c);
          if (!sheetNotesMap.has(ref)) {
            sheetNotesMap.set(ref, { ref, text: noteText });
          }
        }
      }
    }

    if (sheetNotesMap.size > 0) {
      const commentsPartPath = `xl/comments${idx + 1}.xml`;
      commentPartNames.push(commentsPartPath);
      const commentEntriesXml = Array.from(sheetNotesMap.values())
        .map(
          (nt) =>
            `<comment ref="${escapeXml(nt.ref)}" authorId="0"><text><t xml:space="preserve">${escapeXml(nt.text)}</t></text></comment>`
        )
        .join('');
      const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>Spreadsheet Author</author></authors>
  <commentList>${commentEntriesXml}</commentList>
</comments>`;
      extraZipFiles.push({ name: commentsPartPath, content: commentsXml });
      sheetRelsItems.push(
        `<Relationship Id="rIdComments1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments${idx + 1}.xml"/>`
      );
    }

    // Worksheet relationships to PivotTables hosted on this sheet
    for (const pb of generatedPivotBundles) {
      if (pb.targetSheetId === sid) {
        sheetRelsItems.push(
          `<Relationship Id="rIdPivot${pb.pivotIndex}" Type="${XLSX_PIVOT_TABLE_REL_TYPE}" Target="../pivotTables/pivotTable${pb.pivotIndex}.xml"/>`
        );
      }
    }

    if (sheetRelsItems.length > 0) {
      const sheetRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheetRelsItems.join('\n  ')}
</Relationships>`;
      extraZipFiles.push({
        name: `xl/worksheets/_rels/sheet${idx + 1}.xml.rels`,
        content: sheetRelsXml,
      });
    }

    const sheetPrintCfg: Partial<ISheetPrintConfig> = {
      ...(normalizedPrintResult.bySheetId[sid] ?? {}),
    };

    const isFitMode =
      sheetPrintCfg.scaleMode === 'fitWidth' ||
      sheetPrintCfg.scaleMode === 'fitHeight' ||
      sheetPrintCfg.scaleMode === 'fitPage' ||
      sheetPrintCfg.scaleMode === 'fitSinglePage';

    const tabColorArgb = sheet.tabColor ? toArgbHex(sheet.tabColor) : null;
    const tabColorXml = tabColorArgb ? `<tabColor rgb="${tabColorArgb}"/>` : '';
    const pageSetUpPrXml = isFitMode ? '<pageSetUpPr fitToPage="1"/>' : '';
    const sheetPrXml =
      tabColorXml || pageSetUpPrXml ? `<sheetPr>${tabColorXml}${pageSetUpPrXml}</sheetPr>` : '';

    // AutoFilter (`<autoFilter ref="..."/>`)
    let autoFilterXml = '';
    const rawAf = autoFilterBySheet[sid];
    if (rawAf && typeof rawAf === 'object') {
      const afRange = rawAf.ref ?? rawAf.range ?? ('startRow' in rawAf ? rawAf : undefined);
      const afSqref =
        typeof afRange === 'string'
          ? afRange
          : afRange && typeof afRange.startRow === 'number'
            ? rangesToSqref([afRange as IRange])
            : typeof rawAf.sqref === 'string'
              ? rawAf.sqref
              : '';
      if (afSqref) {
        autoFilterXml = `<autoFilter ref="${escapeXml(afSqref)}"/>`;
      }
    }

    // Independent Filter Views (`<customSheetViews><customSheetView guid="..."><autoFilter ref="...">...</autoFilter></customSheetView></customSheetViews>`)
    const combinedActiveViewMap: Record<string, string | null> = {
      ...(resourceTemplateMeta?.activeFilterViewBySheet ?? {}),
      ...(snapshotAny.__templateMetadata?.activeFilterViewBySheet ?? {}),
    };
    const authoritativeWbViews: ISheetFilterView[] = Array.isArray(
      snapshotAny.__templateMetadata?.filterViews
    )
      ? snapshotAny.__templateMetadata.filterViews
      : Array.isArray(filterViewsResList) && filterViewsResList.length > 0
        ? filterViewsResList
        : Array.isArray(resourceTemplateMeta?.filterViews)
          ? resourceTemplateMeta.filterViews
          : [];
    const combinedFilterViews: ISheetFilterView[] = [];
    const seenFvIds = new Set<string>();
    for (const srcList of [
      authoritativeWbViews,
      (sheet.custom as Record<string, any> | undefined)?.filterViews,
    ]) {
      if (!Array.isArray(srcList)) continue;
      for (const fv of srcList as ISheetFilterView[]) {
        if (!fv?.id || seenFvIds.has(fv.id)) continue;
        seenFvIds.add(fv.id);
        combinedFilterViews.push(fv);
      }
    }
    const sheetFilterViews = combinedFilterViews.filter(
      (fv) => fv.sheetId === sid || (sheet.name && fv.sheetId === sheet.name)
    );

    let customSheetViewsXml = '';
    if (sheetFilterViews.length > 0) {
      const toDeterministicGuid = (rawId: string): string => {
        const trimmed = rawId.trim();
        if (/^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$/.test(trimmed)) {
          return trimmed.toUpperCase();
        }
        let h1 = 0x811c9dc5;
        let h2 = 0x9e3779b9;
        let h3 = 0x85ebca6b;
        let h4 = 0xc2b2ae35;
        for (let ci = 0; ci < trimmed.length; ci++) {
          const code = trimmed.charCodeAt(ci);
          h1 = Math.imul(h1 ^ code, 0x01000193) >>> 0;
          h2 = Math.imul(h2 ^ (code + ci), 0x85ebca6b) >>> 0;
          h3 = Math.imul(h3 ^ (code * 31), 0xc2b2ae35) >>> 0;
          h4 = Math.imul(h4 ^ (code * 131), 0x27d4eb2f) >>> 0;
        }
        const hex32 = (n: number) => (n >>> 0).toString(16).padStart(8, '0').toUpperCase();
        const hex = `${hex32(h1)}${hex32(h2)}${hex32(h3)}${hex32(h4)}`;
        return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-8${hex.slice(17, 20)}-${hex.slice(20, 32)}}`;
      };

      const toOoxmlCustomFilterOp = (op?: string): string => {
        switch (op) {
          case '>':
          case 'gt':
          case 'greaterThan':
            return 'greaterThan';
          case '>=':
          case 'gte':
          case 'greaterThanOrEqual':
            return 'greaterThanOrEqual';
          case '<':
          case 'lt':
          case 'lessThan':
            return 'lessThan';
          case '<=':
          case 'lte':
          case 'lessThanOrEqual':
            return 'lessThanOrEqual';
          case '!=':
          case 'neq':
          case 'notEqual':
          case 'notContains':
            return 'notEqual';
          default:
            return 'equal';
        }
      };

      const viewXmlItems = sheetFilterViews.map((fv) => {
        const rawRef = (fv.range || 'A1:A1').includes('!')
          ? fv.range.slice(fv.range.indexOf('!') + 1)
          : fv.range || 'A1:A1';
        const parsedRef = parseA1Range(rawRef) ?? {
          startRow: 0,
          endRow: Math.max(0, (sheet.rowCount ?? 1) - 1),
          startColumn: 0,
          endColumn: Math.max(0, (sheet.columnCount ?? 1) - 1),
        };
        const cleanRefA1 = `${cellCoordsToA1(parsedRef.startRow, parsedRef.startColumn)}:${cellCoordsToA1(parsedRef.endRow, parsedRef.endColumn)}`;

        const filterColsXml: string[] = [];
        for (const [colKey, crit] of Object.entries(fv.criteriaByCol ?? {})) {
          const absCol = Number(colKey);
          if (!Number.isFinite(absCol) || !crit) continue;
          const colId = Math.max(0, absCol - parsedRef.startColumn);
          if (Array.isArray(crit)) {
            const items = crit
              .map((v) => `<filter val="${escapeXml(String(v))}"/>`)
              .join('');
            filterColsXml.push(`<filterColumn colId="${colId}"><filters>${items}</filters></filterColumn>`);
          } else {
            const cObj = crit as ISheetFilterCriterion;
            if (Array.isArray(cObj.values) && cObj.values.length > 0) {
              const items = cObj.values
                .map((v) => `<filter val="${escapeXml(String(v))}"/>`)
                .join('');
              filterColsXml.push(`<filterColumn colId="${colId}"><filters>${items}</filters></filterColumn>`);
            } else if (cObj.operator && (cObj.threshold !== undefined || cObj.value !== undefined)) {
              const rawVal = cObj.threshold !== undefined ? cObj.threshold : cObj.value;
              const ooxmlOp = toOoxmlCustomFilterOp(cObj.operator);
              const valStr =
                cObj.operator === 'contains'
                  ? `*${String(rawVal)}*`
                  : cObj.operator === 'notContains'
                    ? `*${String(rawVal)}*`
                    : String(rawVal);
              filterColsXml.push(
                `<filterColumn colId="${colId}"><customFilters><customFilter operator="${ooxmlOp}" val="${escapeXml(valStr)}"/></customFilters></filterColumn>`
              );
            }
          }
        }

        let sortStateXml = '';
        if (fv.sortSpec && Number.isFinite(fv.sortSpec.colIndex)) {
          const dataStartRow =
            parsedRef.endRow > parsedRef.startRow ? parsedRef.startRow + 1 : parsedRef.startRow;
          const sortStateRef = `${cellCoordsToA1(dataStartRow, parsedRef.startColumn)}:${cellCoordsToA1(parsedRef.endRow, parsedRef.endColumn)}`;
          const sortCol = Math.max(parsedRef.startColumn, Math.min(parsedRef.endColumn, fv.sortSpec.colIndex));
          const sortCondRef = `${cellCoordsToA1(dataStartRow, sortCol)}:${cellCoordsToA1(parsedRef.endRow, sortCol)}`;
          const isDesc = fv.sortSpec.order === 'desc' || fv.sortSpec.ascending === false;
          sortStateXml = `<sortState ref="${escapeXml(sortStateRef)}"><sortCondition ref="${escapeXml(sortCondRef)}"${isDesc ? ' descending="1"' : ''}/></sortState>`;
        }

        const isActive =
          combinedActiveViewMap[sid] !== undefined
            ? combinedActiveViewMap[sid] === fv.id
            : Boolean(fv.isActive);
        const guid = toDeterministicGuid(fv.id);
        const afInner = `${filterColsXml.join('')}${sortStateXml}`;
        const viewAutoFilterXml = afInner
          ? `<autoFilter ref="${escapeXml(cleanRefA1)}">${afInner}</autoFilter>`
          : `<autoFilter ref="${escapeXml(cleanRefA1)}"/>`;
        const metaAttrs: string[] = [
          `id="${escapeXml(fv.id)}"`,
          `name="${escapeXml(fv.name || fv.id)}"`,
          `active="${isActive ? '1' : '0'}"`,
        ];
        if (fv.createdBy) {
          metaAttrs.push(`createdBy="${escapeXml(fv.createdBy)}"`);
        }
        metaAttrs.push(`criteria="${escapeXml(JSON.stringify(fv.criteriaByCol ?? {}))}"`);
        if (fv.sortSpec) {
          metaAttrs.push(`sort="${escapeXml(JSON.stringify(fv.sortSpec))}"`);
        }
        const viewExtXml = `<extLst><ext uri="{8E4B7C12-5A9D-4F31-9B2C-1D6E8F0A3C54}"><filterViewMeta ${metaAttrs.join(' ')}/></ext></extLst>`;

        return `<customSheetView guid="${escapeXml(guid)}" filter="1" showAutoFilter="1">${viewAutoFilterXml}${viewExtXml}</customSheetView>`;
      });

      customSheetViewsXml = `<customSheetViews>${viewXmlItems.join('')}</customSheetViews>`;
    }

    // Print Options (`<printOptions .../>`)
    const printOptAttrs: string[] = [];
    if (sheetPrintCfg.horizontalCentered !== undefined) {
      printOptAttrs.push(`horizontalCentered="${sheetPrintCfg.horizontalCentered ? 1 : 0}"`);
    }
    if (sheetPrintCfg.verticalCentered !== undefined) {
      printOptAttrs.push(`verticalCentered="${sheetPrintCfg.verticalCentered ? 1 : 0}"`);
    }
    if (sheetPrintCfg.showGridlines !== undefined) {
      printOptAttrs.push(`gridLines="${sheetPrintCfg.showGridlines ? 1 : 0}"`, 'gridLinesSet="1"');
    }
    const headingsVal = sheetPrintCfg.headings ?? sheetPrintCfg.showRowColHeaders;
    if (headingsVal !== undefined) {
      printOptAttrs.push(`headings="${headingsVal ? 1 : 0}"`);
    }
    const printOptionsXml =
      printOptAttrs.length > 0 ? `<printOptions ${printOptAttrs.join(' ')}/>` : '';

    // Page Margins (`<pageMargins .../>`)
    const pageMarginsXml = buildOoxmlPageMarginsXml(sheetPrintCfg);

    // Page Setup (`<pageSetup .../>`)
    let paperSizeCode: number | undefined;
    if (sheetPrintCfg.paperSize && PAPER_SIZE_TO_OOXML_CODE[sheetPrintCfg.paperSize]) {
      paperSizeCode = PAPER_SIZE_TO_OOXML_CODE[sheetPrintCfg.paperSize];
    } else if (sheetPrintCfg.paperOrientation === 'A3_LANDSCAPE') {
      paperSizeCode = 8;
    } else if (
      sheetPrintCfg.paperOrientation === 'A4_PORTRAIT' ||
      sheetPrintCfg.paperOrientation === 'A4_LANDSCAPE'
    ) {
      paperSizeCode = 9;
    }

    let orientationVal: 'portrait' | 'landscape' | undefined;
    if (
      sheetPrintCfg.orientation === 'landscape' ||
      sheetPrintCfg.orientation === 'portrait'
    ) {
      orientationVal = sheetPrintCfg.orientation;
    } else if (
      sheetPrintCfg.paperOrientation === 'landscape' ||
      sheetPrintCfg.paperOrientation === 'A4_LANDSCAPE' ||
      sheetPrintCfg.paperOrientation === 'A3_LANDSCAPE'
    ) {
      orientationVal = 'landscape';
    } else if (
      sheetPrintCfg.paperOrientation === 'portrait' ||
      sheetPrintCfg.paperOrientation === 'A4_PORTRAIT'
    ) {
      orientationVal = 'portrait';
    }

    let fitToWidthAttr: number | undefined;
    let fitToHeightAttr: number | undefined;
    let scaleAttr: number | undefined;
    if (sheetPrintCfg.scaleMode === 'fitWidth') {
      fitToWidthAttr = sheetPrintCfg.fitToWidth ?? 1;
      fitToHeightAttr = sheetPrintCfg.fitToHeight ?? 0;
    } else if (sheetPrintCfg.scaleMode === 'fitHeight') {
      fitToWidthAttr = sheetPrintCfg.fitToWidth ?? 0;
      fitToHeightAttr = sheetPrintCfg.fitToHeight ?? 1;
    } else if (
      sheetPrintCfg.scaleMode === 'fitPage' ||
      sheetPrintCfg.scaleMode === 'fitSinglePage'
    ) {
      fitToWidthAttr = sheetPrintCfg.fitToWidth ?? 1;
      fitToHeightAttr = sheetPrintCfg.fitToHeight ?? 1;
    } else if (
      sheetPrintCfg.scaleMode === 'actual' ||
      typeof sheetPrintCfg.scale === 'number'
    ) {
      scaleAttr = Math.max(10, Math.min(400, Math.round(sheetPrintCfg.scale ?? 100)));
    }

    const pageSetupAttrs: string[] = [];
    if (paperSizeCode !== undefined) pageSetupAttrs.push(`paperSize="${paperSizeCode}"`);
    if (scaleAttr !== undefined) pageSetupAttrs.push(`scale="${scaleAttr}"`);
    if (orientationVal !== undefined) pageSetupAttrs.push(`orientation="${orientationVal}"`);
    if (fitToWidthAttr !== undefined) pageSetupAttrs.push(`fitToWidth="${fitToWidthAttr}"`);
    if (fitToHeightAttr !== undefined) pageSetupAttrs.push(`fitToHeight="${fitToHeightAttr}"`);
    const pageSetupXml =
      pageSetupAttrs.length > 0 ? `<pageSetup ${pageSetupAttrs.join(' ')}/>` : '';

    const resolvedHeaderCenter =
      sheetPrintCfg.headerCenter !== undefined
        ? sheetPrintCfg.headerCenter
        : sheetPrintCfg.headerTitle;
    const oddHeaderStr = buildOoxmlHeaderFooterString({
      left: sheetPrintCfg.headerLeft,
      center: resolvedHeaderCenter,
      right: sheetPrintCfg.headerRight,
    });
    const oddFooterStr = buildOoxmlHeaderFooterString({
      left: sheetPrintCfg.footerLeft,
      center: sheetPrintCfg.footerCenter,
      right: sheetPrintCfg.footerRight,
    });
    const headerFooterXml =
      oddHeaderStr || oddFooterStr
        ? `<headerFooter>${oddHeaderStr ? `<oddHeader>${escapeXml(oddHeaderStr)}</oddHeader>` : ''}${oddFooterStr ? `<oddFooter>${escapeXml(oddFooterStr)}</oddFooter>` : ''}</headerFooter>`
        : '';

    const validRowBreaks = Array.isArray(sheetPrintCfg.rowBreaks)
      ? Array.from(
          new Set(
            sheetPrintCfg.rowBreaks
              .map((n) => Math.floor(Number(n)))
              .filter((n) => Number.isFinite(n) && n >= 1)
          )
        ).sort((a, b) => a - b)
      : [];
    const rowBreaksXml =
      validRowBreaks.length > 0
        ? `<rowBreaks count="${validRowBreaks.length}" manualBreakCount="${validRowBreaks.length}">${validRowBreaks
            .map((id) => `<brk id="${id}" max="16383" man="1"/>`)
            .join('')}</rowBreaks>`
        : '';

    const validColBreaks = Array.isArray(sheetPrintCfg.colBreaks)
      ? Array.from(
          new Set(
            sheetPrintCfg.colBreaks
              .map((n) => Math.floor(Number(n)))
              .filter((n) => Number.isFinite(n) && n >= 1)
          )
        ).sort((a, b) => a - b)
      : [];
    const colBreaksXml =
      validColBreaks.length > 0
        ? `<colBreaks count="${validColBreaks.length}" manualBreakCount="${validColBreaks.length}">${validColBreaks
            .map((id) => `<brk id="${id}" max="1048575" man="1"/>`)
            .join('')}</colBreaks>`
        : '';

    // Excel 2010+ Sparklines (`<extLst><ext ...><x14:sparklineGroups>...</x14:sparklineGroups></ext></extLst>`)
    const sheetSparklines: ISheetSparklineConfig[] = [];
    const seenSparkKeys = new Set<string>();
    const pushSparkline = (sp: ISheetSparklineConfig, fallbackSqref?: string) => {
      if (!sp?.dataRange) return;
      const sqref = (
        sp.sqref ||
        sp.locationRef ||
        (sp as { location?: string }).location ||
        fallbackSqref ||
        ''
      ).trim();
      if (!sqref) return;
      const key = `${sqref.toUpperCase()}::${sp.dataRange.trim()}`;
      if (seenSparkKeys.has(key)) return;
      seenSparkKeys.add(key);
      sheetSparklines.push({ ...sp, sqref, locationRef: sqref });
    };
    for (const sp of sparklinesResBySheet[sid] ?? []) {
      pushSparkline(sp);
    }
    if (sheet.name && sparklinesResBySheet[sheet.name]) {
      for (const sp of sparklinesResBySheet[sheet.name]) {
        pushSparkline(sp);
      }
    }
    for (const r of rowNumbers) {
      const rowObj = cells[r];
      if (!rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell) continue;
        const spMeta = getCellYudaoMeta(cell)?.sparkline;
        if (spMeta) {
          pushSparkline(spMeta, cellCoordsToA1(r, c));
        }
      }
    }

    let sparklineExtLstXml = '';
    if (sheetSparklines.length > 0) {
      const sheetNameForRef = sheet.name || `Sheet${idx + 1}`;
      const sheetQual = /[^A-Za-z0-9_\u4e00-\u9fa5]/.test(sheetNameForRef)
        ? `'${sheetNameForRef.replace(/'/g, "''")}'`
        : sheetNameForRef;
      const groupsXml = sheetSparklines
        .map((sp) => {
          const rawType = String(sp.type || 'line');
          const ooxmlType =
            rawType === 'bar' || rawType === 'column'
              ? 'column'
              : rawType === 'winloss' || rawType === 'winLoss'
                ? 'stacked'
                : 'line';
          const grpAttrs: string[] = [`type="${ooxmlType}"`];
          if (sp.displayXAxis) grpAttrs.push('displayXAxis="1"');
          if (sp.markers) grpAttrs.push('markers="1"');
          if (sp.showHighPoint) grpAttrs.push('high="1"');
          if (sp.showLowPoint) grpAttrs.push('low="1"');
          if (sp.showFirstPoint) grpAttrs.push('first="1"');
          if (sp.showLastPoint) grpAttrs.push('last="1"');

          const serArgb = toArgbHex(sp.colorSeries ?? sp.color) || 'FF2C53F1';
          const negArgb = toArgbHex(sp.colorNegative ?? sp.negativeColor) || 'FFDC2626';
          const mrkArgb = toArgbHex(sp.colorMarkers ?? sp.markerColor) || serArgb;
          const rawF = sp.dataRange.trim().replace(/^=/, '');
          const qualifiedF = rawF.includes('!') ? rawF : `${sheetQual}!${rawF}`;
          const sqref = sp.sqref || sp.locationRef || 'A1';

          return `<x14:sparklineGroup ${grpAttrs.join(' ')}><x14:colorSeries rgb="${serArgb}"/><x14:colorNegative rgb="${negArgb}"/><x14:colorAxis rgb="FF000000"/><x14:colorMarkers rgb="${mrkArgb}"/><x14:sparklines><x14:sparkline><xm:f>${escapeXml(qualifiedF)}</xm:f><xm:sqref>${escapeXml(sqref)}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>`;
        })
        .join('');
      sparklineExtLstXml = `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${groupsXml}</x14:sparklineGroups></ext></extLst>`;
    }

    // Strict ECMA-376 CT_Worksheet sequence:
    // sheetPr -> sheetViews -> sheetFormatPr -> cols -> sheetData -> autoFilter -> mergeCells -> conditionalFormatting
    // -> dataValidations -> printOptions -> pageMargins -> pageSetup -> headerFooter -> rowBreaks -> colBreaks -> drawing -> extLst
    const wsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  ${sheetPrXml}
  ${sheetViewsXml}
  ${sheetFormatPrXml}
  ${colsXml}
  <sheetData>${rowXmlList.join('')}</sheetData>
  ${autoFilterXml}
  ${customSheetViewsXml}
  ${mergeXml}
  ${conditionalFormattingXml}
  ${dataValidationsXml}
  ${printOptionsXml}
  ${pageMarginsXml}
  ${pageSetupXml}
  ${headerFooterXml}
  ${rowBreaksXml}
  ${colBreaksXml}
  ${drawingTagXml}
  ${sparklineExtLstXml}
</worksheet>`;

    worksheetFiles.push({
      name: `xl/worksheets/sheet${idx + 1}.xml`,
      content: wsXml,
      title: sheet.name || `Sheet${idx + 1}`,
      sheetIdx: idx + 1,
      hidden: Boolean(sheet.hidden),
      printCfg: sheetPrintCfg,
    });
  });

  const sstXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">
  ${sharedStrings.map((s) => `<si><t xml:space="preserve">${escapeXml(s)}</t></si>`).join('')}
</sst>`;

  const numFmtsSectionXml =
    numFmtsXml.length > 0 ? `<numFmts count="${numFmtsXml.length}">${numFmtsXml.join('')}</numFmts>` : '';
  const dxfsSectionXml =
    dxfsXml.length > 0 ? `<dxfs count="${dxfsXml.length}">${dxfsXml.join('')}</dxfs>` : '<dxfs count="0"/>';

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  ${numFmtsSectionXml}
  <fonts count="${fontsXml.length}">${fontsXml.join('')}</fonts>
  <fills count="${fillsXml.length}">${fillsXml.join('')}</fills>
  <borders count="${bordersXml.length}">${bordersXml.join('')}</borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="${cellXfsXml.length}">${cellXfsXml.join('')}</cellXfs>
  ${dxfsSectionXml}
</styleSheet>`;

  const lockStruct = Boolean(
    snapshotAny.workbookStructureLocked || snapshotAny.custom?.workbookStructureLocked
  );
  const workbookProtectionXml = lockStruct ? '<workbookProtection lockStructure="1"/>' : '';

  const rawDefinedNames = (snapshotAny.definedNames ??
    snapshotAny.custom?.definedNames ??
    []) as ISheetDefinedName[];
  const mergedDefinedNames: ISheetDefinedName[] = Array.isArray(rawDefinedNames)
    ? [...rawDefinedNames]
    : [];

  worksheetFiles.forEach((w, zeroIdx) => {
    const pCfg = w.printCfg;
    if (pCfg.printArea !== undefined) {
      for (let i = mergedDefinedNames.length - 1; i >= 0; i--) {
        if (
          mergedDefinedNames[i]?.name === '_xlnm.Print_Area' &&
          mergedDefinedNames[i]?.localSheetId === zeroIdx
        ) {
          mergedDefinedNames.splice(i, 1);
        }
      }
      if (pCfg.printArea && pCfg.printArea.trim() !== '') {
        const formattedArea = formatOoxmlPrintAreaRef(w.title, pCfg.printArea);
        if (formattedArea) {
          mergedDefinedNames.push({
            name: '_xlnm.Print_Area',
            localSheetId: zeroIdx,
            refersTo: formattedArea,
          });
        }
      }
    }

    const hasPrintTitlesCfg =
      pCfg.repeatHeaderRow !== undefined ||
      pCfg.repeatHeaderRowRange !== undefined ||
      pCfg.repeatHeaderCol !== undefined;
    if (hasPrintTitlesCfg) {
      for (let i = mergedDefinedNames.length - 1; i >= 0; i--) {
        if (
          mergedDefinedNames[i]?.name === '_xlnm.Print_Titles' &&
          mergedDefinedNames[i]?.localSheetId === zeroIdx
        ) {
          mergedDefinedNames.splice(i, 1);
        }
      }
      const formattedTitles = formatOoxmlPrintTitlesRef(w.title, pCfg);
      if (formattedTitles) {
        mergedDefinedNames.push({
          name: '_xlnm.Print_Titles',
          localSheetId: zeroIdx,
          refersTo: formattedTitles,
        });
      }
    }
  });

  const definedNamesXml =
    mergedDefinedNames.length > 0
      ? `<definedNames>${mergedDefinedNames
          .filter((dn) => dn?.name && dn?.refersTo)
          .map((dn) => {
            const localAttr =
              typeof dn.localSheetId === 'number' ? ` localSheetId="${dn.localSheetId}"` : '';
            const commentAttr = dn.comment ? ` comment="${escapeXml(dn.comment)}"` : '';
            const cleanRef = dn.refersTo.startsWith('=') ? dn.refersTo.slice(1) : dn.refersTo;
            const escapedFormulaText = String(cleanRef)
              .replace(/&/g, '&amp;')
              .replace(/</g, '&lt;')
              .replace(/>/g, '&gt;');
            return `<definedName name="${escapeXml(dn.name)}"${localAttr}${commentAttr}>${escapedFormulaText}</definedName>`;
          })
          .join('')}</definedNames>`
      : '';

  const pivotCachesXml =
    generatedPivotBundles.length > 0
      ? `<pivotCaches>${generatedPivotBundles
          .map((pb) => `<pivotCache cacheId="${pb.cacheId}" r:id="rIdPivCache${pb.pivotIndex}"/>`)
          .join('')}</pivotCaches>`
      : '';

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  ${workbookProtectionXml}
  <sheets>
    ${worksheetFiles
      .map(
        (w) =>
          `<sheet name="${escapeXml(w.title)}" sheetId="${w.sheetIdx}"${w.hidden ? ' state="hidden"' : ''} r:id="rId${w.sheetIdx}"/>`
      )
      .join('')}
  </sheets>
  ${definedNamesXml}
  ${pivotCachesXml}
</workbook>`;

  const wbPivotCacheRelsXml = generatedPivotBundles
    .map(
      (pb) =>
        `<Relationship Id="rIdPivCache${pb.pivotIndex}" Type="${XLSX_PIVOT_CACHE_DEF_REL_TYPE}" Target="pivotCache/pivotCacheDefinition${pb.pivotIndex}.xml"/>`
    )
    .join('\n  ');

  if (
    allSlicers.length > 0 ||
    allTimelines.length > 0 ||
    allNamedFunctions.length > 0 ||
    exportedChartSheetMeta.length > 0
  ) {
    const serializedSlicers = allSlicers.map((sl) => {
      const ownerRef = resolveExportZeroSheetIdx(sl.sheetId);
      const pivRef = resolveExportZeroSheetIdx(sl.linkedPivotSheetId);
      return {
        ...sl,
        ...(ownerRef.zeroIdx !== undefined ? { __sheetIdx: ownerRef.zeroIdx } : {}),
        ...(ownerRef.sheetName ? { __sheetName: ownerRef.sheetName } : {}),
        ...(pivRef.zeroIdx !== undefined ? { __linkedPivotSheetIdx: pivRef.zeroIdx } : {}),
        ...(pivRef.sheetName ? { __linkedPivotSheetName: pivRef.sheetName } : {}),
      };
    });
    const serializedTimelines = allTimelines.map((tl) => {
      const ownerRef = resolveExportZeroSheetIdx(tl.sheetId);
      const pivRef = resolveExportZeroSheetIdx(tl.linkedPivotSheetId);
      return {
        ...tl,
        ...(ownerRef.zeroIdx !== undefined ? { __sheetIdx: ownerRef.zeroIdx } : {}),
        ...(ownerRef.sheetName ? { __sheetName: ownerRef.sheetName } : {}),
        ...(pivRef.zeroIdx !== undefined ? { __linkedPivotSheetIdx: pivRef.zeroIdx } : {}),
        ...(pivRef.sheetName ? { __linkedPivotSheetName: pivRef.sheetName } : {}),
      };
    });
    const wbCustomMetaXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<yudaoWorkbookMeta xmlns="urn:yudao:sheets:meta:v1">${escapeXml(
      JSON.stringify({
        slicers: serializedSlicers,
        timelines: serializedTimelines,
        namedFunctions: allNamedFunctions,
        chartSheets: exportedChartSheetMeta,
      })
    )}</yudaoWorkbookMeta>`;
    extraZipFiles.push({ name: 'customXml/item1.xml', content: wbCustomMetaXml });
  }

  const wbRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${worksheetFiles
    .map((w) =>
      w.isChartSheet
        ? `<Relationship Id="rId${w.sheetIdx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet${w.sheetIdx}.xml"/>`
        : `<Relationship Id="rId${w.sheetIdx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${w.sheetIdx}.xml"/>`
    )
    .join('')}
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  ${wbPivotCacheRelsXml}
</Relationships>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const mediaDefaultsXml = Array.from(usedImageExts)
    .map((ext) => {
      const mime =
        ext === 'jpg' || ext === 'jpeg'
          ? 'image/jpeg'
          : ext === 'gif'
            ? 'image/gif'
            : ext === 'webp'
              ? 'image/webp'
              : ext === 'bmp'
                ? 'image/bmp'
                : 'image/png';
      return `<Default Extension="${ext}" ContentType="${mime}"/>`;
    })
    .join('\n  ');

  const drawingOverridesXml = drawingPartNames
    .map(
      (dp) =>
        `<Override PartName="/${dp}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
    )
    .join('\n  ');

  const commentOverridesXml = commentPartNames
    .map(
      (cp) =>
        `<Override PartName="/${cp}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`
    )
    .join('\n  ');

  const chartOverridesXml = chartPartNames
    .map((cp) => `<Override PartName="/${cp}" ContentType="${XLSX_CHART_CONTENT_TYPE}"/>`)
    .join('\n  ');

  const pivotOverridesXml = generatedPivotBundles
    .flatMap((pb) => [
      `<Override PartName="/${pb.pivotTablePath}" ContentType="${XLSX_PIVOT_TABLE_CONTENT_TYPE}"/>`,
      `<Override PartName="/${pb.cacheDefPath}" ContentType="${XLSX_PIVOT_CACHE_DEF_CONTENT_TYPE}"/>`,
      `<Override PartName="/${pb.cacheRecordsPath}" ContentType="${XLSX_PIVOT_CACHE_RECORDS_CONTENT_TYPE}"/>`,
    ])
    .join('\n  ');

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${mediaDefaultsXml}
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  ${worksheetFiles
    .map((w) =>
      w.isChartSheet
        ? `<Override PartName="/${w.name}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/>`
        : `<Override PartName="/${w.name}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
    .join('')}
  ${drawingOverridesXml}
  ${chartOverridesXml}
  ${commentOverridesXml}
  ${pivotOverridesXml}
</Types>`;

  if (options?.warningsOut) {
    options.warningsOut.push(...exportWarnings);
  }

  const plainZipBytes = packStoreZip([
    { name: '[Content_Types].xml', content: contentTypesXml },
    { name: '_rels/.rels', content: rootRelsXml },
    { name: 'xl/workbook.xml', content: workbookXml },
    { name: 'xl/_rels/workbook.xml.rels', content: wbRelsXml },
    { name: 'xl/styles.xml', content: stylesXml },
    { name: 'xl/sharedStrings.xml', content: sstXml },
    ...worksheetFiles.map((w) => ({ name: w.name, content: w.content })),
    ...extraZipFiles,
  ]);

  if (options?.password !== undefined && options.password !== '') {
    return encryptXlsxBytes(plainZipBytes, options.password);
  }
  return plainZipBytes;
}

/**
 * Encodes a workbook snapshot to `.xlsx` bytes and returns structured fidelity/skip warnings
 * (`UNSUPPORTED_CHART`, `CHART_REF_SHEET_MISSING`, `CHART_BUILD_SKIPPED`).
 * Rejects with `XlsxExportError` when `options?.strict` or `options?.strictCharts` is `true`.
 */
export async function exportXlsxBytesWithReport(
  rawSnapshot: IWorkbookData,
  options?: IXlsxExportOptions
): Promise<IXlsxExportReport>;
export async function exportXlsxBytesWithReport(
  rawSnapshot: IWorkbookData,
  data: Record<string, unknown> | undefined,
  options?: IXlsxExportOptions
): Promise<IXlsxExportReport>;
export async function exportXlsxBytesWithReport(
  rawSnapshot: IWorkbookData,
  dataOrOptions?: Record<string, unknown> | IXlsxExportOptions,
  maybeOptions?: IXlsxExportOptions
): Promise<IXlsxExportReport> {
  const { data, options } = resolveExportDataAndOptions(dataOrOptions, maybeOptions);
  const warnings: IXlsxExportWarning[] = [];
  const bytes = exportXlsxBytes(rawSnapshot, data, {
    ...options,
    warningsOut: warnings,
  });
  return { bytes, warnings };
}

/** Alias for `exportXlsxBytes` */
export const encodeXlsx = exportXlsxBytes;

/**
 * Concurrent stream decompression (`pipeThrough` + `Promise.all` fallback) preventing Chrome 158+
 * `DecompressionStream` backpressure deadlocks when uncompressed XML exceeds 64KB!
 */
export async function inflateRawBytes(
  compressed: Uint8Array,
  format: 'deflate-raw' | 'deflate' | 'gzip' = 'deflate-raw'
): Promise<Uint8Array> {
  const ds = new DecompressionStream(format);
  const srcCopy = new Uint8Array(compressed);
  if (typeof Blob !== 'undefined' && typeof Blob.prototype.stream === 'function') {
    return new Uint8Array(
      await new Response(new Blob([srcCopy]).stream().pipeThrough(ds)).arrayBuffer()
    );
  }
  const writer = ds.writable.getWriter();
  const [, ab] = await Promise.all([
    writer
      .write(srcCopy)
      .then(() => writer.close())
      .catch(() => {}),
    new Response(ds.readable).arrayBuffer(),
  ]);
  return new Uint8Array(ab);
}

async function readZipEntriesStrict(bytes: Uint8Array): Promise<{
  textFiles: Map<string, string>;
  binaryFiles: Map<string, Uint8Array>;
  allEntryNames: string[];
}> {
  if (!bytes || bytes.length < 22) {
    throw new XlsxImportError('INVALID_ZIP', '无效的 XLSX 文件：字节长度不足，不是合法的 ZIP 归档');
  }
  const textFiles = new Map<string, string>();
  const binaryFiles = new Map<string, Uint8Array>();
  const allEntryNames: string[] = [];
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
    throw new XlsxImportError('INVALID_ZIP', '无效的 XLSX 文件：未找到 ZIP 中央目录签名（不是标准 .xlsx 格式）');
  }

  const entryCount = view.getUint16(eocdOffset + 10, true);
  let cdOffset = view.getUint32(eocdOffset + 16, true);

  const extractRawBytes = async (
    name: string,
    method: number,
    localHeaderOffset: number,
    compSize: number
  ): Promise<Uint8Array> => {
    if (localHeaderOffset + 30 > bytes.length) {
      throw new XlsxImportError('CORRUPT_ARCHIVE', `XLSX 条目偏移越界: ${name}`);
    }
    const localNameLen = view.getUint16(localHeaderOffset + 26, true);
    const localExtraLen = view.getUint16(localHeaderOffset + 28, true);
    const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
    if (dataStart + compSize > bytes.length) {
      throw new XlsxImportError('CORRUPT_ARCHIVE', `XLSX 条目数据不完整或已损坏: ${name}`);
    }
    const compressed = bytes.subarray(dataStart, dataStart + compSize);
    if (method === 0) {
      return new Uint8Array(compressed);
    }
    if (method === 8) {
      if (typeof DecompressionStream === 'undefined') {
        throw new XlsxImportError(
          'DECOMPRESSION_UNSUPPORTED',
          '当前浏览器环境不支持 DecompressionStream，无法在本地解压标准压缩 XLSX，请切换为「服务端处理」导入'
        );
      }
      try {
        return await inflateRawBytes(compressed, 'deflate-raw');
      } catch (err: any) {
        throw new XlsxImportError(
          'CORRUPT_ARCHIVE',
          `XLSX 压缩流解压失败 (${name}): ${err?.message || String(err)}`
        );
      }
    }
    throw new XlsxImportError(
      'DECOMPRESSION_UNSUPPORTED',
      `不支持的 ZIP 压缩算法 (method=${method})，请改用「服务端处理」导入`
    );
  };

  for (let idx = 0; idx < entryCount && cdOffset + 46 <= bytes.length; idx++) {
    if (view.getUint32(cdOffset, true) !== 0x02014b50) {
      throw new XlsxImportError('CORRUPT_ARCHIVE', 'XLSX 归档中央目录损坏，无法安全解析');
    }
    const method = view.getUint16(cdOffset + 10, true);
    const compSize = view.getUint32(cdOffset + 20, true);
    const nameLen = view.getUint16(cdOffset + 28, true);
    const extraLen = view.getUint16(cdOffset + 30, true);
    const commentLen = view.getUint16(cdOffset + 32, true);
    const localHeaderOffset = view.getUint32(cdOffset + 42, true);
    const name = decoder.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));
    allEntryNames.push(name);

    if (name.endsWith('.xml') || name.endsWith('.rels')) {
      const raw = await extractRawBytes(name, method, localHeaderOffset, compSize);
      textFiles.set(name, decoder.decode(raw));
    } else if (
      name.startsWith('xl/media/') ||
      /\.(png|jpe?g|gif|webp|bmp)$/i.test(name)
    ) {
      const raw = await extractRawBytes(name, method, localHeaderOffset, compSize);
      binaryFiles.set(name, raw);
    }

    cdOffset += 46 + nameLen + extraLen + commentLen;
  }

  return { textFiles, binaryFiles, allEntryNames };
}

const BUILTIN_NUM_FMTS: Record<number, string> = {
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  14: 'yyyy-mm-dd',
  22: 'yyyy-mm-dd hh:mm',
  49: '@',
};

function parseStylesXmlToUniverStyles(stylesXml: string): {
  stylesMap: Record<string, IStyleData>;
  xfToStyleId: Map<number, string>;
  dxfStyles: IStyleData[];
} {
  const stylesMap: Record<string, IStyleData> = {};
  const xfToStyleId = new Map<number, string>();
  const dxfStyles: IStyleData[] = [];
  if (!stylesXml) return { stylesMap, xfToStyleId, dxfStyles };

  const numFmts = new Map<number, string>(Object.entries(BUILTIN_NUM_FMTS).map(([k, v]) => [Number(k), v]));
  for (const m of stylesXml.matchAll(/<numFmt\b[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"/g)) {
    numFmts.set(Number(m[1]), unescapeXml(m[2]));
  }

  const fonts: Array<Partial<IStyleData>> = [];
  const fontsBlock = stylesXml.match(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/)?.[1] ?? '';
  for (const fm of fontsBlock.matchAll(/<font\b[^>]*>([\s\S]*?)<\/font>/g)) {
    const fXml = fm[1];
    const st: Partial<IStyleData> = {};
    if (/<b(?:\s|\/|>)/.test(fXml) && !/<b\s[^>]*val="(?:0|false)"/.test(fXml)) st.bl = 1;
    if (/<i(?:\s|\/|>)/.test(fXml) && !/<i\s[^>]*val="(?:0|false)"/.test(fXml)) st.it = 1;
    if (/<u(?:\s|\/|>)/.test(fXml) && !/<u\s[^>]*val="none"/.test(fXml)) st.ul = { s: 1 };
    if (/<strike(?:\s|\/|>)/.test(fXml) && !/<strike\s[^>]*val="(?:0|false)"/.test(fXml)) st.st = { s: 1 };
    const sz = fXml.match(/<sz\s[^>]*val="([0-9.]+)"/)?.[1];
    if (sz) st.fs = Number(sz);
    const name = fXml.match(/<name\s[^>]*val="([^"]+)"/)?.[1];
    if (name) st.ff = unescapeXml(name);
    const rgb = fXml.match(/<color\s[^>]*rgb="([0-9a-fA-F]{6,8})"/)?.[1];
    if (rgb) st.cl = { rgb: `#${rgb.slice(-6)}` };
    fonts.push(st);
  }

  const fills: Array<string | undefined> = [];
  const fillsBlock = stylesXml.match(/<fills\b[^>]*>([\s\S]*?)<\/fills>/)?.[1] ?? '';
  for (const flm of fillsBlock.matchAll(/<fill\b[^>]*>([\s\S]*?)<\/fill>/g)) {
    const flXml = flm[1];
    if (/<patternFill\s[^>]*patternType="solid"/.test(flXml)) {
      const rgb = flXml.match(/<fgColor\s[^>]*rgb="([0-9a-fA-F]{6,8})"/)?.[1];
      fills.push(rgb ? `#${rgb.slice(-6)}` : undefined);
    } else {
      fills.push(undefined);
    }
  }

  const parseEdge = (bXml: string, tag: string): IBorderStyleData | undefined => {
    const m = bXml.match(new RegExp(`<${tag}\\s+style="([^"]+)"(?:\\s*/>|>([\\s\\S]*?)</${tag}>)`));
    if (!m || m[1] === 'none') return undefined;
    const rgb = m[2]?.match(/rgb="([0-9a-fA-F]{6,8})"/)?.[1];
    return {
      s: mapOoxmlToBorderStyle(m[1]),
      cl: { rgb: rgb ? `#${rgb.slice(-6)}` : '#000000' },
    };
  };

  const borders: Array<IStyleData['bd'] | undefined> = [];
  const bordersBlock = stylesXml.match(/<borders\b[^>]*>([\s\S]*?)<\/borders>/)?.[1] ?? '';
  for (const bm of bordersBlock.matchAll(/<border\b[^>]*>([\s\S]*?)<\/border>/g)) {
    const bXml = bm[1];
    const l = parseEdge(bXml, 'left');
    const r = parseEdge(bXml, 'right');
    const t = parseEdge(bXml, 'top');
    const b = parseEdge(bXml, 'bottom');
    borders.push(l || r || t || b ? { l, r, t, b } : undefined);
  }

  const cellXfsBlock = stylesXml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)?.[1] ?? '';
  let xfIdx = 0;
  for (const xfm of cellXfsBlock.matchAll(/<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/g)) {
    const attrs = xfm[1];
    const inner = xfm[2] ?? '';
    const numFmtId = Number(attrs.match(/\bnumFmtId="(\d+)"/)?.[1] ?? 0);
    const fontId = Number(attrs.match(/\bfontId="(\d+)"/)?.[1] ?? 0);
    const fillId = Number(attrs.match(/\bfillId="(\d+)"/)?.[1] ?? 0);
    const borderId = Number(attrs.match(/\bborderId="(\d+)"/)?.[1] ?? 0);

    const style: IStyleData = {
      ...(fonts[fontId] ?? {}),
    };
    if (fills[fillId]) {
      style.bg = { rgb: fills[fillId]! };
    }
    if (borders[borderId]) {
      style.bd = borders[borderId];
    }
    const pattern = numFmts.get(numFmtId);
    if (pattern) {
      style.n = { pattern };
    }
    const hAlign = inner.match(/\bhorizontal="([^"]+)"/)?.[1];
    if (hAlign === 'center') style.ht = 2;
    else if (hAlign === 'right') style.ht = 3;
    else if (hAlign === 'left') style.ht = 1;

    const vAlign = inner.match(/\bvertical="([^"]+)"/)?.[1];
    if (vAlign === 'top') style.vt = 1;
    else if (vAlign === 'center') style.vt = 2;
    else if (vAlign === 'bottom') style.vt = 3;

    if (inner.includes('wrapText="1"') || inner.includes('wrapText="true"')) {
      style.tb = 3;
    }

    if (xfIdx > 0 && Object.keys(style).length > 0) {
      const sId = `s_${xfIdx}`;
      stylesMap[sId] = style;
      xfToStyleId.set(xfIdx, sId);
    }
    xfIdx++;
  }

  // Parse `<dxfs>` differential formatting styles
  const dxfsBlock = stylesXml.match(/<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/)?.[1] ?? '';
  for (const dm of dxfsBlock.matchAll(/<dxf\b[^>]*?(?:\/>|>([\s\S]*?)<\/dxf>)/g)) {
    const dXml = dm[1] ?? '';
    const dSt: IStyleData = {};
    const fSub = dXml.match(/<font\b[^>]*>([\s\S]*?)<\/font>/)?.[1];
    if (fSub) {
      if (/<b(?:\s|\/|>)/.test(fSub) && !/<b\s[^>]*val="(?:0|false)"/.test(fSub)) dSt.bl = 1;
      if (/<i(?:\s|\/|>)/.test(fSub) && !/<i\s[^>]*val="(?:0|false)"/.test(fSub)) dSt.it = 1;
      const fRgb = fSub.match(/<color\s[^>]*rgb="([0-9a-fA-F]{6,8})"/)?.[1];
      if (fRgb) dSt.cl = { rgb: `#${fRgb.slice(-6).toLowerCase()}` };
    }
    const flSub = dXml.match(/<fill\b[^>]*>([\s\S]*?)<\/fill>/)?.[1];
    if (flSub) {
      const bgRgb =
        flSub.match(/<bgColor\s[^>]*rgb="([0-9a-fA-F]{6,8})"/)?.[1] ??
        flSub.match(/<fgColor\s[^>]*rgb="([0-9a-fA-F]{6,8})"/)?.[1];
      if (bgRgb) dSt.bg = { rgb: `#${bgRgb.slice(-6).toLowerCase()}` };
    }
    dxfStyles.push(dSt);
  }

  return { stylesMap, xfToStyleId, dxfStyles };
}

function parseRelsXml(relsXml: string | undefined, ownerPartPath: string): Map<string, string> {
  const map = new Map<string, string>();
  if (!relsXml) return map;
  for (const rm of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const attrs = rm[1];
    const id = attrs.match(/\bId="([^"]+)"/)?.[1];
    const target = attrs.match(/\bTarget="([^"]+)"/)?.[1];
    if (id && target) {
      map.set(id, resolveZipRelativePath(ownerPartPath, target));
    }
  }
  return map;
}

function resolveImportNameAndOptions(
  workbookNameOrOptions?: string | IXlsxImportOptions,
  maybeOptions?: IXlsxImportOptions
): { workbookName: string; password?: string } {
  if (typeof workbookNameOrOptions === 'string') {
    return {
      workbookName: workbookNameOrOptions || maybeOptions?.workbookName || 'Imported Workbook',
      password: maybeOptions?.password,
    };
  }
  if (workbookNameOrOptions && typeof workbookNameOrOptions === 'object') {
    return {
      workbookName:
        workbookNameOrOptions.workbookName || maybeOptions?.workbookName || 'Imported Workbook',
      password: workbookNameOrOptions.password ?? maybeOptions?.password,
    };
  }
  return {
    workbookName: maybeOptions?.workbookName || 'Imported Workbook',
    password: maybeOptions?.password,
  };
}

/**
 * Pure-frontend `.xlsx` reader returning both `workbookData` and an explicit warning/loss report.
 * Resolves worksheet targets via `xl/_rels/workbook.xml.rels`, supports arbitrary column counts (>100),
 * parses `xl/styles.xml` (`<dxfs>`), `<dataValidations>`, `<conditionalFormatting>`, and floating
 * images (`xl/drawings/drawingN.xml` + `xl/media/*`), transparently authenticates & decrypts
 * password-protected `.xlsx` archives, and throws `XlsxImportError` / `XlsxExportError` on invalid archives!
 */
export async function parseXlsxBytesWithReport(
  bytes: Uint8Array,
  workbookNameOrOptions?: string | IXlsxImportOptions,
  maybeOptions?: IXlsxImportOptions
): Promise<IXlsxImportReport> {
  const { workbookName, password } = resolveImportNameAndOptions(
    workbookNameOrOptions,
    maybeOptions
  );
  const effectiveBytes = isEncryptedXlsxBytes(bytes)
    ? decryptXlsxBytes(bytes, password)
    : bytes;

  const { textFiles: files, binaryFiles, allEntryNames } = await readZipEntriesStrict(
    effectiveBytes
  );
  const workbookXml = files.get('xl/workbook.xml');
  if (!workbookXml) {
    throw new XlsxImportError(
      'MISSING_WORKBOOK_XML',
      '无效的 XLSX 文件：压缩包内缺少 xl/workbook.xml 主工作簿部件'
    );
  }

  const wbId = `wb-${generateRandomId(6)}`;

  const sstXml = files.get('xl/sharedStrings.xml') ?? '';
  const sharedStrings: string[] = [];
  for (const siMatch of sstXml.matchAll(/<si[\s>]([\s\S]*?)<\/si>/g)) {
    const texts = Array.from(siMatch[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)).map((m) =>
      unescapeXml(m[1])
    );
    sharedStrings.push(texts.join(''));
  }

  // Resolve relationship ID -> worksheet / theme target path
  const wbRelsXmlRaw = files.get('xl/_rels/workbook.xml.rels');
  const wbRelsMap = parseRelsXml(wbRelsXmlRaw, 'xl/workbook.xml');
  let themePartPath: string | undefined;
  if (wbRelsXmlRaw) {
    for (const rm of wbRelsXmlRaw.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
      const rAttrs = rm[1];
      const rType = rAttrs.match(/\bType="([^"]+)"/)?.[1] ?? '';
      const rTarget = rAttrs.match(/\bTarget="([^"]+)"/)?.[1];
      if (rTarget && rType.endsWith('/theme')) {
        themePartPath = resolveZipRelativePath('xl/workbook.xml', rTarget);
        break;
      }
    }
  }
  if (!themePartPath) {
    themePartPath = files.has('xl/theme/theme1.xml')
      ? 'xl/theme/theme1.xml'
      : allEntryNames.find((n) => /^xl\/theme\/theme\d*\.xml$/i.test(n));
  }
  const themeColors = parseXlsxThemeColors(themePartPath ? files.get(themePartPath) : undefined);

  const { stylesMap, xfToStyleId, dxfStyles } = parseStylesXmlToUniverStyles(
    files.get('xl/styles.xml') ?? ''
  );

  const sheetMetaList: Array<{ name: string; targetPath: string; index: number; hidden?: boolean }> = [];
  let sIdx = 1;
  for (const sm of workbookXml.matchAll(/<sheet\b([^>]*)\/?>/g)) {
    const attrs = sm[1];
    const name = unescapeXml(attrs.match(/\bname="([^"]*)"/)?.[1] || `Sheet${sIdx}`);
    const rId = attrs.match(/\br:id="([^"]+)"/)?.[1];
    const isHidden = /\bstate="(?:hidden|veryHidden)"/i.test(attrs);
    const targetPath = (rId && wbRelsMap.get(rId)) || `xl/worksheets/sheet${sIdx}.xml`;
    sheetMetaList.push({ name, targetPath, index: sIdx++, ...(isHidden ? { hidden: true } : {}) });
  }
  if (sheetMetaList.length === 0) {
    sheetMetaList.push({ name: 'Sheet1', targetPath: 'xl/worksheets/sheet1.xml', index: 1 });
  }

  // Parse `<workbookProtection lockStructure="1"/>` and `<definedNames>`
  const workbookStructureLocked = /<workbookProtection\b[^>]*\blockStructure="(?:1|true)"/i.test(
    workbookXml
  );
  const parsedDefinedNames: ISheetDefinedName[] = [];
  const dnBlock = workbookXml.match(/<definedNames\b[^>]*>([\s\S]*?)<\/definedNames>/)?.[1] ?? '';
  for (const dnm of dnBlock.matchAll(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g)) {
    const dAttrs = dnm[1];
    const dBody = unescapeXml(dnm[2].trim());
    const name = dAttrs.match(/\bname="([^"]+)"/)?.[1];
    if (!name || !dBody) continue;
    const localSheetIdStr = dAttrs.match(/\blocalSheetId="(\d+)"/)?.[1];
    const commentStr = dAttrs.match(/\bcomment="([^"]*)"/)?.[1];
    parsedDefinedNames.push({
      name: unescapeXml(name),
      refersTo: dBody.startsWith('=') ? dBody : `=${dBody}`,
      ...(localSheetIdStr !== undefined ? { localSheetId: Number(localSheetIdStr) } : {}),
      ...(commentStr !== undefined ? { comment: unescapeXml(commentStr) } : {}),
    });
  }

  const warnings: IXlsxImportWarning[] = [];
  const chartParseWarnings: IXlsxChartParseWarning[] = [];
  // Count only `chartSpace` parts: Excel also writes `styleN.xml` / `colorsN.xml` / `_rels` per chart.
  const chartPartPaths = allEntryNames.filter(
    (n) =>
      n.startsWith('xl/charts/') &&
      !n.includes('/_rels/') &&
      /<(?:[\w-]+:)?chartSpace\b/.test(files.get(n) ?? '')
  );
  // Chart parts restored as template `ISheetFloatingChart`s (the rest stay `UNSUPPORTED_CHART`)
  const mappedChartPaths = new Set<string>();
  const importedCharts: ISheetFloatingChart[] = [];
  const importedChartSheets: Record<
    string,
    { isChartSheet: true; chartId: string; sourceSheetId: string }
  > = {};
  const importedShapes: ISheetFloatingShape[] = [];
  const importedOutlines: ISheetOutlineGroup[] = [];
  const importedFilterViews: ISheetFilterView[] = [];
  const importedActiveFilterViewBySheet: Record<string, string | null> = {};
  const sparklinesOutBySheet: Record<string, ISheetSparklineConfig[]> = {};

  let parsedCustomWorkbookMeta:
    | {
        slicers?: Array<ISheetSlicerConfig & Record<string, any>>;
        timelines?: Array<ISheetTimelineConfig & Record<string, any>>;
        namedFunctions?: ISheetNamedFunction[];
        chartSheets?: Array<{
          zeroSheetIdx?: number;
          sheetName?: string;
          sourceZeroIdx?: number;
          sourceSheetName?: string;
          chart?: ISheetFloatingChart;
        }>;
      }
    | undefined;
  const customMetaXml = files.get('customXml/item1.xml');
  if (customMetaXml) {
    const metaBody = customMetaXml.match(
      /<yudaoWorkbookMeta\b[^>]*>([\s\S]*?)<\/yudaoWorkbookMeta>/
    )?.[1];
    if (metaBody) {
      try {
        parsedCustomWorkbookMeta = JSON.parse(unescapeXml(metaBody));
      } catch {
        // Ignore malformed customXml payload
      }
    }
  }

  const resolveImportedSheetId = (
    zeroIdx?: number,
    sheetName?: string,
    fallbackId?: string
  ): string => {
    if (typeof zeroIdx === 'number' && zeroIdx >= 0 && zeroIdx < sheetMetaList.length) {
      return `sheet-${sheetMetaList[zeroIdx].index}`;
    }
    if (sheetName) {
      const hit = sheetMetaList.find((m) => m.name === sheetName);
      if (hit) return `sheet-${hit.index}`;
    }
    if (fallbackId) {
      const hitById = sheetMetaList.find(
        (m) => `sheet-${m.index}` === fallbackId || m.name === fallbackId
      );
      if (hitById) return `sheet-${hitById.index}`;
    }
    return `sheet-${sheetMetaList[0]?.index ?? 1}`;
  };

  // Extract `_xlnm.Print_Area` and `_xlnm.Print_Titles` per 0-based worksheet index
  const printAreaByZeroIdx = new Map<number, string>();
  const printTitlesByZeroIdx = new Map<
    number,
    { repeatHeaderRow?: number; repeatHeaderRowRange?: string; repeatHeaderCol?: string }
  >();
  const resolveZeroIdxFromRef = (rawRef: string, localSheetId?: number): number => {
    if (typeof localSheetId === 'number' && localSheetId >= 0) return localSheetId;
    const m = rawRef.replace(/^=/, '').trim().match(/^(?:'((?:[^']|'')+)'|([^'!]+))!/);
    if (m) {
      const targetName = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
      const hitIdx = sheetMetaList.findIndex((sm) => sm.name === targetName);
      if (hitIdx >= 0) return hitIdx;
    }
    return 0;
  };
  for (const dn of parsedDefinedNames) {
    const cleanRef = dn.refersTo.replace(/^=/, '').trim();
    const zeroIdx = resolveZeroIdxFromRef(cleanRef, dn.localSheetId);
    if (dn.name === '_xlnm.Print_Area') {
      const normalizedAreas = cleanRef
        .split(',')
        .map((seg) => {
          const parsed = parseQualifiedRangeRef(seg.trim());
          if (!parsed) return seg.trim();
          const startA1 = cellCoordsToA1(parsed.range.startRow, parsed.range.startColumn);
          const endA1 = cellCoordsToA1(parsed.range.endRow, parsed.range.endColumn);
          return startA1 === endA1 ? startA1 : `${startA1}:${endA1}`;
        })
        .filter(Boolean)
        .join(',');
      if (normalizedAreas) {
        printAreaByZeroIdx.set(zeroIdx, normalizedAreas);
      }
    } else if (dn.name === '_xlnm.Print_Titles') {
      const entry = printTitlesByZeroIdx.get(zeroIdx) ?? {};
      for (const part of cleanRef.split(',').map((s) => s.trim()).filter(Boolean)) {
        const afterBang = part.replace(/^(?:'(?:[^']|'')+'|[^'!]+)!/, '');
        const rowMatch = afterBang.match(/^\$?(\d+):\$?(\d+)$/);
        if (rowMatch) {
          const r1 = Number(rowMatch[1]);
          const r2 = Number(rowMatch[2]);
          entry.repeatHeaderRow = Math.max(r1, r2);
          if (Math.min(r1, r2) > 1) {
            entry.repeatHeaderRowRange = `$${Math.min(r1, r2)}:$${Math.max(r1, r2)}`;
          }
          continue;
        }
        const colMatch = afterBang.match(/^\$?([A-Za-z]+):\$?([A-Za-z]+)$/);
        if (colMatch) {
          entry.repeatHeaderCol = `$${colMatch[1].toUpperCase()}:$${colMatch[2].toUpperCase()}`;
        }
      }
      printTitlesByZeroIdx.set(zeroIdx, entry);
    }
  }

  const sheetOrder: string[] = [];
  const sheets: Record<string, Partial<IWorksheetData>> = {};
  const dvOutBySheet: Record<string, any[]> = {};
  const cfOutBySheet: Record<string, any[]> = {};
  const conditionalRulesOut: Record<string, ISheetConditionalRule[]> = {};
  const parsedCellNotes: ISheetCellNote[] = [];
  const drawingOutBySheet: Record<string, { data: Record<string, any>; order: string[] }> = {};
  let cfRuleSeq = 1;
  let dvRuleSeq = 1;
  let drawingSeq = 1;

  for (const meta of sheetMetaList) {
    const wsXml = files.get(meta.targetPath);
    if (!wsXml) continue;

    const sheetId = `sheet-${meta.index}`;
    sheetOrder.push(sheetId);

    const isChartSheetXml =
      meta.targetPath.includes('chartsheets/') || /<(?:[\w-]+:)?chartsheet\b/i.test(wsXml);
    if (isChartSheetXml) {
      let ooxmlParsedChart: Partial<ISheetFloatingChart> | null = null;
      let ooxmlWidth: number | undefined;
      let ooxmlHeight: number | undefined;
      let ooxmlPivotId: string | undefined;

      const csDrawingRelId = wsXml.match(/<(?:[\w-]+:)?drawing\b[^>]*\br:id="([^"]+)"/)?.[1];
      if (csDrawingRelId) {
        const csRelsMap = parseRelsXml(
          files.get(getRelsPathForPart(meta.targetPath)),
          meta.targetPath
        );
        const csDrawingPath = csRelsMap.get(csDrawingRelId);
        const csDrawingXml = csDrawingPath ? files.get(csDrawingPath) : undefined;
        if (csDrawingPath && csDrawingXml) {
          const csDrawingRelsMap = parseRelsXml(
            files.get(getRelsPathForPart(csDrawingPath)),
            csDrawingPath
          );
          for (const anchorMatch of csDrawingXml.matchAll(
            /<(?:xdr:)?(absoluteAnchor|twoCellAnchor|oneCellAnchor)\b[^>]*>([\s\S]*?)<\/(?:xdr:)?\1>/g
          )) {
            const anchorBody = anchorMatch[2];
            const chartRelId = anchorBody.match(/<(?:[\w-]+:)?chart\b[^>]*\br:id="([^"]+)"/)?.[1];
            if (!chartRelId) continue;
            const chartPath = csDrawingRelsMap.get(chartRelId);
            if (!chartPath) continue;
            const info = parseXlsxChartPart(files.get(chartPath) ?? '', {
              themeColors,
              warningsOut: chartParseWarnings,
            });
            if (info) {
              ooxmlParsedChart = info;
              mappedChartPaths.add(chartPath);
              const extMatch = anchorBody.match(
                /<(?:xdr:)?ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/
              );
              if (extMatch) {
                ooxmlWidth = Math.max(1, Math.round(Number(extMatch[1]) / EMU_PER_PIXEL));
                ooxmlHeight = Math.max(1, Math.round(Number(extMatch[2]) / EMU_PER_PIXEL));
              }
              const cNvDescr = anchorBody.match(/<(?:xdr:)?cNvPr\b[^>]*\bdescr="([^"]*)"/)?.[1];
              const pivMatch = cNvDescr
                ? unescapeXml(cNvDescr).match(/^yudao-pivot:(.+)$/)
                : null;
              if (pivMatch?.[1]) ooxmlPivotId = pivMatch[1];
              break;
            }
          }
        }
      }

      let embeddedCsMeta:
        | {
            sourceZeroIdx?: number;
            sourceSheetName?: string;
            chart?: ISheetFloatingChart;
          }
        | undefined;
      const inlineCsBody = wsXml.match(
        /<yudaoChartSheet\b[^>]*>([\s\S]*?)<\/yudaoChartSheet>/
      )?.[1];
      if (inlineCsBody) {
        try {
          embeddedCsMeta = JSON.parse(unescapeXml(inlineCsBody));
        } catch {
          // Ignore malformed inline extLst JSON
        }
      }
      if (!embeddedCsMeta && parsedCustomWorkbookMeta?.chartSheets) {
        embeddedCsMeta = parsedCustomWorkbookMeta.chartSheets.find(
          (e) => e.zeroSheetIdx === meta.index - 1 || e.sheetName === meta.name
        );
      }

      let inferredSourceName: string | undefined;
      const sampleRef =
        ooxmlParsedChart?.valueRange ||
        ooxmlParsedChart?.categoryRange ||
        embeddedCsMeta?.chart?.valueRange ||
        embeddedCsMeta?.chart?.categoryRange;
      if (sampleRef && sampleRef.includes('!')) {
        const parsedRef = parseQualifiedRangeRef(sampleRef);
        if (parsedRef?.sheetName) inferredSourceName = parsedRef.sheetName;
      }

      const fallbackOtherMeta = sheetMetaList.find((m) => m.index !== meta.index);
      const resolvedSourceSheetId = resolveImportedSheetId(
        embeddedCsMeta?.sourceZeroIdx,
        embeddedCsMeta?.sourceSheetName ?? inferredSourceName,
        fallbackOtherMeta ? `sheet-${fallbackOtherMeta.index}` : sheetId
      );

      const savedChart = embeddedCsMeta?.chart;
      const restoredChartId = savedChart?.id || `chart-${generateRandomId(6)}`;
      const restoredChart: ISheetFloatingChart = {
        ...(ooxmlParsedChart ?? {}),
        ...(savedChart ?? {}),
        ...(ooxmlParsedChart?.valueAxisScale === 'log' && !savedChart?.valueAxisScale
          ? {
              valueAxisScale: 'log',
              valueAxisLogBase: ooxmlParsedChart.valueAxisLogBase,
              yAxisScale: 'log',
              logBase: ooxmlParsedChart.logBase,
            }
          : {}),
        ...(ooxmlParsedChart?.multiLevelCategories && savedChart?.multiLevelCategories === undefined
          ? { multiLevelCategories: true, multiLevelCategoryAxis: true }
          : {}),
        ...(ooxmlPivotId && !savedChart?.pivotId ? { pivotId: ooxmlPivotId } : {}),
        id: restoredChartId,
        sheetId,
        sourceSheetId: resolvedSourceSheetId,
        isChartSheet: true,
        title: savedChart?.title || ooxmlParsedChart?.title || meta.name,
        chartType: savedChart?.chartType || ooxmlParsedChart?.chartType || 'column',
        categoryRange: savedChart?.categoryRange ?? ooxmlParsedChart?.categoryRange ?? '',
        valueRange: savedChart?.valueRange ?? ooxmlParsedChart?.valueRange ?? '',
        left: savedChart?.left ?? 24,
        top: savedChart?.top ?? 24,
        width: savedChart?.width ?? ooxmlWidth ?? 640,
        height: savedChart?.height ?? ooxmlHeight ?? 380,
      };

      const csTabColorHex = wsXml.match(/<tabColor\b[^>]*\brgb="([0-9A-Fa-f]{6,8})"/i)?.[1];
      const csWsData = buildChartSheetWorksheetData(sheetId, meta.name, restoredChart);
      sheets[sheetId] = {
        ...csWsData,
        ...(meta.hidden ? { hidden: 1 } : {}),
        ...(csTabColorHex ? { tabColor: `#${csTabColorHex.slice(-6)}` } : {}),
      };
      importedCharts.push(restoredChart);
      importedChartSheets[sheetId] = {
        isChartSheet: true,
        chartId: restoredChartId,
        sourceSheetId: resolvedSourceSheetId,
      };
      continue;
    }

    const cellData: Record<number, Record<number, ICellData>> = {};
    const columnData: Record<number, { w?: number; hd?: 0 | 1 }> = {};
    const rowData: Record<number, { h?: number; hd?: 0 | 1 }> = {};
    const mergeData: IRange[] = [];
    let maxRowSeen = 0;
    let maxColSeen = 0;

    const colOutlineMeta = new Map<number, { level: number; collapsed: boolean; hidden: boolean }>();
    const rowOutlineMeta = new Map<number, { level: number; collapsed: boolean; hidden: boolean }>();

    // Column widths & outline levels
    for (const colMatch of wsXml.matchAll(/<col\b([^>]*)\/?>/g)) {
      const attrs = colMatch[1];
      const min = Number(attrs.match(/\bmin="(\d+)"/)?.[1] ?? 0);
      const max = Math.min(16384, Number(attrs.match(/\bmax="(\d+)"/)?.[1] ?? min));
      const width = Number(attrs.match(/\bwidth="([0-9.]+)"/)?.[1] ?? 0);
      const oLvl = Number(attrs.match(/\boutlineLevel="(\d+)"/)?.[1] ?? 0);
      const colCollapsed = /\bcollapsed="(?:1|true)"/i.test(attrs);
      const colHidden = /\bhidden="(?:1|true)"/i.test(attrs);
      const effectiveMax = max - min > 512 ? min + 255 : max;
      if (min > 0 && (width > 0 || oLvl > 0 || colCollapsed || colHidden)) {
        for (let c = min - 1; c <= effectiveMax - 1; c++) {
          if (width > 0 || colHidden) {
            columnData[c] = {
              ...(columnData[c] ?? {}),
              ...(width > 0 ? { w: Math.round(width * 7.5) } : {}),
              ...(colHidden ? { hd: 1 } : {}),
            };
          }
          if (oLvl > 0 || colCollapsed) {
            colOutlineMeta.set(c, { level: oLvl, collapsed: colCollapsed, hidden: colHidden });
          }
          if (c > maxColSeen && effectiveMax === max) maxColSeen = c;
        }
      }
    }

    // Row heights, hidden flags & outline levels
    for (const rMatch of wsXml.matchAll(/<row\b([^>]*?)\/?>/g)) {
      const rAttrs = rMatch[1];
      const rNum = Number(rAttrs.match(/\br="(\d+)"/)?.[1] ?? 0);
      if (rNum <= 0) continue;
      const rIdx = rNum - 1;
      if (rIdx > maxRowSeen) maxRowSeen = rIdx;
      const ht = rAttrs.match(/\bht="([0-9.]+)"/)?.[1];
      const hidden = /\bhidden="(?:1|true)"/.test(rAttrs);
      const oLvl = Number(rAttrs.match(/\boutlineLevel="(\d+)"/)?.[1] ?? 0);
      const rCollapsed = /\bcollapsed="(?:1|true)"/i.test(rAttrs);
      if (ht || hidden) {
        rowData[rIdx] = {
          ...(ht ? { h: Math.round((Number(ht) / 0.75) * 10) / 10 } : {}),
          ...(hidden ? { hd: 1 } : {}),
        };
      }
      if (oLvl > 0 || rCollapsed) {
        rowOutlineMeta.set(rIdx, { level: oLvl, collapsed: rCollapsed, hidden });
      }
    }

    const reconstructOutlineGroups = (
      metaMap: Map<number, { level: number; collapsed: boolean; hidden: boolean }>,
      dimension: 'row' | 'column'
    ) => {
      if (metaMap.size === 0) return;
      let maxLvl = 0;
      let maxIdx = 0;
      for (const [idxKey, info] of metaMap.entries()) {
        if (info.level > maxLvl) maxLvl = info.level;
        if (idxKey > maxIdx) maxIdx = idxKey;
      }
      for (let lvl = 1; lvl <= maxLvl; lvl++) {
        let runStart: number | null = null;
        for (let i = 0; i <= maxIdx + 1; i++) {
          const curLvl = metaMap.get(i)?.level ?? 0;
          if (curLvl >= lvl) {
            if (runStart === null) runStart = i;
          } else if (runStart !== null) {
            const runEnd = i - 1;
            let anyCollapsedInSpan = false;
            let allHiddenInSpan = true;
            for (let k = runStart; k <= runEnd; k++) {
              const info = metaMap.get(k);
              if (info?.collapsed) anyCollapsedInSpan = true;
              if (!info?.hidden) allHiddenInSpan = false;
            }
            const summaryAfterCollapsed = Boolean(metaMap.get(runEnd + 1)?.collapsed);
            const summaryBeforeCollapsed =
              runStart > 0 ? Boolean(metaMap.get(runStart - 1)?.collapsed && allHiddenInSpan) : false;
            const collapsed =
              anyCollapsedInSpan || summaryAfterCollapsed || summaryBeforeCollapsed || allHiddenInSpan;
            importedOutlines.push({
              id: `outline_${sheetId}_${dimension}_L${lvl}_${runStart}_${runEnd}`,
              sheetId,
              dimension,
              startIndex: runStart,
              endIndex: runEnd,
              level: lvl,
              collapsed,
            });
            runStart = null;
          }
        }
      }
    };
    reconstructOutlineGroups(rowOutlineMeta, 'row');
    reconstructOutlineGroups(colOutlineMeta, 'column');

    // Cells (supports normal formulas, array formulas, and OOXML `<f t="shared" si="..."/>` shared formulas)
    const sharedMasters = new Map<string, { row: number; col: number; formula: string }>();
    for (const cMatch of wsXml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const attrs = cMatch[1];
      const inner = cMatch[2] ?? '';
      const ref = attrs.match(/\br="([A-Za-z]+\d+)"/)?.[1];
      if (!ref) continue;
      const coords = a1ToCellCoords(ref);
      if (!coords) continue;

      if (coords.row > maxRowSeen) maxRowSeen = coords.row;
      if (coords.col > maxColSeen) maxColSeen = coords.col;

      const tAttr = attrs.match(/\bt="([^"]*)"/)?.[1];
      const sAttr = attrs.match(/\bs="(\d+)"/)?.[1];
      const fTagMatch = inner.match(/<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/);
      const fAttrs = fTagMatch?.[1] ?? '';
      const fText = fTagMatch?.[2];
      const vText = inner.match(/<v[^>]*>([\s\S]*?)<\/v>/)?.[1];
      const isBlock = inner.match(/<is[\s>]([\s\S]*?)<\/is>/)?.[1];

      const cell: ICellData = {};
      if (sAttr !== undefined) {
        const mappedStyleId = xfToStyleId.get(Number(sAttr));
        if (mappedStyleId) cell.s = mappedStyleId;
      }
      if (fTagMatch) {
        const fType = fAttrs.match(/\bt="([^"]+)"/)?.[1];
        const siAttr = fAttrs.match(/\bsi="([^"]+)"/)?.[1];
        if (fType === 'shared' && siAttr !== undefined) {
          cell.si = siAttr;
          const unescapedBody = fText !== undefined ? unescapeXml(fText).trim() : '';
          if (unescapedBody !== '') {
            const rawBody = unescapedBody.startsWith('=') ? unescapedBody.slice(1) : unescapedBody;
            sharedMasters.set(siAttr, { row: coords.row, col: coords.col, formula: rawBody });
            cell.f = `=${rawBody}`;
          } else {
            const master = sharedMasters.get(siAttr);
            if (master) {
              const shifted = shiftSharedFormulaBody(
                master.formula,
                coords.row - master.row,
                coords.col - master.col
              );
              cell.f = `=${shifted}`;
            }
          }
        } else if (fText !== undefined) {
          const unesc = unescapeXml(fText);
          cell.f = unesc.startsWith('=') ? unesc : `=${unesc}`;
          if (fType === 'array') {
            const arrayRef = fAttrs.match(/\bref="([^"]+)"/)?.[1] || ref;
            (cell as Record<string, any>).arrayFormulaRef = unescapeXml(arrayRef);
            cell.custom = {
              ...((cell.custom as Record<string, unknown> | undefined) ?? {}),
              arrayFormulaRef: unescapeXml(arrayRef),
            };
          }
        }
      }

      if (tAttr === 's' && vText !== undefined) {
        cell.v = sharedStrings[Number(vText)] ?? '';
        cell.t = CellValueType.STRING;
      } else if (tAttr === 'inlineStr' && isBlock !== undefined) {
        const inlineParts = Array.from(isBlock.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)).map((m) =>
          unescapeXml(m[1])
        );
        cell.v = inlineParts.join('');
        cell.t = CellValueType.STRING;
      } else if (tAttr === 'b' && vText !== undefined) {
        cell.v = vText === '1' ? 1 : 0;
        cell.t = CellValueType.BOOLEAN;
      } else if (tAttr === 'e') {
        cell.v = vText !== undefined ? unescapeXml(vText).trim() : '#VALUE!';
        cell.custom = {
          ...((cell.custom as Record<string, unknown> | undefined) ?? {}),
          __xlsxErrorValue: true,
        };
      } else if (vText !== undefined) {
        const num = Number(vText);
        if (!Number.isNaN(num) && tAttr !== 'str') {
          cell.v = num;
          cell.t = CellValueType.NUMBER;
        } else {
          cell.v = unescapeXml(vText);
          cell.t = CellValueType.STRING;
        }
      }

      if (cell.v !== undefined || cell.f !== undefined || cell.s !== undefined) {
        if (!cellData[coords.row]) cellData[coords.row] = {};
        cellData[coords.row][coords.col] = cell;
      }
    }

    // Merges
    for (const mMatch of wsXml.matchAll(/<mergeCell\b[^>]*ref="([^"]+)"/g)) {
      const parsed = parseA1Range(mMatch[1]);
      if (parsed) {
        mergeData.push(parsed);
        if (parsed.endRow > maxRowSeen) maxRowSeen = parsed.endRow;
        if (parsed.endColumn > maxColSeen) maxColSeen = parsed.endColumn;
      }
    }

    // Freeze panes
    let freeze: IWorksheetData['freeze'] | undefined;
    const paneMatch = wsXml.match(/<pane\b([^>]*)\/?>/);
    if (paneMatch && /\bstate="frozen"/.test(paneMatch[1])) {
      const xSplit = Number(paneMatch[1].match(/\bxSplit="(\d+)"/)?.[1] ?? 0);
      const ySplit = Number(paneMatch[1].match(/\bySplit="(\d+)"/)?.[1] ?? 0);
      freeze = {
        xSplit,
        ySplit,
        startRow: ySplit,
        startColumn: xSplit,
      };
    }

    // Parse `<conditionalFormatting>` rules into `SHEET_CONDITIONAL_FORMATTING_PLUGIN`
    const parsedSheetCf: any[] = [];
    for (const cfMatch of wsXml.matchAll(
      /<conditionalFormatting\b([^>]*)>([\s\S]*?)<\/conditionalFormatting>/g
    )) {
      const cfAttrs = cfMatch[1];
      const cfInner = cfMatch[2];
      const sqref = unescapeXml(cfAttrs.match(/\bsqref="([^"]+)"/)?.[1] ?? '');
      const ranges = sqrefToRanges(sqref);

      for (const ruleMatch of cfInner.matchAll(/<cfRule\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cfRule>)/g)) {
        const rAttrs = ruleMatch[1];
        const rInner = ruleMatch[2] ?? '';
        const rType = rAttrs.match(/\btype="([^"]+)"/)?.[1] ?? 'cellIs';
        const operator = rAttrs.match(/\boperator="([^"]+)"/)?.[1];
        const dxfIdStr = rAttrs.match(/\bdxfId="(\d+)"/)?.[1];
        const priorityStr = rAttrs.match(/\bpriority="(\d+)"/)?.[1];
        const stopIfTrue = /\bstopIfTrue="(?:1|true)"/.test(rAttrs);
        const textAttr = rAttrs.match(/\btext="([^"]*)"/)?.[1];

        const style =
          dxfIdStr !== undefined && dxfStyles[Number(dxfIdStr)]
            ? dxfStyles[Number(dxfIdStr)]
            : undefined;
        const formulas = Array.from(rInner.matchAll(/<formula[^>]*>([\s\S]*?)<\/formula>/g)).map(
          (fm) => unescapeXml(fm[1])
        );

        let rulePayload: Record<string, any>;
        if (rType === 'colorScale') {
          const cfvos = Array.from(rInner.matchAll(/<cfvo\b([^>]*)\/?>/g)).map((cm) => {
            const cType = cm[1].match(/\btype="([^"]+)"/)?.[1] ?? 'min';
            const cVal = cm[1].match(/\bval="([^"]*)"/)?.[1];
            return {
              type: cType,
              ...(cVal !== undefined
                ? { value: Number.isNaN(Number(cVal)) ? unescapeXml(cVal) : Number(cVal) }
                : {}),
            };
          });
          const colors = Array.from(
            rInner.matchAll(/<color\b[^>]*rgb="([0-9a-fA-F]{6,8})"/g)
          ).map((cm) => `#${cm[1].slice(-6).toLowerCase()}`);
          const config = cfvos.map((v, i) => ({
            index: i,
            value: v,
            color: colors[i] ?? '#34d399',
          }));
          rulePayload = { type: 'colorScale', config };
        } else if (rType === 'dataBar') {
          const cfvos = Array.from(rInner.matchAll(/<cfvo\b([^>]*)\/?>/g)).map((cm) => {
            const cType = cm[1].match(/\btype="([^"]+)"/)?.[1] ?? 'min';
            const cVal = cm[1].match(/\bval="([^"]*)"/)?.[1];
            return {
              type: cType,
              ...(cVal !== undefined
                ? { value: Number.isNaN(Number(cVal)) ? unescapeXml(cVal) : Number(cVal) }
                : {}),
            };
          });
          const barRgb = rInner.match(/<color\b[^>]*rgb="([0-9a-fA-F]{6,8})"/)?.[1];
          const dbAttrs = rInner.match(/<dataBar\b([^>]*)>/)?.[1] ?? '';
          const isShowValue = !/\bshowValue="(?:0|false)"/.test(dbAttrs);
          rulePayload = {
            type: 'dataBar',
            config: {
              min: cfvos[0] ?? { type: 'min' },
              max: cfvos[1] ?? { type: 'max' },
              positiveColor: barRgb ? `#${barRgb.slice(-6).toLowerCase()}` : '#3b82f6',
              isShowValue,
            },
          };
        } else if (rType === 'iconSet') {
          const iconTagAttrs = rInner.match(/<iconSet\b([^>]*?)(?:\/>|>)/)?.[1] ?? '';
          const iconSetType = (iconTagAttrs.match(/\biconSet="([^"]+)"/)?.[1] ??
            '3TrafficLights1') as SheetConditionalIconSetType;
          const reverse = /\breverse="(?:1|true)"/.test(iconTagAttrs);
          const isShowValue = !/\bshowValue="(?:0|false)"/.test(iconTagAttrs);
          const cfvos = Array.from(rInner.matchAll(/<cfvo\b([^>]*)\/?>/g)).map((cm) => {
            const cType = cm[1].match(/\btype="([^"]+)"/)?.[1] ?? 'percent';
            const cVal = cm[1].match(/\bval="([^"]*)"/)?.[1];
            return {
              type: cType,
              ...(cVal !== undefined
                ? { value: Number.isNaN(Number(cVal)) ? unescapeXml(cVal) : Number(cVal) }
                : {}),
            };
          });
          rulePayload = {
            type: 'iconSet',
            iconSetType,
            reverse,
            isShowValue,
            cfvos,
          };
        } else if (rType === 'containsText') {
          const decodedText = textAttr !== undefined ? unescapeXml(textAttr) : '';
          rulePayload = {
            type: 'containsText',
            subType: 'text',
            operator: operator || 'containsText',
            text: decodedText,
            value: decodedText,
            ...(formulas[0] ? { formula: formulas[0] } : {}),
            ...(style ? { style } : {}),
          };
        } else if (rType === 'expression') {
          const exprFormula = formulas[0]
            ? formulas[0].startsWith('=')
              ? formulas[0]
              : `=${formulas[0]}`
            : '';
          rulePayload = {
            type: 'expression',
            subType: 'formula',
            formula: exprFormula,
            value: exprFormula,
            ...(style ? { style } : {}),
          };
        } else {
          const toNumOrStr = (s: string) =>
            s !== '' && !Number.isNaN(Number(s)) ? Number(s) : s;
          rulePayload = {
            type: 'cellIs',
            subType: 'number',
            ...(operator ? { operator } : {}),
            ...(formulas[0] !== undefined
              ? {
                  formula1: formulas[0],
                  value:
                    formulas[1] !== undefined
                      ? [toNumOrStr(formulas[0]), toNumOrStr(formulas[1])]
                      : toNumOrStr(formulas[0]),
                }
              : {}),
            ...(formulas[1] !== undefined ? { formula2: formulas[1] } : {}),
            ...(style ? { style } : {}),
          };
        }

        const cfId = `cf_${cfRuleSeq++}`;
        parsedSheetCf.push({
          cfId,
          ranges,
          sqref,
          ...(priorityStr ? { priority: Number(priorityStr) } : {}),
          ...(stopIfTrue ? { stopIfTrue: true } : {}),
          rule: rulePayload,
          ...(style ? { style } : {}),
        });

        if (!conditionalRulesOut[sheetId]) conditionalRulesOut[sheetId] = [];
        if (rType === 'dataBar') {
          conditionalRulesOut[sheetId].push({
            id: cfId,
            range: sqref,
            priority: priorityStr ? Number(priorityStr) : cfRuleSeq - 1,
            ...(stopIfTrue ? { stopIfTrue: true } : {}),
            ruleType: 'dataBar',
            dataBar: {
              color: rulePayload.config?.positiveColor ?? '#2C53F1',
              showValue: rulePayload.config?.isShowValue !== false,
              ...(rulePayload.config?.min?.type === 'num' &&
              typeof rulePayload.config.min.value === 'number'
                ? { min: rulePayload.config.min.value }
                : {}),
              ...(rulePayload.config?.max?.type === 'num' &&
              typeof rulePayload.config.max.value === 'number'
                ? { max: rulePayload.config.max.value }
                : {}),
            },
          });
        } else if (rType === 'colorScale') {
          const cfgStops: any[] = rulePayload.config ?? [];
          const hasMid = cfgStops.length >= 3;
          conditionalRulesOut[sheetId].push({
            id: cfId,
            range: sqref,
            priority: priorityStr ? Number(priorityStr) : cfRuleSeq - 1,
            ...(stopIfTrue ? { stopIfTrue: true } : {}),
            ruleType: 'colorScale',
            colorScale: {
              minColor: cfgStops[0]?.color ?? '#F87171',
              ...(hasMid ? { midColor: cfgStops[1]?.color } : {}),
              maxColor: cfgStops[cfgStops.length - 1]?.color ?? '#34D399',
              ...(cfgStops[0]?.value?.type === 'num' && typeof cfgStops[0].value.value === 'number'
                ? { min: cfgStops[0].value.value }
                : {}),
              ...(hasMid &&
              cfgStops[1]?.value?.type === 'num' &&
              typeof cfgStops[1].value.value === 'number'
                ? { mid: cfgStops[1].value.value }
                : {}),
              ...(cfgStops[cfgStops.length - 1]?.value?.type === 'num' &&
              typeof cfgStops[cfgStops.length - 1].value.value === 'number'
                ? { max: cfgStops[cfgStops.length - 1].value.value }
                : {}),
            },
          });
        } else if (rType === 'iconSet') {
          const numThresholds = (rulePayload.cfvos ?? [])
            .slice(1)
            .filter((v: any) => v?.type === 'num' && typeof v.value === 'number')
            .map((v: any) => Number(v.value));
          conditionalRulesOut[sheetId].push({
            id: cfId,
            range: sqref,
            priority: priorityStr ? Number(priorityStr) : cfRuleSeq - 1,
            ...(stopIfTrue ? { stopIfTrue: true } : {}),
            ruleType: 'iconSet',
            iconSet: {
              iconSet: rulePayload.iconSetType ?? '3TrafficLights1',
              reverse: Boolean(rulePayload.reverse),
              showValue: rulePayload.isShowValue !== false,
              ...(numThresholds.length > 0 ? { thresholds: numThresholds } : {}),
            },
          });
        } else if (rType === 'cellIs' || rType === 'containsText' || rType === 'expression') {
          conditionalRulesOut[sheetId].push({
            id: cfId,
            range: sqref,
            priority: priorityStr ? Number(priorityStr) : cfRuleSeq - 1,
            ...(stopIfTrue ? { stopIfTrue: true } : {}),
            ruleType: rType,
            ...(operator ? { operator: operator as ISheetConditionalRule['operator'] } : {}),
            ...(rulePayload.value !== undefined ? { value: rulePayload.value } : {}),
            ...(rulePayload.formula !== undefined ? { formula: rulePayload.formula } : {}),
            style: {
              ...(style?.bg?.rgb ? { bg: style.bg.rgb } : {}),
              ...(style?.cl?.rgb ? { fg: style.cl.rgb } : {}),
              ...(style?.bl === 1 ? { bold: true } : {}),
              ...(style?.it === 1 ? { italic: true } : {}),
            },
          });
        }
      }
    }
    if (parsedSheetCf.length > 0) {
      cfOutBySheet[sheetId] = parsedSheetCf;
    }

    // Parse `<dataValidations>` rules into `SHEET_DATA_VALIDATION_PLUGIN`
    const parsedSheetDv: any[] = [];
    for (const dvMatch of wsXml.matchAll(
      /<dataValidation\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dataValidation>)/g
    )) {
      const dAttrs = dvMatch[1];
      const dInner = dvMatch[2] ?? '';
      const sqref = unescapeXml(dAttrs.match(/\bsqref="([^"]+)"/)?.[1] ?? '');
      const ranges = sqrefToRanges(sqref);
      const rawType = dAttrs.match(/\btype="([^"]+)"/)?.[1] ?? 'any';
      const operator = dAttrs.match(/\boperator="([^"]+)"/)?.[1];
      const errorStyle = dAttrs.match(/\berrorStyle="([^"]+)"/)?.[1];
      const allowBlank = !/\ballowBlank="(?:0|false)"/.test(dAttrs);
      const showInputMessage = /\bshowInputMessage="(?:1|true)"/.test(dAttrs);
      const showErrorMessage = !/\bshowErrorMessage="(?:0|false)"/.test(dAttrs);
      const errorTitle = dAttrs.match(/\berrorTitle="([^"]*)"/)?.[1];
      const errorMsg = dAttrs.match(/\berror="([^"]*)"/)?.[1];
      const promptTitle = dAttrs.match(/\bpromptTitle="([^"]*)"/)?.[1];
      const promptMsg = dAttrs.match(/\bprompt="([^"]*)"/)?.[1];

      const f1Raw = dInner.match(/<formula1[^>]*>([\s\S]*?)<\/formula1>/)?.[1];
      const f2Raw = dInner.match(/<formula2[^>]*>([\s\S]*?)<\/formula2>/)?.[1];

      let formula1: string | undefined;
      if (f1Raw !== undefined) {
        const unesc = unescapeXml(f1Raw);
        if (rawType === 'list') {
          formula1 =
            unesc.startsWith('"') && unesc.endsWith('"')
              ? unesc.slice(1, -1)
              : unesc.startsWith('=')
                ? unesc
                : `=${unesc}`;
        } else if (rawType === 'custom') {
          formula1 = unesc.startsWith('=') ? unesc : `=${unesc}`;
        } else {
          formula1 = unesc;
        }
      }
      const formula2 = f2Raw !== undefined ? unescapeXml(f2Raw) : undefined;

      parsedSheetDv.push({
        uid: `dv_${dvRuleSeq++}`,
        type: rawType,
        ...(operator ? { operator } : {}),
        ranges,
        sqref,
        allowBlank,
        ...(errorStyle ? { errorStyle } : {}),
        showInputMessage,
        showErrorMessage,
        ...(errorTitle !== undefined ? { errorTitle: unescapeXml(errorTitle) } : {}),
        ...(errorMsg !== undefined ? { error: unescapeXml(errorMsg) } : {}),
        ...(promptTitle !== undefined ? { promptTitle: unescapeXml(promptTitle) } : {}),
        ...(promptMsg !== undefined ? { prompt: unescapeXml(promptMsg) } : {}),
        ...(formula1 !== undefined ? { formula1 } : {}),
        ...(formula2 !== undefined ? { formula2 } : {}),
      });
    }
    if (parsedSheetDv.length > 0) {
      dvOutBySheet[sheetId] = parsedSheetDv;
    }

    // Parse `<drawing r:id="..."/>` -> `sheetN.xml.rels` -> `drawingN.xml` -> `xl/media/*` into `SHEET_DRAWING_PLUGIN`
    const drawingRelId = wsXml.match(/<drawing\b[^>]*\br:id="([^"]+)"/)?.[1];
    if (drawingRelId) {
      const sheetRelsMap = parseRelsXml(
        files.get(getRelsPathForPart(meta.targetPath)),
        meta.targetPath
      );
      const drawingPartPath = sheetRelsMap.get(drawingRelId);
      const drawingXml = drawingPartPath ? files.get(drawingPartPath) : undefined;
      if (drawingPartPath && drawingXml) {
        const drawingRelsMap = parseRelsXml(
          files.get(getRelsPathForPart(drawingPartPath)),
          drawingPartPath
        );
        const sheetDrawingMap: Record<string, any> = {};
        const sheetDrawingOrder: string[] = [];

        const parseAnchorPoint = (block: string, tag: string) => {
          const m = block.match(
            new RegExp(`<(?:xdr:)?${tag}\\b[^>]*>([\\s\\S]*?)</(?:xdr:)?${tag}>`)
          );
          if (!m) return undefined;
          const sub = m[1];
          const col = Number(sub.match(/<(?:xdr:)?col>(\d+)<\/(?:xdr:)?col>/)?.[1] ?? 0);
          const colOff = Number(sub.match(/<(?:xdr:)?colOff>(-?\d+)<\/(?:xdr:)?colOff>/)?.[1] ?? 0);
          const row = Number(sub.match(/<(?:xdr:)?row>(\d+)<\/(?:xdr:)?row>/)?.[1] ?? 0);
          const rowOff = Number(sub.match(/<(?:xdr:)?rowOff>(-?\d+)<\/(?:xdr:)?rowOff>/)?.[1] ?? 0);
          return {
            column: col,
            columnOffset: Math.round((colOff / EMU_PER_PIXEL) * 100) / 100,
            row,
            rowOffset: Math.round((rowOff / EMU_PER_PIXEL) * 100) / 100,
          };
        };

        for (const anchorMatch of drawingXml.matchAll(
          /<(?:xdr:)?(twoCellAnchor|oneCellAnchor)\b[^>]*>([\s\S]*?)<\/(?:xdr:)?\1>/g
        )) {
          const anchorBody = anchorMatch[2];

          // Native chart graphic frame -> template `ISheetFloatingChart` (common types only)
          const chartRelId = anchorBody.match(/<(?:[\w-]+:)?chart\b[^>]*\br:id="([^"]+)"/)?.[1];
          if (chartRelId) {
            const chartPath = drawingRelsMap.get(chartRelId);
            const chartInfo = chartPath
              ? parseXlsxChartPart(files.get(chartPath) ?? '', {
                  themeColors,
                  warningsOut: chartParseWarnings,
                })
              : null;
            const fromCell = readXlsxAnchorCell(anchorBody, 'from');
            if (!chartPath || !chartInfo || !fromCell) continue;
            const geometry = { columnData, rowData };
            const origin = anchorCellToSheetPx(geometry, fromCell);
            const isTwoCell = anchorMatch[1] === 'twoCellAnchor';
            const toCell = isTwoCell ? readXlsxAnchorCell(anchorBody, 'to') : undefined;
            const extMatch = anchorBody.match(/<(?:xdr:)?ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/);
            let width = extMatch ? Math.max(1, Number(extMatch[1]) / EMU_PER_PIXEL) : 480;
            let height = extMatch ? Math.max(1, Number(extMatch[2]) / EMU_PER_PIXEL) : 288;
            if (toCell) {
              const end = anchorCellToSheetPx(geometry, toCell);
              width = Math.max(1, end.x - origin.x);
              height = Math.max(1, end.y - origin.y);
            }
            const cNvDescr = anchorBody.match(/<(?:xdr:)?cNvPr\b[^>]*\bdescr="([^"]*)"/)?.[1];
            const pivotDescrMatch = cNvDescr
              ? unescapeXml(cNvDescr).match(/^yudao-pivot:(.+)$/)
              : null;
            importedCharts.push({
              id: `chart-${generateRandomId(6)}`,
              sheetId,
              ...chartInfo,
              ...(pivotDescrMatch?.[1] ? { pivotId: pivotDescrMatch[1] } : {}),
              left: origin.x,
              top: origin.y,
              width,
              height,
              anchorType: toCell ? 'twoCell' : 'oneCell',
            });
            mappedChartPaths.add(chartPath);
            continue;
          }

          // Native Floating Shapes (`<xdr:sp>` / `<xdr:cxnSp>`, excluding `<xdr:pic>` images)
          const hasPicOrBlip = /<(?:xdr:)?pic\b|<(?:a:)?blip\b/.test(anchorBody);
          const shapeNodeMatch = !hasPicOrBlip
            ? anchorBody.match(/<(?:xdr:)?(sp|cxnSp)\b([^>]*)>([\s\S]*?)<\/(?:xdr:)?\1>/)
            : null;
          if (shapeNodeMatch) {
            const shapeKind = shapeNodeMatch[1];
            const shapeOpenAttrs = shapeNodeMatch[2] ?? '';
            const shapeInner = shapeNodeMatch[3] ?? '';
            const fromCell = readXlsxAnchorCell(anchorBody, 'from');
            if (fromCell) {
              const geometry = { columnData, rowData };
              const origin = anchorCellToSheetPx(geometry, fromCell);
              const isTwoCell = anchorMatch[1] === 'twoCellAnchor';
              const toCell = isTwoCell ? readXlsxAnchorCell(anchorBody, 'to') : undefined;
              const extMatch =
                anchorBody.match(/<(?:xdr:)?ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/) ??
                shapeInner.match(/<(?:a:)?ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/);
              let width = extMatch ? Math.max(1, Number(extMatch[1]) / EMU_PER_PIXEL) : 120;
              let height = extMatch ? Math.max(1, Number(extMatch[2]) / EMU_PER_PIXEL) : 60;
              if (toCell) {
                const end = anchorCellToSheetPx(geometry, toCell);
                width = Math.max(1, Math.round((end.x - origin.x) * 100) / 100);
                height = Math.max(1, Math.round((end.y - origin.y) * 100) / 100);
              }

              const cNvPrAttrs =
                shapeInner.match(/<(?:xdr:)?cNvPr\b([^>]*)\/?>/)?.[1] ?? '';
              const rawName = cNvPrAttrs.match(/\bname="([^"]*)"/)?.[1];
              const rawDescr = cNvPrAttrs.match(/\bdescr="([^"]*)"/)?.[1];
              const descrStr = rawDescr ? unescapeXml(rawDescr) : '';
              const prst =
                shapeInner.match(/<(?:a:)?prstGeom\b[^>]*\bprst="([^"]+)"/)?.[1] ?? 'rect';

              let shapeType: SheetFloatingShapeType = 'rect';
              let startShapeId: string | undefined;
              let endShapeId: string | undefined;
              if (shapeKind === 'cxnSp' || prst === 'line' || prst.startsWith('bentConnector') || prst.startsWith('straightConnector')) {
                shapeType =
                  descrStr.includes('yudao-shape:line') || (shapeKind === 'sp' && prst === 'line')
                    ? 'line'
                    : shapeKind === 'cxnSp' && !descrStr.includes('yudao-shape:connector')
                      ? descrStr.includes('start=') || descrStr.includes('end=')
                        ? 'connector'
                        : 'line'
                      : 'connector';
                const startM = descrStr.match(/(?:^|;)start=([^;]+)/);
                const endM = descrStr.match(/(?:^|;)end=([^;]+)/);
                if (startM?.[1]) startShapeId = startM[1];
                if (endM?.[1]) endShapeId = endM[1];
              } else if (prst === 'roundRect') {
                shapeType = 'roundRect';
              } else if (prst === 'ellipse') {
                shapeType = 'ellipse';
              } else if (prst === 'diamond') {
                shapeType = 'diamond';
              } else if (prst === 'rightArrow' || prst.toLowerCase().includes('arrow')) {
                shapeType = 'arrow';
              } else if (prst.toLowerCase().includes('callout')) {
                shapeType = 'callout';
              }

              const spPrBody =
                shapeInner.match(/<(?:xdr:|a:)?spPr\b[^>]*>([\s\S]*?)<\/(?:xdr:|a:)?spPr>/)?.[1] ??
                '';
              const xfrmAttrs = spPrBody.match(/<(?:a:)?xfrm\b([^>]*?)(?:\/>|>)/)?.[1] ?? '';
              const rotRaw = xfrmAttrs.match(/\brot="(-?\d+)"/)?.[1];
              const rotation =
                rotRaw !== undefined ? Math.round((Number(rotRaw) / 60000) * 100) / 100 : undefined;

              const lnBody =
                spPrBody.match(/<(?:a:)?ln\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:a:)?ln>)/) ?? null;
              const lnAttrs = lnBody?.[1] ?? '';
              const lnInner = lnBody?.[2] ?? '';
              const spPrWithoutLn = spPrBody.replace(
                /<(?:a:)?ln\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/(?:a:)?ln>)/g,
                ''
              );

              const fillRgb = spPrWithoutLn.match(/<(?:a:)?srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/)?.[1];
              const strokeRgb = lnInner.match(/<(?:a:)?srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/)?.[1];
              const lnWidthEmu = lnAttrs.match(/\bw="(\d+)"/)?.[1];
              const strokeWidth = lnWidthEmu
                ? Math.round((Number(lnWidthEmu) / 9525) * 100) / 100
                : undefined;
              const tailType = lnInner.match(/<(?:a:)?tailEnd\b[^>]*\btype="([^"]+)"/)?.[1];
              const arrowEnd = tailType && tailType !== 'none' ? true : undefined;

              const txBody =
                shapeInner.match(/<(?:xdr:)?txBody\b[^>]*>([\s\S]*?)<\/(?:xdr:)?txBody>/)?.[1] ?? '';
              const textRuns = Array.from(
                txBody.matchAll(/<(?:a:)?t\b[^>]*>([\s\S]*?)<\/(?:a:)?t>/g)
              ).map((m) => unescapeXml(m[1]));
              const text = textRuns.length > 0 ? textRuns.join('') : undefined;
              const rPrAttrs = txBody.match(/<(?:a:)?rPr\b([^>]*?)(?:\/>|>)/)?.[1] ?? '';
              const szRaw = rPrAttrs.match(/\bsz="(\d+)"/)?.[1];
              const fontSize = szRaw ? Math.round(Number(szRaw) / 100) : undefined;
              const rPrBody =
                txBody.match(/<(?:a:)?rPr\b[^>]*>([\s\S]*?)<\/(?:a:)?rPr>/)?.[1] ?? '';
              const textRgb = rPrBody.match(/<(?:a:)?srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/)?.[1];

              const textLinkRaw = shapeOpenAttrs.match(/\btextlink="([^"]*)"/)?.[1];
              const formula =
                textLinkRaw && textLinkRaw.trim() !== ''
                  ? `=${unescapeXml(textLinkRaw).replace(/^=/, '')}`
                  : undefined;

              importedShapes.push({
                id: rawName ? unescapeXml(rawName) : `shape-${generateRandomId(6)}`,
                sheetId,
                shapeType,
                left: Math.round(origin.x * 100) / 100,
                top: Math.round(origin.y * 100) / 100,
                width,
                height,
                ...(fillRgb ? { fillColor: `#${fillRgb.toUpperCase()}` } : {}),
                ...(strokeRgb ? { strokeColor: `#${strokeRgb.toUpperCase()}` } : {}),
                ...(strokeWidth !== undefined ? { strokeWidth } : {}),
                ...(text !== undefined ? { text } : {}),
                ...(textRgb ? { textColor: `#${textRgb.toUpperCase()}` } : {}),
                ...(fontSize !== undefined ? { fontSize } : {}),
                ...(formula ? { formula } : {}),
                ...(rotation !== undefined && rotation !== 0 ? { rotation } : {}),
                ...(startShapeId ? { startShapeId } : {}),
                ...(endShapeId ? { endShapeId } : {}),
                ...(arrowEnd ? { arrowEnd: true } : {}),
              });
              continue;
            }
          }

          const embedId = anchorBody.match(/<(?:a:)?blip\b[^>]*\br:embed="([^"]+)"/)?.[1];
          if (!embedId) continue;
          const mediaPath = drawingRelsMap.get(embedId);
          const mediaBytes = mediaPath ? binaryFiles.get(mediaPath) : undefined;
          if (!mediaPath || !mediaBytes) continue;

          const ext = mediaPath.split('.').pop()?.toLowerCase() ?? 'png';
          const mime =
            ext === 'jpg' || ext === 'jpeg'
              ? 'image/jpeg'
              : ext === 'gif'
                ? 'image/gif'
                : ext === 'webp'
                  ? 'image/webp'
                  : ext === 'bmp'
                    ? 'image/bmp'
                    : 'image/png';
          const dataUri = `data:${mime};base64,${bytesToBase64(mediaBytes)}`;

          const fromPt = parseAnchorPoint(anchorBody, 'from') ?? {
            column: 0,
            columnOffset: 0,
            row: 0,
            rowOffset: 0,
          };
          const toPt = parseAnchorPoint(anchorBody, 'to');
          const extMatch = anchorBody.match(/<(?:xdr:|a:)?ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/);
          const widthPx = extMatch
            ? Math.round((Number(extMatch[1]) / EMU_PER_PIXEL) * 100) / 100
            : undefined;
          const heightPx = extMatch
            ? Math.round((Number(extMatch[2]) / EMU_PER_PIXEL) * 100) / 100
            : undefined;

          const cNvName = anchorBody.match(/<(?:xdr:)?cNvPr\b[^>]*\bname="([^"]+)"/)?.[1];
          const drawingId = cNvName ? unescapeXml(cNvName) : `img_${drawingSeq}`;
          const safeKey = sheetDrawingMap[drawingId] ? `${drawingId}_${drawingSeq}` : drawingId;
          drawingSeq++;

          sheetDrawingMap[safeKey] = {
            unitId: wbId,
            subUnitId: sheetId,
            drawingId: safeKey,
            drawingType: 0,
            imageSourceType: 'BASE64',
            source: dataUri,
            sheetTransform: {
              from: fromPt,
              ...(toPt ? { to: toPt } : {}),
            },
            ...(widthPx !== undefined && heightPx !== undefined
              ? { transform: { width: widthPx, height: heightPx } }
              : {}),
          };
          sheetDrawingOrder.push(safeKey);
        }

        if (sheetDrawingOrder.length > 0) {
          drawingOutBySheet[sheetId] = {
            data: sheetDrawingMap,
            order: sheetDrawingOrder,
          };
        }
      }
    }

    // Parse `xl/commentsN.xml` static cell notes (via worksheet `.rels` or `xl/comments${index}.xml`)
    const sheetRelsXmlRaw = files.get(getRelsPathForPart(meta.targetPath));
    let commentsXmlPath: string | undefined;
    if (sheetRelsXmlRaw) {
      for (const rm of sheetRelsXmlRaw.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
        const rAttrs = rm[1];
        const rType = rAttrs.match(/\bType="([^"]+)"/)?.[1] ?? '';
        const rTarget = rAttrs.match(/\bTarget="([^"]+)"/)?.[1];
        if (rTarget && rType.endsWith('/comments')) {
          commentsXmlPath = resolveZipRelativePath(meta.targetPath, rTarget);
          break;
        }
      }
    }
    if (!commentsXmlPath && files.has(`xl/comments${meta.index}.xml`)) {
      commentsXmlPath = `xl/comments${meta.index}.xml`;
    }
    const commentsXml = commentsXmlPath ? files.get(commentsXmlPath) : undefined;
    if (commentsXml) {
      for (const cm of commentsXml.matchAll(/<comment\b([^>]*)>([\s\S]*?)<\/comment>/g)) {
        const cRef = cm[1].match(/\bref="([A-Za-z]+\d+)"/)?.[1];
        if (!cRef) continue;
        const coords = a1ToCellCoords(cRef);
        if (!coords) continue;
        const noteParts = Array.from(cm[2].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)).map((tm) =>
          unescapeXml(tm[1])
        );
        const noteText = noteParts.join('');
        if (!noteText) continue;
        if (!cellData[coords.row]) cellData[coords.row] = {};
        const existingCell = cellData[coords.row][coords.col] ?? {};
        cellData[coords.row][coords.col] = {
          ...existingCell,
          custom: {
            ...((existingCell.custom as Record<string, unknown> | undefined) ?? {}),
            yudaoNote: noteText,
          },
        };
        parsedCellNotes.push({
          sheetId,
          row: coords.row,
          col: coords.col,
          cellRef: cRef.toUpperCase(),
          text: noteText,
        });
      }
    }

    const zeroIdx = meta.index - 1;
    const pCfg: Partial<ISheetPrintConfig> = {};

    // `<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>`
    const sheetPrBlock = wsXml.match(/<sheetPr\b[^>]*>([\s\S]*?)<\/sheetPr>/i)?.[1];
    const fitToPageFlag = sheetPrBlock
      ? /<pageSetUpPr\b[^>]*\bfitToPage="(?:1|true)"/i.test(sheetPrBlock)
      : false;
    const fitToPageExplicitOff = sheetPrBlock
      ? /<pageSetUpPr\b[^>]*\bfitToPage="(?:0|false)"/i.test(sheetPrBlock)
      : false;

    // `<printOptions .../>`
    const printOptsAttrs = wsXml.match(/<printOptions\b([^>]*)\/?>/i)?.[1];
    if (printOptsAttrs) {
      const hCent = printOptsAttrs.match(/\bhorizontalCentered="([^"]+)"/i)?.[1];
      if (hCent !== undefined) pCfg.horizontalCentered = hCent === '1' || hCent === 'true';
      const vCent = printOptsAttrs.match(/\bverticalCentered="([^"]+)"/i)?.[1];
      if (vCent !== undefined) pCfg.verticalCentered = vCent === '1' || vCent === 'true';
      const gridSet = printOptsAttrs.match(/\bgridLinesSet="([^"]+)"/i)?.[1];
      const gridLines = printOptsAttrs.match(/\bgridLines="([^"]+)"/i)?.[1];
      if (gridLines !== undefined && gridSet !== '0' && gridSet !== 'false') {
        pCfg.showGridlines = gridLines === '1' || gridLines === 'true';
      }
      const headingsAttr = printOptsAttrs.match(/\bheadings="([^"]+)"/i)?.[1];
      if (headingsAttr !== undefined) {
        const hv = headingsAttr === '1' || headingsAttr === 'true';
        pCfg.headings = hv;
        pCfg.showRowColHeaders = hv;
      }
    }

    // `<pageMargins .../>`
    const pageMarginsAttrs = wsXml.match(/<pageMargins\b([^>]*)\/?>/i)?.[1];
    if (pageMarginsAttrs) {
      const readMargin = (attrName: string): number | undefined => {
        const raw = pageMarginsAttrs.match(new RegExp(`\\b${attrName}="([0-9.+-eE]+)"`, 'i'))?.[1];
        if (raw === undefined) return undefined;
        const n = Number(raw);
        return Number.isFinite(n) ? cleanFloat12(n) : undefined;
      };
      const leftIn = readMargin('left');
      const rightIn = readMargin('right');
      const topIn = readMargin('top');
      const bottomIn = readMargin('bottom');
      const headerIn = readMargin('header');
      const footerIn = readMargin('footer');
      if (
        leftIn !== undefined ||
        rightIn !== undefined ||
        topIn !== undefined ||
        bottomIn !== undefined ||
        headerIn !== undefined ||
        footerIn !== undefined
      ) {
        pCfg.pageMargins = {
          ...(leftIn !== undefined ? { left: leftIn } : {}),
          ...(rightIn !== undefined ? { right: rightIn } : {}),
          ...(topIn !== undefined ? { top: topIn } : {}),
          ...(bottomIn !== undefined ? { bottom: bottomIn } : {}),
          ...(headerIn !== undefined ? { header: headerIn } : {}),
          ...(footerIn !== undefined ? { footer: footerIn } : {}),
          unit: 'in',
        };
        pCfg.margins = {
          ...(leftIn !== undefined ? { left: cleanFloat12(leftIn * 25.4) } : {}),
          ...(rightIn !== undefined ? { right: cleanFloat12(rightIn * 25.4) } : {}),
          ...(topIn !== undefined ? { top: cleanFloat12(topIn * 25.4) } : {}),
          ...(bottomIn !== undefined ? { bottom: cleanFloat12(bottomIn * 25.4) } : {}),
          ...(headerIn !== undefined ? { header: cleanFloat12(headerIn * 25.4) } : {}),
          ...(footerIn !== undefined ? { footer: cleanFloat12(footerIn * 25.4) } : {}),
          unit: 'mm',
        };
      }
    }

    // `<pageSetup .../>`
    const pageSetupAttrs = wsXml.match(/<pageSetup\b([^>]*)\/?>/i)?.[1];
    if (pageSetupAttrs) {
      const psCodeStr = pageSetupAttrs.match(/\bpaperSize="(\d+)"/i)?.[1];
      if (psCodeStr !== undefined) {
        const mappedSize = OOXML_CODE_TO_PAPER_SIZE[Number(psCodeStr)];
        if (mappedSize) pCfg.paperSize = mappedSize;
      }
      const orientRaw = pageSetupAttrs.match(/\borientation="(portrait|landscape)"/i)?.[1];
      if (orientRaw === 'portrait' || orientRaw === 'landscape') {
        pCfg.orientation = orientRaw;
        pCfg.paperOrientation = orientRaw;
      }
      const scaleRaw = pageSetupAttrs.match(/\bscale="(\d+)"/i)?.[1];
      const fwRaw = pageSetupAttrs.match(/\bfitToWidth="(\d+)"/i)?.[1];
      const fhRaw = pageSetupAttrs.match(/\bfitToHeight="(\d+)"/i)?.[1];
      const effectiveFit =
        fitToPageFlag ||
        (!fitToPageExplicitOff && scaleRaw === undefined && (fwRaw !== undefined || fhRaw !== undefined));
      if (effectiveFit) {
        const fw = fwRaw !== undefined ? Number(fwRaw) : 1;
        const fh = fhRaw !== undefined ? Number(fhRaw) : 1;
        pCfg.fitToWidth = fw;
        pCfg.fitToHeight = fh;
        if (fw >= 1 && fh === 0) {
          pCfg.scaleMode = 'fitWidth';
        } else if (fw === 0 && fh >= 1) {
          pCfg.scaleMode = 'fitHeight';
        } else {
          pCfg.scaleMode = 'fitPage';
        }
      } else if (scaleRaw !== undefined) {
        pCfg.scaleMode = 'actual';
        pCfg.scale = Number(scaleRaw);
      }
    }

    const headerFooterBlock = wsXml.match(/<headerFooter\b[^>]*>([\s\S]*?)<\/headerFooter>/i)?.[1];
    if (headerFooterBlock) {
      const oddHeaderRaw = headerFooterBlock.match(/<oddHeader\b[^>]*>([\s\S]*?)<\/oddHeader>/i)?.[1];
      const oddFooterRaw = headerFooterBlock.match(/<oddFooter\b[^>]*>([\s\S]*?)<\/oddFooter>/i)?.[1];
      if (oddHeaderRaw !== undefined) {
        const hs = parseOoxmlHeaderFooterSlots(unescapeXml(oddHeaderRaw));
        if (hs.left) pCfg.headerLeft = hs.left;
        if (hs.center) {
          pCfg.headerCenter = hs.center;
          pCfg.headerTitle = hs.center;
        }
        if (hs.right) pCfg.headerRight = hs.right;
      }
      if (oddFooterRaw !== undefined) {
        const fs = parseOoxmlHeaderFooterSlots(unescapeXml(oddFooterRaw));
        if (fs.left) pCfg.footerLeft = fs.left;
        if (fs.center) pCfg.footerCenter = fs.center;
        if (fs.right) pCfg.footerRight = fs.right;
        if (fs.left || fs.center || fs.right) {
          pCfg.showPageFooter = true;
        }
      }
    }

    // `<rowBreaks>` & `<colBreaks>`
    const rowBreaksBlock = wsXml.match(/<rowBreaks\b[^>]*>([\s\S]*?)<\/rowBreaks>/i)?.[1];
    if (rowBreaksBlock) {
      const rb = Array.from(rowBreaksBlock.matchAll(/<brk\b[^>]*\bid="(\d+)"/gi))
        .map((m) => Number(m[1]))
        .filter((n) => Number.isFinite(n) && n >= 1);
      if (rb.length > 0) pCfg.rowBreaks = rb;
    }
    const colBreaksBlock = wsXml.match(/<colBreaks\b[^>]*>([\s\S]*?)<\/colBreaks>/i)?.[1];
    if (colBreaksBlock) {
      const cb = Array.from(colBreaksBlock.matchAll(/<brk\b[^>]*\bid="(\d+)"/gi))
        .map((m) => Number(m[1]))
        .filter((n) => Number.isFinite(n) && n >= 1);
      if (cb.length > 0) pCfg.colBreaks = cb;
    }

    const sheetPrintArea = printAreaByZeroIdx.get(zeroIdx);
    if (sheetPrintArea) {
      pCfg.printArea = sheetPrintArea;
    }
    const sheetPrintTitles = printTitlesByZeroIdx.get(zeroIdx);
    if (sheetPrintTitles) {
      if (sheetPrintTitles.repeatHeaderRow !== undefined) {
        pCfg.repeatHeaderRow = sheetPrintTitles.repeatHeaderRow;
      }
      if (sheetPrintTitles.repeatHeaderRowRange !== undefined) {
        pCfg.repeatHeaderRowRange = sheetPrintTitles.repeatHeaderRowRange;
      }
      if (sheetPrintTitles.repeatHeaderCol !== undefined) {
        pCfg.repeatHeaderCol = sheetPrintTitles.repeatHeaderCol;
      }
    }

    // Strip `<customSheetViews>...</customSheetViews>` before matching worksheet-level `<autoFilter>`
    const wsXmlWithoutCustomViews = wsXml.replace(
      /<customSheetViews\b[^>]*>[\s\S]*?<\/customSheetViews>/gi,
      ''
    );

    // Parse `<autoFilter ref="..."/>` if present at worksheet root
    const afRefAttr = wsXmlWithoutCustomViews.match(/<autoFilter\b[^>]*\bref="([^"]+)"/i)?.[1];
    const parsedAutoFilterRange = afRefAttr ? parseA1Range(unescapeXml(afRefAttr)) : null;

    // Parse OOXML `<customSheetViews><customSheetView guid="...">...</customSheetView></customSheetViews>`
    const customViewsBody = wsXml.match(
      /<customSheetViews\b[^>]*>([\s\S]*?)<\/customSheetViews>/i
    )?.[1];
    if (customViewsBody) {
      let viewOrd = 1;
      for (const cvMatch of customViewsBody.matchAll(
        /<customSheetView\b([^>]*)>([\s\S]*?)<\/customSheetView>/gi
      )) {
        const cvAttrs = cvMatch[1] ?? '';
        const cvInner = cvMatch[2] ?? '';
        const guidAttr = cvAttrs.match(/\bguid="([^"]+)"/i)?.[1];
        const attrName = cvAttrs.match(/\bname="([^"]+)"/i)?.[1];
        const attrActive = cvAttrs.match(/\bactive="([^"]+)"/i)?.[1];

        const metaTag = cvInner.match(/<filterViewMeta\b([^>]*)\/?>/i)?.[1] ?? '';
        const readMetaAttr = (attr: string): string | undefined => {
          const m = metaTag.match(new RegExp(`\\b${attr}="([^"]*)"`, 'i'));
          return m ? unescapeXml(m[1]) : undefined;
        };

        const afOpenMatch = cvInner.match(
          /<autoFilter\b([^>]*?)(?:\/>|>([\s\S]*?)<\/autoFilter>)/i
        );
        const afAttrs = afOpenMatch?.[1] ?? '';
        const afInner = afOpenMatch?.[2] ?? '';
        const rawAfRef = afAttrs.match(/\bref="([^"]+)"/i)?.[1];
        const rangeStr = rawAfRef ? unescapeXml(rawAfRef).trim() : 'A1:A1';
        const parsedRange = parseA1Range(rangeStr) ?? {
          startRow: 0,
          endRow: 0,
          startColumn: 0,
          endColumn: 0,
        };

        let criteriaByCol: Record<number, ISheetFilterCriterion | Array<string | number>> = {};
        const metaCriteriaJson = readMetaAttr('criteria');
        let hydratedCriteriaFromMeta = false;
        if (metaCriteriaJson) {
          try {
            const parsedCrit = JSON.parse(metaCriteriaJson);
            if (parsedCrit && typeof parsedCrit === 'object') {
              for (const [k, v] of Object.entries(parsedCrit)) {
                const colNum = Number(k);
                if (Number.isFinite(colNum) && v) {
                  criteriaByCol[colNum] = v as ISheetFilterCriterion | Array<string | number>;
                }
              }
              hydratedCriteriaFromMeta = true;
            }
          } catch {
            // Fallback to OOXML `<filterColumn>` tags
          }
        }

        if (!hydratedCriteriaFromMeta && afInner) {
          for (const fcMatch of afInner.matchAll(
            /<filterColumn\b([^>]*)>([\s\S]*?)<\/filterColumn>/gi
          )) {
            const colIdStr = fcMatch[1]?.match(/\bcolId="(\d+)"/i)?.[1];
            if (!colIdStr) continue;
            const absCol = parsedRange.startColumn + Number.parseInt(colIdStr, 10);
            const fcBody = fcMatch[2] ?? '';

            const filterVals: Array<string | number> = [];
            for (const fValMatch of fcBody.matchAll(/<filter\b[^>]*\bval="([^"]*)"/gi)) {
              const rawV = unescapeXml(fValMatch[1]);
              const numV = Number(rawV);
              filterVals.push(rawV !== '' && Number.isFinite(numV) ? numV : rawV);
            }
            if (filterVals.length > 0) {
              criteriaByCol[absCol] = { values: filterVals };
              continue;
            }

            const cfTag = fcBody.match(/<customFilter\b([^>]*)\/?>/i)?.[1];
            if (cfTag) {
              const rawOp = cfTag.match(/\boperator="([^"]+)"/i)?.[1] ?? 'equal';
              const rawValStr = unescapeXml(cfTag.match(/\bval="([^"]*)"/i)?.[1] ?? '');
              if (
                (rawOp === 'equal' || rawOp === 'notEqual') &&
                rawValStr.startsWith('*') &&
                rawValStr.endsWith('*') &&
                rawValStr.length >= 2
              ) {
                criteriaByCol[absCol] = {
                  operator: rawOp === 'notEqual' ? 'notContains' : 'contains',
                  value: rawValStr.slice(1, -1),
                };
              } else {
                const asNum = Number(rawValStr);
                const val =
                  rawValStr !== '' && Number.isFinite(asNum) ? asNum : rawValStr;
                const mappedOp: ISheetFilterCriterion['operator'] =
                  rawOp === 'greaterThan' ||
                  rawOp === 'greaterThanOrEqual' ||
                  rawOp === 'lessThan' ||
                  rawOp === 'lessThanOrEqual' ||
                  rawOp === 'notEqual' ||
                  rawOp === 'equal'
                    ? rawOp
                    : 'equal';
                criteriaByCol[absCol] = {
                  operator: mappedOp,
                  threshold: val,
                  value: val,
                };
              }
            }
          }
        }

        let sortSpec: ISheetFilterView['sortSpec'];
        const metaSortJson = readMetaAttr('sort');
        if (metaSortJson) {
          try {
            const parsedSort = JSON.parse(metaSortJson);
            if (parsedSort && typeof parsedSort.colIndex === 'number') {
              sortSpec = parsedSort;
            }
          } catch {
            // Fallback to OOXML `<sortState>`
          }
        }
        if (!sortSpec && afInner) {
          const scTag = afInner.match(/<sortCondition\b([^>]*)\/?>/i)?.[1];
          if (scTag) {
            const scRef = scTag.match(/\bref="([^"]+)"/i)?.[1];
            const parsedSc = scRef ? parseA1Range(unescapeXml(scRef)) : null;
            if (parsedSc) {
              const isDesc = /\bdescending="(?:1|true)"/i.test(scTag);
              sortSpec = {
                colIndex: parsedSc.startColumn,
                order: isDesc ? 'desc' : 'asc',
                ascending: !isDesc,
              };
            }
          }
        }

        const viewId =
          readMetaAttr('id') ||
          (guidAttr ? unescapeXml(guidAttr) : `fv_${sheetId}_${viewOrd}`);
        const viewName =
          readMetaAttr('name') ||
          (attrName ? unescapeXml(attrName) : `Filter View ${viewOrd}`);
        const createdBy = readMetaAttr('createdBy');
        const activeFlag =
          readMetaAttr('active') === '1' ||
          readMetaAttr('active') === 'true' ||
          attrActive === '1' ||
          attrActive === 'true';

        const restoredView: ISheetFilterView = {
          id: viewId,
          name: viewName,
          sheetId,
          range: rangeStr,
          criteriaByCol,
          ...(sortSpec ? { sortSpec } : {}),
          ...(createdBy ? { createdBy } : {}),
          isActive: activeFlag,
        };
        importedFilterViews.push(restoredView);
        if (activeFlag) {
          importedActiveFilterViewBySheet[sheetId] = viewId;
        }
        viewOrd++;
      }
    }

    // Parse Excel 2010+ `<x14:sparklineGroups>` into `YUDAO_SHEETS_SPARKLINES` & cell `yudaoMeta.sparkline`
    const sparkGroupsBody = wsXml.match(
      /<(?:x14:)?sparklineGroups\b[^>]*>([\s\S]*?)<\/(?:x14:)?sparklineGroups>/i
    )?.[1];
    if (sparkGroupsBody) {
      const sheetSparkList: ISheetSparklineConfig[] = [];
      for (const grpMatch of sparkGroupsBody.matchAll(
        /<(?:x14:)?sparklineGroup\b([^>]*)>([\s\S]*?)<\/(?:x14:)?sparklineGroup>/gi
      )) {
        const gAttrs = grpMatch[1] ?? '';
        const gInner = grpMatch[2] ?? '';
        const rawType = gAttrs.match(/\btype="([^"]+)"/i)?.[1]?.toLowerCase() ?? 'line';
        const spType: ISheetSparklineConfig['type'] =
          rawType === 'column' ? 'column' : rawType === 'stacked' ? 'winloss' : 'line';
        const displayXAxis = /\bdisplayXAxis="(?:1|true)"/i.test(gAttrs);
        const markers = /\bmarkers="(?:1|true)"/i.test(gAttrs);
        const showHighPoint = /\bhigh="(?:1|true)"/i.test(gAttrs);
        const showLowPoint = /\blow="(?:1|true)"/i.test(gAttrs);
        const showFirstPoint = /\bfirst="(?:1|true)"/i.test(gAttrs);
        const showLastPoint = /\blast="(?:1|true)"/i.test(gAttrs);

        const readSparkColor = (tagName: string): string | undefined => {
          const rgb = gInner.match(
            new RegExp(`<(?:x14:)?${tagName}\\b[^>]*\\brgb="([0-9A-Fa-f]{6,8})"`, 'i')
          )?.[1];
          return rgb ? `#${rgb.slice(-6).toUpperCase()}` : undefined;
        };
        const colorSeries = readSparkColor('colorSeries');
        const colorNegative = readSparkColor('colorNegative');
        const colorMarkers = readSparkColor('colorMarkers');

        for (const spMatch of gInner.matchAll(
          /<(?:x14:)?sparkline\b[^>]*>([\s\S]*?)<\/(?:x14:)?sparkline>/gi
        )) {
          const spInner = spMatch[1];
          const fRaw = spInner.match(/<(?:xm:)?f\b[^>]*>([\s\S]*?)<\/(?:xm:)?f>/i)?.[1];
          const sqRaw = spInner.match(/<(?:xm:)?sqref\b[^>]*>([\s\S]*?)<\/(?:xm:)?sqref>/i)?.[1];
          if (!fRaw || !sqRaw) continue;
          const dataRange = unescapeXml(fRaw).trim();
          const sqref = unescapeXml(sqRaw).trim();
          const cfg: ISheetSparklineConfig & { location?: string } = {
            type: spType,
            dataRange,
            location: sqref,
            locationRef: sqref,
            sqref,
            sheetId,
            ...(colorSeries ? { color: colorSeries, colorSeries } : {}),
            ...(colorNegative ? { negativeColor: colorNegative, colorNegative } : {}),
            ...(colorMarkers ? { markerColor: colorMarkers, colorMarkers } : {}),
            ...(displayXAxis ? { displayXAxis: true } : {}),
            ...(markers ? { markers: true } : {}),
            ...(showHighPoint ? { showHighPoint: true } : {}),
            ...(showLowPoint ? { showLowPoint: true } : {}),
            ...(showFirstPoint ? { showFirstPoint: true } : {}),
            ...(showLastPoint ? { showLastPoint: true } : {}),
          };
          sheetSparkList.push(cfg);

          // Also attach `yudaoMeta.sparkline` onto target cell(s) for canvas & print rendering
          for (const token of sqref.split(/\s+/).filter(Boolean)) {
            const parsedLoc = parseA1Range(token);
            if (!parsedLoc) continue;
            for (let r = parsedLoc.startRow; r <= parsedLoc.endRow; r++) {
              for (let c = parsedLoc.startColumn; c <= parsedLoc.endColumn; c++) {
                cellData[r] = cellData[r] ?? {};
                const curCell = cellData[r][c] ?? {};
                const curCustom = (curCell.custom as Record<string, any> | undefined) ?? {};
                const curMeta = (curCustom.yudaoMeta as Record<string, any> | undefined) ?? {};
                cellData[r][c] = {
                  ...curCell,
                  custom: {
                    ...curCustom,
                    yudaoMeta: {
                      ...curMeta,
                      sparkline: cfg,
                    },
                  },
                };
              }
            }
          }
        }
      }
      if (sheetSparkList.length > 0) {
        sparklinesOutBySheet[sheetId] = sheetSparkList;
      }
    }

    const parsedSheetPrintConfig: Partial<ISheetPrintConfig> | undefined =
      Object.keys(pCfg).length > 0 ? pCfg : undefined;

    const tabColorHex = wsXml.match(/<tabColor\b[^>]*\brgb="([0-9A-Fa-f]{6,8})"/i)?.[1];
    sheets[sheetId] = {
      id: sheetId,
      name: meta.name,
      cellData,
      columnData,
      rowData,
      mergeData,
      ...(freeze ? { freeze } : {}),
      ...(meta.hidden ? { hidden: 1 } : {}),
      ...(tabColorHex ? { tabColor: `#${tabColorHex.slice(-6)}` } : {}),
      ...(parsedSheetPrintConfig || parsedAutoFilterRange
        ? {
            custom: {
              ...(parsedSheetPrintConfig ? { printConfig: parsedSheetPrintConfig } : {}),
              ...(parsedAutoFilterRange ? { autoFilter: parsedAutoFilterRange } : {}),
            },
          }
        : {}),
      rowCount: Math.max(50, maxRowSeen + 21),
      columnCount: Math.max(26, maxColSeen + 6),
    };
  }

  for (const cpw of chartParseWarnings) {
    const existing = warnings.find((w) => w.code === cpw.code);
    if (existing) {
      existing.count = (existing.count ?? 1) + (cpw.count ?? 1);
    } else {
      warnings.push({
        code: cpw.code,
        count: cpw.count ?? 1,
        message: cpw.message,
      });
    }
  }

  const lostChartCount = chartPartPaths.filter((p) => !mappedChartPaths.has(p)).length;
  if (lostChartCount > 0) {
    warnings.unshift({
      code: 'UNSUPPORTED_CHART',
      count: lostChartCount,
      message: `检测到 ${lostChartCount} 个原生 Excel 图表，浏览器导入暂不还原图表对象`,
    });
  }

  // Parse OOXML PivotTables (`xl/pivotTables/pivotTable*.xml` + `xl/pivotCache/pivotCacheDefinition*.xml`)
  const sheetPathToSheetId = new Map<string, string>(
    sheetMetaList.map((m) => [m.targetPath, `sheet-${m.index}`])
  );
  const parsedPivotResult = parseXlsxPivotParts(files, sheetPathToSheetId, sheets);
  const importedPivots = parsedPivotResult.pivots;
  const importedPivotSources: Record<string, ISheetPivotProvenance> = {};
  for (const pv of importedPivots) {
    if (pv.targetSheetId && pv.sourceSheetId) {
      importedPivotSources[pv.targetSheetId] = {
        sourceSheetId: pv.sourceSheetId,
        config: pv,
      };
    }
  }
  if (parsedPivotResult.unparsedCount > 0) {
    warnings.push({
      code: 'UNSUPPORTED_PIVOT',
      count: parsedPivotResult.unparsedCount,
      message: `检测到 ${parsedPivotResult.unparsedCount} 个原生数据透视表部件，浏览器导入仅保留静态结果值`,
    });
  }

  const importedSlicers: ISheetSlicerConfig[] = (parsedCustomWorkbookMeta?.slicers ?? []).map(
    (rawSl) => {
      const {
        __sheetIdx,
        __sheetName,
        __linkedPivotSheetIdx,
        __linkedPivotSheetName,
        ...cleanSl
      } = rawSl;
      const mappedSheetId = resolveImportedSheetId(__sheetIdx, __sheetName, cleanSl.sheetId);
      const mappedPivSheetId =
        cleanSl.linkedPivotSheetId ||
        __linkedPivotSheetIdx !== undefined ||
        __linkedPivotSheetName
          ? resolveImportedSheetId(
              __linkedPivotSheetIdx,
              __linkedPivotSheetName,
              cleanSl.linkedPivotSheetId
            )
          : undefined;
      return {
        ...(cleanSl as ISheetSlicerConfig),
        sheetId: mappedSheetId,
        ...(mappedPivSheetId ? { linkedPivotSheetId: mappedPivSheetId } : {}),
      };
    }
  );

  const importedTimelines: ISheetTimelineConfig[] = (
    parsedCustomWorkbookMeta?.timelines ?? []
  ).map((rawTl) => {
    const {
      __sheetIdx,
      __sheetName,
      __linkedPivotSheetIdx,
      __linkedPivotSheetName,
      ...cleanTl
    } = rawTl;
    const mappedSheetId = resolveImportedSheetId(__sheetIdx, __sheetName, cleanTl.sheetId);
    const mappedPivSheetId =
      cleanTl.linkedPivotSheetId ||
      __linkedPivotSheetIdx !== undefined ||
      __linkedPivotSheetName
        ? resolveImportedSheetId(
            __linkedPivotSheetIdx,
            __linkedPivotSheetName,
            cleanTl.linkedPivotSheetId
          )
        : undefined;
    return {
      ...(cleanTl as ISheetTimelineConfig),
      sheetId: mappedSheetId,
      ...(mappedPivSheetId ? { linkedPivotSheetId: mappedPivSheetId } : {}),
    };
  });

  const importedNamedFunctions: ISheetNamedFunction[] = Array.isArray(
    parsedCustomWorkbookMeta?.namedFunctions
  )
    ? parsedCustomWorkbookMeta!.namedFunctions!
    : [];

  const resources: Array<{ name: string; data: string }> = [];
  if (Object.keys(drawingOutBySheet).length > 0) {
    resources.push({
      name: 'SHEET_DRAWING_PLUGIN',
      data: JSON.stringify(drawingOutBySheet),
    });
  }
  if (Object.keys(sparklinesOutBySheet).length > 0) {
    resources.push({
      name: YUDAO_SHEETS_SPARKLINES,
      data: JSON.stringify(sparklinesOutBySheet),
    });
  }
  if (importedOutlines.length > 0) {
    resources.push({
      name: YUDAO_SHEETS_OUTLINES,
      data: JSON.stringify(importedOutlines),
    });
  }
  if (importedShapes.length > 0) {
    resources.push({
      name: YUDAO_SHEETS_SHAPES,
      data: JSON.stringify(importedShapes),
    });
  }
  if (importedPivots.length > 0) {
    resources.push({
      name: YUDAO_SHEETS_PIVOTS,
      data: JSON.stringify(importedPivots),
    });
  }
  if (importedSlicers.length > 0) {
    resources.push({
      name: YUDAO_SHEETS_SLICERS,
      data: JSON.stringify(importedSlicers),
    });
  }
  if (importedTimelines.length > 0) {
    resources.push({
      name: YUDAO_SHEETS_TIMELINES,
      data: JSON.stringify(importedTimelines),
    });
  }
  if (importedNamedFunctions.length > 0) {
    resources.push({
      name: YUDAO_SHEETS_NAMED_FUNCTIONS,
      data: JSON.stringify(importedNamedFunctions),
    });
  }
  if (importedFilterViews.length > 0) {
    resources.push({
      name: YUDAO_SHEETS_FILTER_VIEWS,
      data: JSON.stringify(importedFilterViews),
    });
  }
  if (importedCharts.length > 0) {
    resources.push({
      name: YUDAO_SHEETS_CHARTS,
      data: JSON.stringify(importedCharts),
    });
  }
  if (Object.keys(cfOutBySheet).length > 0) {
    resources.push({
      name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
      data: JSON.stringify(cfOutBySheet),
    });
  }
  if (Object.keys(dvOutBySheet).length > 0) {
    resources.push({
      name: 'SHEET_DATA_VALIDATION_PLUGIN',
      data: JSON.stringify(dvOutBySheet),
    });
  }
  const afOutBySheet: Record<string, { ref: IRange }> = {};
  for (const sid of sheetOrder) {
    const af = (sheets[sid]?.custom as Record<string, any> | undefined)?.autoFilter as
      | IRange
      | undefined;
    if (af) afOutBySheet[sid] = { ref: af };
  }
  if (Object.keys(afOutBySheet).length > 0) {
    resources.push({
      name: 'SHEET_AUTO_FILTER_PLUGIN',
      data: JSON.stringify(afOutBySheet),
    });
  }

  const perSheetPrintCfgMap: Record<string, Partial<ISheetPrintConfig>> = {};
  for (const sid of sheetOrder) {
    const sCfg = (sheets[sid]?.custom as Record<string, any> | undefined)?.printConfig as
      | Partial<ISheetPrintConfig>
      | undefined;
    if (sCfg && Object.keys(sCfg).length > 0) {
      perSheetPrintCfgMap[sid] = sCfg;
    }
  }
  const printSheetKeys = Object.keys(perSheetPrintCfgMap);
  let workbookPrintCfg: Partial<ISheetPrintConfig> | undefined;
  if (printSheetKeys.length > 0) {
    if (sheetOrder.length === 1) {
      const onlySid = sheetOrder[0];
      const onlyCfg = perSheetPrintCfgMap[onlySid] ?? perSheetPrintCfgMap[printSheetKeys[0]];
      workbookPrintCfg = {
        ...onlyCfg,
        bySheetId: perSheetPrintCfgMap,
      };
    } else {
      workbookPrintCfg = {
        bySheetId: perSheetPrintCfgMap,
      };
    }
    resources.push({
      name: 'YUDAO_SHEETS_PRINT_CONFIG',
      data: JSON.stringify(workbookPrintCfg),
    });
  }

  const outWorkbookData: Partial<IWorkbookData> & Record<string, any> = {
    id: wbId,
    name: workbookName,
    appVersion: '1.6.204',
    locale: LocaleType.ZH_CN,
    styles: stylesMap,
    sheetOrder,
    sheets,
    ...(resources.length > 0 ? { resources } : {}),
    ...(workbookStructureLocked ? { workbookStructureLocked: true } : {}),
    ...(parsedDefinedNames.length > 0 ? { definedNames: parsedDefinedNames } : {}),
    ...(Object.keys(conditionalRulesOut).length > 0
      ? { conditionalRules: conditionalRulesOut }
      : {}),
    ...(parsedCellNotes.length > 0 ? { cellNotes: parsedCellNotes } : {}),
    ...(workbookPrintCfg ||
    importedCharts.length > 0 ||
    Object.keys(importedChartSheets).length > 0 ||
    importedShapes.length > 0 ||
    importedOutlines.length > 0 ||
    importedPivots.length > 0 ||
    importedSlicers.length > 0 ||
    importedTimelines.length > 0 ||
    importedNamedFunctions.length > 0 ||
    importedFilterViews.length > 0 ||
    Object.keys(sparklinesOutBySheet).length > 0
      ? {
          __templateMetadata: {
            ...(workbookPrintCfg ? { printConfig: workbookPrintCfg } : {}),
            ...(importedCharts.length > 0 ? { charts: importedCharts } : {}),
            ...(Object.keys(importedChartSheets).length > 0
              ? { chartSheets: importedChartSheets }
              : {}),
            ...(importedShapes.length > 0 ? { shapes: importedShapes } : {}),
            ...(importedOutlines.length > 0 ? { outlines: importedOutlines } : {}),
            ...(importedPivots.length > 0
              ? { pivots: importedPivots, pivotSources: importedPivotSources }
              : {}),
            ...(importedSlicers.length > 0 ? { slicers: importedSlicers } : {}),
            ...(importedTimelines.length > 0 ? { timelines: importedTimelines } : {}),
            ...(importedNamedFunctions.length > 0
              ? { namedFunctions: importedNamedFunctions }
              : {}),
            ...(importedFilterViews.length > 0
              ? {
                  filterViews: importedFilterViews,
                  ...(Object.keys(importedActiveFilterViewBySheet).length > 0
                    ? { activeFilterViewBySheet: importedActiveFilterViewBySheet }
                    : {}),
                }
              : {}),
            ...(Object.keys(sparklinesOutBySheet).length > 0
              ? { sparklines: sparklinesOutBySheet }
              : {}),
          },
        }
      : {}),
  };

  return {
    workbookData: outWorkbookData,
    warnings,
  };
}

/**
 * Pure-frontend `.xlsx` reader returning Univer `IWorkbookData`.
 * Throws `XlsxImportError` on invalid archives and `XlsxExportError` (`XLSX_PASSWORD_REQUIRED` /
 * `XLSX_INVALID_PASSWORD`) on encrypted `.xlsx` files without valid credentials.
 */
export async function parseXlsxBytesToWorkbookData(
  bytes: Uint8Array,
  workbookNameOrOptions?: string | IXlsxImportOptions,
  maybeOptions?: IXlsxImportOptions
): Promise<Partial<IWorkbookData>> {
  const { workbookData } = await parseXlsxBytesWithReport(
    bytes,
    workbookNameOrOptions,
    maybeOptions
  );
  return workbookData;
}

/** Alias for `parseXlsxBytesToWorkbookData` */
export const importXlsxToSnapshot = parseXlsxBytesToWorkbookData;
/** Alias for `parseXlsxBytesWithReport` */
export const importXlsxToSnapshotWithReport = parseXlsxBytesWithReport;
/** Alias for `parseXlsxBytesToWorkbookData` */
export const decodeXlsx = parseXlsxBytesToWorkbookData;
/** Alias for `parseXlsxBytesWithReport` */
export const decodeXlsxWithReport = parseXlsxBytesWithReport;
/** Alias for `parseXlsxBytesWithReport` */
export const inspectXlsx = parseXlsxBytesWithReport;

export function exportWorksheetCsv(
  rawSnapshot: IWorkbookData,
  data?: Record<string, unknown>
): string {
  const snapshot = data ? compileWorkbookWithDataset(rawSnapshot, data) : rawSnapshot;
  const firstSheetId = snapshot.sheetOrder?.[0] ?? Object.keys(snapshot.sheets ?? {})[0];
  const sheet = firstSheetId ? snapshot.sheets?.[firstSheetId] : undefined;
  const cells = sheet?.cellData ?? {};
  if (data) {
    evaluateBasicSheetFormulas(cells);
  }

  const rowNums = Object.keys(cells).map(Number).filter((n) => !Number.isNaN(n));
  if (rowNums.length === 0) return '';
  const maxR = Math.max(...rowNums);
  let maxC = 0;
  for (const r of rowNums) {
    const cNums = Object.keys(cells[r] ?? {}).map(Number).filter((n) => !Number.isNaN(n));
    if (cNums.length) maxC = Math.max(maxC, ...cNums);
  }

  const lines: string[] = [];
  for (let r = 0; r <= maxR; r++) {
    const cols: string[] = [];
    for (let c = 0; c <= maxC; c++) {
      const raw = cells[r]?.[c]?.v;
      const str = raw == null ? '' : String(raw);
      cols.push(
        str.includes(',') || str.includes('"') || str.includes('\n') || str.includes('\r')
          ? `"${str.replace(/"/g, '""')}"`
          : str
      );
    }
    lines.push(cols.join(','));
  }
  return lines.join('\r\n');
}

function renderDiagonalHeaderSvg(diag: ISheetDiagonalHeaderConfig): string {
  const parts = diag.text.split('|').map((s) => escapeXml(s.trim()));
  if (diag.type === 'double' || parts.length >= 3) {
    const [leftLbl = '', midLbl = '', rightLbl = ''] = parts;
    return `<div style="position:relative;width:100%;height:100%;min-height:36px;overflow:hidden;">
      <svg viewBox="0 0 100 100" preserveAspectRatio="none" style="position:absolute;inset:0;width:100%;height:100%;">
        <line x1="0" y1="0" x2="100" y2="55" stroke="#64748b" stroke-width="1.2"/>
        <line x1="0" y1="0" x2="55" y2="100" stroke="#64748b" stroke-width="1.2"/>
      </svg>
      <span style="position:absolute;top:2px;right:4px;font-size:9pt;">${rightLbl}</span>
      <span style="position:absolute;bottom:2px;right:4px;font-size:8.5pt;">${midLbl}</span>
      <span style="position:absolute;bottom:2px;left:4px;font-size:9pt;">${leftLbl}</span>
    </div>`;
  }
  const [bottomLbl = '', topLbl = ''] = parts;
  return `<div style="position:relative;width:100%;height:100%;min-height:32px;overflow:hidden;">
    <svg viewBox="0 0 100 100" preserveAspectRatio="none" style="position:absolute;inset:0;width:100%;height:100%;">
      <line x1="0" y1="0" x2="100" y2="100" stroke="#64748b" stroke-width="1.2"/>
    </svg>
    <span style="position:absolute;top:2px;right:4px;font-size:9pt;">${topLbl}</span>
    <span style="position:absolute;bottom:2px;left:4px;font-size:9pt;">${bottomLbl}</span>
  </div>`;
}

function renderSparklineSvg(
  spark: ISheetSparklineConfig,
  cells: Record<number, Record<number, ICellData>>
): string {
  const rng = parseA1Range(spark.dataRange);
  if (!rng) return '';
  const vals: number[] = [];
  for (let r = rng.startRow; r <= rng.endRow; r++) {
    for (let c = rng.startColumn; c <= rng.endColumn; c++) {
      const n = Number(cells[r]?.[c]?.v ?? 0);
      vals.push(Number.isFinite(n) ? n : 0);
    }
  }
  if (vals.length === 0) return '';
  const color = spark.color || '#2563eb';
  const negColor = spark.negativeColor || '#ef4444';
  const min = Math.min(0, ...vals);
  const max = Math.max(1, ...vals);
  const span = max - min || 1;

  if (spark.type === 'bar' || spark.type === 'winloss') {
    const bw = Math.max(4, Math.floor(84 / vals.length) - 2);
    const bars = vals
      .map((v, i) => {
        const x = 6 + i * (bw + 2);
        if (spark.type === 'winloss') {
          const y = v >= 0 ? 4 : 13;
          return `<rect x="${x}" y="${y}" width="${bw}" height="8" rx="1" fill="${v >= 0 ? color : negColor}"/>`;
        }
        const h = Math.max(2, Math.round((Math.abs(v) / span) * 18));
        const y = v >= 0 ? 20 - h : 12;
        return `<rect x="${x}" y="${y}" width="${bw}" height="${h}" rx="1" fill="${v >= 0 ? color : negColor}"/>`;
      })
      .join('');
    return `<svg viewBox="0 0 96 24" style="width:100%;height:20px;display:block;">${bars}</svg>`;
  }

  const pts = vals
    .map((v, i) => {
      const x = vals.length === 1 ? 48 : 6 + (i / (vals.length - 1)) * 84;
      const y = 20 - ((v - min) / span) * 16;
      return `${x.toFixed(1)},${y.toFixed(1)}`;
    })
    .join(' ');
  return `<svg viewBox="0 0 96 24" style="width:100%;height:20px;display:block;">
    <polyline fill="none" stroke="${color}" stroke-width="1.8" points="${pts}"/>
  </svg>`;
}

export function exportSheetPrintHtml(
  rawSnapshot: IWorkbookData,
  options?: {
    data?: Record<string, unknown>;
    sheetId?: string;
    printConfig?: Partial<ISheetPrintConfig>;
    resolvedImages?: Map<string, ISheetImageResolvedPayload>;
  }
): string {
  const snapshot = options?.data
    ? compileWorkbookWithDataset(rawSnapshot, options.data, { printConfig: options?.printConfig })
    : rawSnapshot;
  const primarySheetId =
    options?.sheetId ?? snapshot.sheetOrder?.[0] ?? Object.keys(snapshot.sheets ?? {})[0];
  const stylesMap = snapshot.styles ?? {};

  const mergedInputCfg: Partial<ISheetPrintConfig> = resolveWorksheetPrintConfig(
    snapshot,
    primarySheetId,
    { printConfig: options?.printConfig }
  );

  const cfg: ISheetPrintConfig = {
    paperOrientation: mergedInputCfg.paperOrientation ?? 'A4_LANDSCAPE',
    scaleMode: mergedInputCfg.scaleMode ?? 'all',
    currentPageIndex: mergedInputCfg.currentPageIndex ?? 1,
    repeatHeaderRow: mergedInputCfg.repeatHeaderRow ?? null,
    pinFooterRow: mergedInputCfg.pinFooterRow ?? null,
    repeatFooterRows: mergedInputCfg.repeatFooterRows ?? 0,
    pinFooterToBottom: mergedInputCfg.pinFooterToBottom ?? false,
    pageBreakAfterGroup: mergedInputCfg.pageBreakAfterGroup ?? false,
    showGridlines: mergedInputCfg.showGridlines ?? true,
    showPageBreakLines: mergedInputCfg.showPageBreakLines ?? true,
    multiColumnCount: mergedInputCfg.multiColumnCount ?? 1,
    multiColumnRowsPerCol: mergedInputCfg.multiColumnRowsPerCol ?? 25,
    columnMarginPt: mergedInputCfg.columnMarginPt,
    fixedRowsPerPage: mergedInputCfg.fixedRowsPerPage,
    wordFormStyle: mergedInputCfg.wordFormStyle ?? false,
    headerTitle: mergedInputCfg.headerTitle ?? '',
    headerLeft: mergedInputCfg.headerLeft,
    headerCenter: mergedInputCfg.headerCenter,
    headerRight: mergedInputCfg.headerRight,
    footerLeft: mergedInputCfg.footerLeft,
    footerCenter: mergedInputCfg.footerCenter,
    footerRight: mergedInputCfg.footerRight,
    showPageFooter: mergedInputCfg.showPageFooter ?? true,
    showPageNumbers:
      mergedInputCfg.showPageNumbers ?? (mergedInputCfg.showPageFooter ?? true),
    pageNumberAlign: mergedInputCfg.pageNumberAlign ?? 'right',
    pageNumberStartPage: mergedInputCfg.pageNumberStartPage ?? 1,
    startPageNumber: mergedInputCfg.startPageNumber ?? 1,
    watermarkText: mergedInputCfg.watermarkText ?? '',
    watermarkImageUrl: mergedInputCfg.watermarkImageUrl ?? '',
    overlayBackgroundUrl:
      mergedInputCfg.overlayBackgroundUrl ||
      mergedInputCfg.backgroundImageUrl ||
      '',
    backgroundImageUrl: mergedInputCfg.backgroundImageUrl ?? '',
    excludeBackgroundOnPrint: mergedInputCfg.excludeBackgroundOnPrint ?? true,
    repeatFreezeInPrint: mergedInputCfg.repeatFreezeInPrint ?? false,
    printScope: mergedInputCfg.printScope ?? 'activeSheet',
    selectionRange: mergedInputCfg.selectionRange ?? '',
    trimBlank: mergedInputCfg.trimBlank ?? true,
  };

  let pageSizeCss = 'A4 portrait';
  let paperMaxW = 740;
  let paperMinH = 1000;
  let paperLabel = 'A4 纵向';
  if (
    cfg.paperOrientation === 'A4_LANDSCAPE' ||
    (cfg.paperOrientation === 'landscape' && mergedInputCfg.paperSize !== 'A3')
  ) {
    pageSizeCss = `${mergedInputCfg.paperSize ?? 'A4'} landscape`;
    paperMaxW = 1040;
    paperMinH = 680;
    paperLabel = `${mergedInputCfg.paperSize ?? 'A4'} 横向`;
  } else if (
    cfg.paperOrientation === 'A3_LANDSCAPE' ||
    (cfg.paperOrientation === 'landscape' && mergedInputCfg.paperSize === 'A3')
  ) {
    pageSizeCss = 'A3 landscape';
    paperMaxW = 1420;
    paperMinH = 960;
    paperLabel = 'A3 横向';
  } else if (cfg.paperOrientation === 'portrait' && mergedInputCfg.paperSize) {
    pageSizeCss = `${mergedInputCfg.paperSize} portrait`;
    paperLabel = `${mergedInputCfg.paperSize} 纵向`;
  } else if (cfg.paperOrientation === 'INVOICE_240_140') {
    pageSizeCss = '240mm 140mm';
    paperMaxW = 880;
    paperMinH = 480;
    paperLabel = '240×140mm 二等分针式票据';
  } else if (cfg.paperOrientation === 'INVOICE_240_93') {
    pageSizeCss = '240mm 93mm';
    paperMaxW = 880;
    paperMinH = 320;
    paperLabel = '240×93mm 三等分针式票据';
  }

  const scaleMode = cfg.scaleMode ?? 'all';
  const splitCols = cfg.multiColumnCount && cfg.multiColumnCount > 1 ? cfg.multiColumnCount : 1;
  const fixedRowsLimit =
    cfg.fixedRowsPerPage !== undefined && Number(cfg.fixedRowsPerPage) > 0
      ? Math.max(1, Math.floor(Number(cfg.fixedRowsPerPage)))
      : 0;
  const rowsPerSplitCol = Math.max(
    1,
    fixedRowsLimit > 0 ? fixedRowsLimit : (cfg.multiColumnRowsPerCol ?? 25)
  );
  const colMarginPt =
    cfg.columnMarginPt !== undefined && Number.isFinite(cfg.columnMarginPt)
      ? Math.max(0, Number(cfg.columnMarginPt))
      : 10.5;

  const orderedVisibleSids = (
    snapshot.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot.sheets ?? {})
  ).filter((sid) => Boolean(snapshot.sheets?.[sid]) && !snapshot.sheets?.[sid]?.hidden);

  const targetSids =
    cfg.printScope === 'allSheets' && orderedVisibleSids.length > 0
      ? orderedVisibleSids
      : primarySheetId
        ? [primarySheetId]
        : orderedVisibleSids.slice(0, 1);

  const selRangeBound =
    cfg.printScope === 'selection' && cfg.selectionRange
      ? parseA1Range(cfg.selectionRange)
      : null;

  const allRenderedSections: string[] = [];

  targetSids.forEach((sid, sheetListIdx) => {
    const sheet = snapshot.sheets?.[sid];
    const cells = sheet?.cellData ?? {};
    const merges = sheet?.mergeData ?? [];
    evaluateBasicSheetFormulas(cells, undefined, merges);

    const rowNums = Object.keys(cells)
      .map(Number)
      .filter((n) => !Number.isNaN(n));
    let minR = selRangeBound ? selRangeBound.startRow : 0;
    let maxR = selRangeBound
      ? selRangeBound.endRow
      : rowNums.length > 0
        ? Math.max(...rowNums)
        : 0;
    let minC = selRangeBound ? selRangeBound.startColumn : 0;
    let maxC = selRangeBound ? selRangeBound.endColumn : 0;
    if (!selRangeBound) {
      for (const r of rowNums) {
        const cNums = Object.keys(cells[r] ?? {})
          .map(Number)
          .filter((n) => !Number.isNaN(n));
        if (cNums.length) maxC = Math.max(maxC, ...cNums);
      }
      for (const m of merges) {
        maxR = Math.max(maxR, m.endRow);
        maxC = Math.max(maxC, m.endColumn);
      }
      if (cfg.trimBlank) {
        while (maxR > 0) {
          const hasContent = Object.values(cells[maxR] ?? {}).some(
            (c) =>
              (c?.v != null && String(c.v).trim() !== '') ||
              Boolean(c?.f) ||
              Boolean(getCellYudaoMeta(c)?.diagonal) ||
              Boolean(c?.s)
          );
          if (hasContent) break;
          maxR--;
        }
      }
    }

    // Precompute sticky freeze pane cumulative `top` / `left` pixel offsets
    const freezeXSplit = !selRangeBound ? Math.max(0, Math.floor(sheet?.freeze?.xSplit ?? 0)) : 0;
    const freezeYSplit = !selRangeBound ? Math.max(0, Math.floor(sheet?.freeze?.ySplit ?? 0)) : 0;
    const freezeRowTopPx = new Map<number, number>();
    if (freezeYSplit > 0) {
      let accTop = 0;
      for (let r = minR; r < Math.min(maxR + 1, freezeYSplit); r++) {
        if (sheet?.rowData?.[r]?.hd === 1) continue;
        freezeRowTopPx.set(r, accTop);
        accTop += sheet?.rowData?.[r]?.h ?? 26;
      }
    }
    const freezeColLeftPx = new Map<number, number>();
    if (freezeXSplit > 0) {
      let accLeft = 0;
      for (let c = minC; c < Math.min(maxC + 1, freezeXSplit); c++) {
        if (sheet?.columnData?.[c]?.hd === 1) continue;
        freezeColLeftPx.set(c, accLeft);
        accLeft += sheet?.columnData?.[c]?.w ?? 100;
      }
    }

    const buildSectionMergeLookup = (sectionRows: number[]) => {
      const master = new Map<string, { rowSpan: number; colSpan: number }>();
      const covered = new Set<string>();
      for (const m of merges) {
        const visRows = sectionRows.filter((r) => r >= m.startRow && r <= m.endRow);
        const startC = Math.max(minC, m.startColumn);
        const endC = Math.min(maxC, m.endColumn);
        if (visRows.length === 0 || endC < startC) continue;
        const firstRow = visRows[0];
        master.set(`${firstRow}_${startC}`, {
          rowSpan: visRows.length,
          colSpan: endC - startC + 1,
        });
        for (const rr of visRows) {
          for (let cc = startC; cc <= endC; cc++) {
            if (rr !== firstRow || cc !== startC) {
              covered.add(`${rr}_${cc}`);
            }
          }
        }
      }
      return { master, covered };
    };

    const renderSectionRowsHtml = (
      sectionRows: number[],
      isHeaderTag = false,
      activeCellsMap = cells,
      condVisuals = evaluateWorksheetConditionalVisuals(snapshot, sid, activeCellsMap)
    ): string[] => {
      if (sectionRows.length === 0) return [];
      const { master, covered } = buildSectionMergeLookup(sectionRows);
      const tag = isHeaderTag ? 'th' : 'td';

      return sectionRows.map((r) => {
        const tds: string[] = [];
        const rh = sheet?.rowData?.[r]?.h ?? 26;

        for (let c = minC; c <= maxC; c++) {
          const key = `${r}_${c}`;
          if (covered.has(key)) continue;

          const span = master.get(key);
          let cell = activeCellsMap[r]?.[c];
          if (!cell) {
            const hitM = merges.find(
              (m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn
            );
            if (hitM) cell = activeCellsMap[hitM.startRow]?.[hitM.startColumn];
          }
          const st = resolveCellStyle(cell, stylesMap);
          const meta = getCellYudaoMeta(cell);
          const cfVis = condVisuals.get(key);

          const isGraphicCell =
            Boolean(meta?.diagonal) ||
            meta?.renderType === 'qrcode' ||
            meta?.renderType === 'barcode' ||
            meta?.renderType === 'image' ||
            meta?.renderType === 'progress' ||
            meta?.renderType === 'rate' ||
            meta?.renderType === 'tag';
          const css: string[] = [
            `height:${rh}px`,
            isGraphicCell ? 'padding:2px 4px' : 'padding:4px 8px',
          ];

          const effectiveBg = !cfg.wordFormStyle ? (cfVis?.style?.bg ?? st?.bg?.rgb) : undefined;
          const effectiveFg = cfVis?.style?.fg ?? st?.cl?.rgb;
          const effectiveBold = cfVis?.style?.bold ?? st?.bl === 1;
          const effectiveItalic = cfVis?.style?.italic ?? st?.it === 1;

          if (effectiveBg) css.push(`background:${effectiveBg}`);
          if (effectiveFg) css.push(`color:${effectiveFg}`);
          if (effectiveBold) css.push('font-weight:700');
          if (effectiveItalic) css.push('font-style:italic');
          if (st?.fs) css.push(`font-size:${st.fs}pt`);
          if (
            meta?.renderType === 'qrcode' ||
            meta?.renderType === 'barcode' ||
            meta?.renderType === 'image' ||
            meta?.renderType === 'tag' ||
            Boolean(meta?.diagonal) ||
            st?.ht === 2
          ) {
            css.push('text-align:center');
          } else if (st?.ht === 3 || typeof cell?.v === 'number') {
            css.push('text-align:right');
          } else {
            css.push('text-align:left');
          }

          const hasExplicitBorder = Boolean(st?.bd?.t || st?.bd?.b || st?.bd?.l || st?.bd?.r);
          if (cfg.wordFormStyle) {
            if (meta?.fillConfig?.editable) {
              css.push('border-bottom:1px solid #31363F');
            }
          } else if (hasExplicitBorder) {
            css.push('border:1px solid #4E5565');
          } else if (cfg.showGridlines) {
            css.push('border:1px solid #E3E5EA');
          }

          // Interactive preview sticky freeze panes (`yudao-sticky-row`, `yudao-sticky-col`, `yudao-sticky-corner`)
          const stickyClasses: string[] = [];
          const isStickyRow = splitCols === 1 && freezeRowTopPx.has(r);
          const isStickyCol = splitCols === 1 && freezeColLeftPx.has(c);
          if (isStickyRow && isStickyCol) {
            stickyClasses.push('yudao-sticky-row', 'yudao-sticky-col', 'yudao-sticky-corner');
            css.push(
              'position:sticky',
              `top:${freezeRowTopPx.get(r)!}px`,
              `left:${freezeColLeftPx.get(c)!}px`,
              'z-index:4'
            );
            if (!effectiveBg) css.push('background:#FFFFFF');
          } else if (isStickyRow) {
            stickyClasses.push('yudao-sticky-row');
            css.push('position:sticky', `top:${freezeRowTopPx.get(r)!}px`, 'z-index:3');
            if (!effectiveBg) css.push('background:#FFFFFF');
          } else if (isStickyCol) {
            stickyClasses.push('yudao-sticky-col');
            css.push('position:sticky', `left:${freezeColLeftPx.get(c)!}px`, 'z-index:2');
            if (!effectiveBg) css.push('background:#FFFFFF');
          }

          const classAttr = stickyClasses.length > 0 ? `class="${stickyClasses.join(' ')}"` : '';
          const spanAttrs = [
            classAttr,
            span && span.rowSpan > 1 ? `rowspan="${span.rowSpan}"` : '',
            span && span.colSpan > 1 ? `colspan="${span.colSpan}"` : '',
          ]
            .filter(Boolean)
            .join(' ');

          const rawStrVal = cell?.v == null ? '' : String(cell.v).trim();
          let innerHtml: string;
          if (meta?.diagonal) {
            innerHtml = renderDiagonalHeaderSvg(meta.diagonal);
          } else if (meta?.sparkline) {
            innerHtml = renderSparklineSvg(meta.sparkline, activeCellsMap);
          } else if (meta?.renderType === 'qrcode' && rawStrVal !== '') {
            const qrSize = Math.max(24, rh * (span?.rowSpan ?? 1) - 4);
            const logoSrc = meta.qrLogoDataUrl
              ? (options?.resolvedImages?.get(meta.qrLogoDataUrl)?.dataUri ?? meta.qrLogoDataUrl)
              : undefined;
            const qrSvg = renderQrCodeSvg(rawStrVal, {
              size: qrSize,
              errorLevel: meta.qrErrorLevel ?? 'M',
              color: meta.barcodeColor,
              bgColor: meta.barcodeBgColor,
              logoDataUrl: logoSrc,
              logoSizeRatio: meta.qrLogoSizeRatio,
            });
            innerHtml = `<div style="display:flex;justify-content:center;align-items:center;width:100%;height:100%;">${qrSvg}</div>`;
          } else if (meta?.renderType === 'barcode' && rawStrVal !== '') {
            const bcH = Math.max(20, rh * (span?.rowSpan ?? 1) - 4);
            const bcSvg = renderIndustrialBarcodeSvg(rawStrVal, meta.barcodeFormat ?? 'CODE128', {
              height: bcH,
              color: meta.barcodeColor,
              bgColor: meta.barcodeBgColor,
              showText: meta.showBarcodeText,
            });
            innerHtml = `<div style="display:flex;justify-content:center;align-items:center;width:100%;height:${bcH}px;">${bcSvg}</div>`;
          } else if (meta?.renderType === 'image' && rawStrVal !== '') {
            const imgSrc = options?.resolvedImages?.get(rawStrVal)?.dataUri ?? rawStrVal;
            const imgH = Math.max(18, rh * (span?.rowSpan ?? 1) - 4);
            innerHtml = `<img src="${escapeXml(imgSrc)}" alt="cell-image" style="max-width:100%;max-height:${imgH}px;object-fit:contain;display:block;margin:0 auto;"/>`;
          } else if (
            (meta?.renderType === 'progress' ||
              meta?.renderType === 'rate' ||
              meta?.renderType === 'tag') &&
            rawStrVal !== ''
          ) {
            innerHtml = renderSheetRichCellHtml(meta.renderType, cell?.v, meta);
          } else if (meta?.renderType === 'cnMoney' && cell?.v != null) {
            innerHtml = escapeXml(formatCnMoney(cell.v as number | string));
          } else if (cfVis?.hideValue) {
            innerHtml = '&nbsp;';
          } else {
            innerHtml =
              cell?.v === undefined || cell?.v === null
                ? '&nbsp;'
                : typeof cell.v === 'number'
                  ? cell.v.toLocaleString('zh-CN', { maximumFractionDigits: 2 })
                  : escapeXml(String(cell.v));
          }

          const cCustom = (cell?.custom ?? {}) as Record<string, any>;
          const linkHref =
            typeof cCustom.yudaoHyperlink === 'string'
              ? cCustom.yudaoHyperlink
              : typeof cCustom.hyperlink?.url === 'string'
                ? cCustom.hyperlink.url
                : undefined;
          if (linkHref && innerHtml !== '&nbsp;') {
            innerHtml = `<a href="${escapeXml(linkHref)}" target="_blank" rel="noopener noreferrer" style="color:#2C53F1;text-decoration:underline;">${innerHtml}</a>`;
          }

          if (cfVis?.icon) {
            const iconSvg = renderConditionalIconSvg(cfVis.icon, 13);
            innerHtml = cfVis.hideValue
              ? `<span class="yudao-cf-icon" style="display:inline-flex;align-items:center;justify-content:center;width:100%;">${iconSvg}</span>`
              : `<span class="yudao-cf-icon-wrap" style="display:inline-flex;align-items:center;gap:4px;width:100%;justify-content:${st?.ht === 2 ? 'center' : st?.ht === 3 || typeof cell?.v === 'number' ? 'space-between' : 'flex-start'};">${iconSvg}<span>${innerHtml}</span></span>`;
          }

          if (cfVis?.dataBar) {
            const pct = Math.max(0, Math.min(100, Math.round(cfVis.dataBar.percent * 1000) / 10));
            innerHtml = `<div class="yudao-cf-databar-wrap" style="position:relative;width:100%;height:100%;display:flex;align-items:center;"><div class="yudao-cf-databar" style="position:absolute;left:0;top:1px;bottom:1px;width:${pct}%;background:${escapeXml(cfVis.dataBar.color)};opacity:0.26;border-radius:2px;pointer-events:none;"></div><span style="position:relative;z-index:1;width:100%;">${innerHtml}</span></div>`;
          }

          tds.push(`<${tag} ${spanAttrs} style="${css.join(';')}">${innerHtml}</${tag}>`);
        }

        return `<tr>${tds.join('')}</tr>`;
      });
    };

    const freezeRows =
      cfg.repeatFreezeInPrint && (sheet?.freeze?.ySplit ?? 0) > 0
        ? sheet!.freeze!.ySplit!
        : 0;
    const repeatIdx =
      cfg.repeatHeaderRow != null && cfg.repeatHeaderRow >= 1
        ? cfg.repeatHeaderRow - 1
        : freezeRows >= 1
          ? freezeRows - 1
          : -1;
    const repeatFooterCount = Math.max(0, Math.floor(cfg.repeatFooterRows ?? 0));
    const pinFooterStartIdx =
      cfg.pinFooterRow != null && cfg.pinFooterRow >= 1 ? cfg.pinFooterRow - 1 : -1;

    const headerRowIndices: number[] = [];
    const nonHeaderRows: number[] = [];
    for (let r = minR; r <= maxR; r++) {
      if (sheet?.rowData?.[r]?.hd === 1) continue;
      if (!selRangeBound && repeatIdx >= 0 && r <= repeatIdx) {
        headerRowIndices.push(r);
      } else {
        nonHeaderRows.push(r);
      }
    }

    let footerRowIndices: number[] = [];
    let bodyRowIndices: number[] = nonHeaderRows;
    if (!selRangeBound && repeatFooterCount > 0 && nonHeaderRows.length > repeatFooterCount) {
      footerRowIndices = nonHeaderRows.slice(-repeatFooterCount);
      bodyRowIndices = nonHeaderRows.slice(0, nonHeaderRows.length - repeatFooterCount);
    } else if (!selRangeBound && pinFooterStartIdx >= 0) {
      footerRowIndices = nonHeaderRows.filter((r) => r >= pinFooterStartIdx);
      bodyRowIndices = nonHeaderRows.filter((r) => r < pinFooterStartIdx);
    } else if (!selRangeBound) {
      let trailingPageRows = 0;
      for (let i = nonHeaderRows.length - 1; i >= 0; i--) {
        if (rowHasPageScopedExpression(cells[nonHeaderRows[i]])) trailingPageRows++;
        else break;
      }
      if (trailingPageRows > 0 && trailingPageRows < nonHeaderRows.length) {
        footerRowIndices = nonHeaderRows.slice(-trailingPageRows);
        bodyRowIndices = nonHeaderRows.slice(0, nonHeaderRows.length - trailingPageRows);
      }
    }

    const groupEndRows = new Set<number>();
    if (cfg.pageBreakAfterGroup) {
      for (const r of bodyRowIndices) {
        if ((sheet?.rowData?.[r] as Record<string, unknown> | undefined)?.yudaoGroupEnd === true) {
          groupEndRows.add(r);
        }
      }
      if (groupEndRows.size === 0 && merges.length > 0) {
        const vertMerges = merges.filter((m) => m.startColumn === m.endColumn && m.endRow > m.startRow);
        if (vertMerges.length > 0) {
          const topGroupCol = Math.min(...vertMerges.map((m) => m.startColumn));
          for (const vm of vertMerges) {
            if (vm.startColumn !== topGroupCol) continue;
            const nextFirst = cells[vm.endRow + 1]?.[topGroupCol];
            const cObj = (nextFirst?.custom as Record<string, unknown> | undefined) ?? {};
            const hasSub = cObj._yudaoSubtotalRow === true || cObj.yudaoSubtotalRow === true;
            groupEndRows.add(hasSub ? vm.endRow + 1 : vm.endRow);
          }
        }
      }
    }

    const getRowPx = (r: number) => sheet?.rowData?.[r]?.h ?? 26;
    const headerTotalPx = headerRowIndices.reduce((s, r) => s + getRowPx(r), 0);
    const footerTotalPx = footerRowIndices.reduce((s, r) => s + getRowPx(r), 0);
    const usableBodyPx = Math.max(120, paperMinH - headerTotalPx - footerTotalPx - 56);

    const logicalBodyPages: number[][] = [];
    if (scaleMode === 'fitSinglePage') {
      logicalBodyPages.push(bodyRowIndices);
    } else if (bodyRowIndices.length === 0) {
      logicalBodyPages.push([]);
    } else if (splitCols > 1) {
      const pageRowCap = splitCols * rowsPerSplitCol;
      let curSlice: number[] = [];
      bodyRowIndices.forEach((r, idx) => {
        const rowMetaObj = (sheet?.rowData?.[r] ?? {}) as Record<string, unknown>;
        if (rowMetaObj.yudaoPageBreakBefore === true && curSlice.length > 0) {
          logicalBodyPages.push(curSlice);
          curSlice = [];
        }
        if (curSlice.length >= pageRowCap) {
          logicalBodyPages.push(curSlice);
          curSlice = [r];
        } else {
          curSlice.push(r);
        }
        const forceAfter =
          rowMetaObj.yudaoPageBreakAfter === true ||
          (cfg.pageBreakAfterGroup && groupEndRows.has(r));
        if (forceAfter && idx < bodyRowIndices.length - 1) {
          logicalBodyPages.push(curSlice);
          curSlice = [];
        }
      });
      if (curSlice.length > 0) {
        logicalBodyPages.push(curSlice);
      }
    } else {
      let curSlice: number[] = [];
      let accPx = 0;
      bodyRowIndices.forEach((r, idx) => {
        const rowMetaObj = (sheet?.rowData?.[r] ?? {}) as Record<string, unknown>;
        if (rowMetaObj.yudaoPageBreakBefore === true && curSlice.length > 0) {
          logicalBodyPages.push(curSlice);
          curSlice = [];
          accPx = 0;
        }
        const rh = getRowPx(r);
        const exceedsPage =
          fixedRowsLimit > 0 ? curSlice.length >= fixedRowsLimit : accPx + rh > usableBodyPx;
        if (curSlice.length > 0 && exceedsPage) {
          logicalBodyPages.push(curSlice);
          curSlice = [r];
          accPx = rh;
        } else {
          curSlice.push(r);
          accPx += rh;
        }
        const forceAfter =
          rowMetaObj.yudaoPageBreakAfter === true ||
          (cfg.pageBreakAfterGroup && groupEndRows.has(r));
        if (forceAfter && idx < bodyRowIndices.length - 1) {
          logicalBodyPages.push(curSlice);
          curSlice = [];
          accPx = 0;
        }
      });
      if (curSlice.length > 0) {
        logicalBodyPages.push(curSlice);
      }
    }

    const docTotalPages = Math.max(1, logicalBodyPages.length);
    const curPageIdx1Based = Math.max(1, Math.floor(cfg.currentPageIndex ?? 1));
    const selectedPages: Array<{ rows: number[]; physPage: number }> =
      scaleMode === 'currentPage'
        ? [
            {
              rows: logicalBodyPages[Math.min(docTotalPages - 1, curPageIdx1Based - 1)] ?? [],
              physPage: Math.min(docTotalPages, curPageIdx1Based),
            },
          ]
        : logicalBodyPages.map((rows, i) => ({ rows, physPage: i + 1 }));

    const rawColWidths: number[] = [];
    for (let c = minC; c <= maxC; c++) {
      rawColWidths.push(sheet?.columnData?.[c]?.w ?? 100);
    }
    const rawTotalTableW = rawColWidths.reduce((a, b) => a + b, 0) || paperMaxW;
    const rawTotalTableH =
      headerTotalPx +
      bodyRowIndices.reduce((s, r) => s + getRowPx(r), 0) +
      footerTotalPx +
      64;

    const isFitWidthLike =
      scaleMode === 'fitWidth' || scaleMode === 'fitSinglePage' || splitCols > 1;
    const colGroupHtml = rawColWidths
      .map((w) =>
        isFitWidthLike
          ? `<col style="width:${((w / rawTotalTableW) * 100).toFixed(2)}%"/>`
          : `<col style="width:${w}px"/>`
      )
      .join('');

    const fitSingleZoom =
      scaleMode === 'fitSinglePage'
        ? Math.min(1, paperMaxW / rawTotalTableW, paperMinH / Math.max(1, rawTotalTableH))
        : 1;

    const evaluatedHtmlSlices = evaluatePageScopedExpressionsOnPages(
      selectedPages.map(({ rows, physPage }) => ({
        sheet: sheet ?? {},
        bodyRows: rows,
        headerRows: headerRowIndices,
        footerRows: footerRowIndices,
        pageNumber: physPage,
        totalPages: docTotalPages,
      }))
    );

    const pageNumStart = Math.max(1, Math.floor(cfg.pageNumberStartPage ?? 1));
    const startPageOffset = Math.max(1, Math.floor(cfg.startPageNumber ?? 1));
    const numberedTotal = Math.max(1, docTotalPages - (pageNumStart - 1));
    const pageAlign = cfg.pageNumberAlign ?? 'right';
    const isLastSheet = sheetListIdx === targetSids.length - 1;
    const hasCustomHeaderSlots = Boolean(cfg.headerLeft || cfg.headerCenter || cfg.headerRight);
    const hasCustomFooterSlots = Boolean(cfg.footerLeft || cfg.footerCenter || cfg.footerRight);

    selectedPages.forEach(({ rows: bodySlice, physPage }, idx) => {
      const pageCellsMap = evaluatedHtmlSlices[idx]?.sheet.cellData ?? cells;
      const pageCondVisuals = evaluateWorksheetConditionalVisuals(snapshot, sid, pageCellsMap);
      const theadRows = renderSectionRowsHtml(headerRowIndices, true, pageCellsMap, pageCondVisuals);
      const tfootRows = renderSectionRowsHtml(footerRowIndices, false, pageCellsMap, pageCondVisuals);
      const isLastRendered = isLastSheet && idx === selectedPages.length - 1;
      const breakStyle = !isLastRendered ? 'page-break-after:always;break-after:page;' : '';
      const pinnedLayoutStyle =
        cfg.pinFooterToBottom && tfootRows.length > 0 && scaleMode !== 'fitSinglePage'
          ? `display:flex;flex-direction:column;min-height:${paperMinH}px;`
          : '';
      const fitSingleStyle =
        scaleMode === 'fitSinglePage' && fitSingleZoom < 1
          ? `zoom:${fitSingleZoom.toFixed(3)};`
          : '';

      let mainTableBlock: string;
      if (splitCols > 1) {
        const rowIdChunks: number[][] = [];
        for (let i = 0; i < bodySlice.length; i += rowsPerSplitCol) {
          rowIdChunks.push(bodySlice.slice(i, i + rowsPerSplitCol));
        }
        const subTables = (rowIdChunks.length > 0 ? rowIdChunks : [[]])
          .map((colRowIds) => {
            const colBodyTrs = renderSectionRowsHtml(
              colRowIds,
              false,
              pageCellsMap,
              pageCondVisuals
            );
            return `<table style="width:100%;">
        <colgroup>${colGroupHtml}</colgroup>
        ${theadRows.length ? `<thead>${theadRows.join('\n')}</thead>` : ''}
        <tbody>${colBodyTrs.join('\n')}</tbody>
      </table>`;
          })
          .join('\n');
        mainTableBlock = `<div class="yudao-multicol-grid yudao-newspaper-grid" data-column-count="${splitCols}" data-column-margin-pt="${colMarginPt}" style="display:grid;grid-template-columns:repeat(${splitCols},minmax(0,1fr));column-gap:${colMarginPt}pt;row-gap:12px;align-items:start;">${subTables}</div>`;
      } else {
        const tbodyRows = renderSectionRowsHtml(bodySlice, false, pageCellsMap, pageCondVisuals);
        const inlineTfoot =
          !cfg.pinFooterToBottom && tfootRows.length > 0
            ? `<tfoot>${tfootRows.join('\n')}</tfoot>`
            : '';
        const tblWidthCss = isFitWidthLike
          ? 'width:100%;max-width:100%;'
          : `width:${rawTotalTableW}px;max-width:100%;`;
        mainTableBlock = `<table style="${tblWidthCss}">
      <colgroup>${colGroupHtml}</colgroup>
      ${theadRows.length ? `<thead>${theadRows.join('\n')}</thead>` : ''}
      <tbody>${tbodyRows.join('\n')}</tbody>
      ${inlineTfoot}
    </table>`;
      }

      const pinnedFooterBlock =
        (cfg.pinFooterToBottom || splitCols > 1) && tfootRows.length > 0
          ? `<div class="yudao-pinned-footer" style="${cfg.pinFooterToBottom ? 'margin-top:auto;padding-top:8px;' : 'margin-top:8px;'}">
      <table style="width:100%;">
        <colgroup>${colGroupHtml}</colgroup>
        <tfoot>${tfootRows.join('\n')}</tfoot>
      </table>
    </div>`
          : '';

      const dispIdx = Math.max(0, physPage - pageNumStart);
      const dispCur = startPageOffset + dispIdx;
      const dispMax = startPageOffset + numberedTotal - 1;
      const hfContext = {
        pageNumber: dispCur,
        totalPages: dispMax,
        workbookName: snapshot.name || 'Spreadsheet Report',
        sheetName: sheet?.name || 'Sheet1',
      };

      const resolvedHeader = formatPrintHeaderFooterSlots(
        {
          left: cfg.headerLeft,
          center: cfg.headerCenter ?? cfg.headerTitle,
          right:
            cfg.headerRight ??
            (!hasCustomHeaderSlots && targetSids.length > 1
              ? `工作表：${sheet?.name || 'Sheet1'}`
              : undefined),
        },
        hfContext
      );

      const headerBlock = resolvedHeader.hasAny
        ? `<div class="print-header"><span class="print-header-left">${escapeXml(resolvedHeader.left)}</span><span class="print-header-center">${escapeXml(resolvedHeader.center)}</span><span class="print-header-right">${escapeXml(resolvedHeader.right)}</span></div>`
        : '';

      let pageNumberBlock = '';
      if (hasCustomFooterSlots) {
        const resolvedFooter = formatPrintHeaderFooterSlots(
          {
            left: cfg.footerLeft,
            center: cfg.footerCenter,
            right: cfg.footerRight,
          },
          hfContext
        );
        if (resolvedFooter.hasAny) {
          pageNumberBlock = `<div class="print-footer yudao-page-footer-slots" style="margin-top:8px;"><span class="print-footer-left">${escapeXml(resolvedFooter.left)}</span><span class="print-footer-center">${escapeXml(resolvedFooter.center)}</span><span class="print-footer-right">${escapeXml(resolvedFooter.right)}</span></div>`;
        }
      } else if (cfg.showPageNumbers && physPage >= pageNumStart) {
        pageNumberBlock = `<div class="yudao-page-number" style="text-align:${pageAlign};font-size:11px;color:#4E5565;margin-top:8px;">Page ${dispCur} / ${dispMax}（第 ${dispCur} / ${dispMax} 页）</div>`;
      }

      allRenderedSections.push(`<section class="yudao-print-page${cfg.pinFooterToBottom ? ' yudao-has-pinned-footer' : ''}" data-sheet-id="${escapeXml(sid)}" data-page-index="${physPage}" data-scale-mode="${scaleMode}" style="position:relative;z-index:1;${pinnedLayoutStyle}${fitSingleStyle}${breakStyle}">
    ${headerBlock}
    ${mainTableBlock}
    ${pinnedFooterBlock}
    ${pageNumberBlock}
  </section>`);
    });
  });

  const pagesHtml = allRenderedSections.join('\n');

  const watermarkTextHtml = cfg.watermarkText
    ? `<div class="yudao-watermark">${Array.from({ length: 12 })
        .map(() => `<span>${escapeXml(cfg.watermarkText!)}</span>`)
        .join('')}</div>`
    : '';

  const watermarkImgHtml = cfg.watermarkImageUrl
    ? `<div class="yudao-watermark-img" style="position:fixed;inset:0;pointer-events:none;z-index:8;display:grid;grid-template-columns:repeat(2,1fr);gap:80px;padding:60px;opacity:0.14;">${Array.from({ length: 4 })
        .map(
          () =>
            `<img src="${escapeXml(cfg.watermarkImageUrl!)}" alt="watermark" style="max-width:220px;max-height:140px;object-fit:contain;margin:auto;transform:rotate(-18deg);"/>`
        )
        .join('')}</div>`
    : '';

  const overlayHtml = cfg.overlayBackgroundUrl
    ? `<img class="yudao-overlay-bg ${cfg.excludeBackgroundOnPrint ? 'strip-on-print' : ''}" src="${escapeXml(cfg.overlayBackgroundUrl)}" alt="overlay"/>`
    : '';

  return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <title>${escapeXml(snapshot.name || 'Spreadsheet Report')}</title>
  <style>
    @page { size: ${pageSizeCss}; margin: ${cfg.overlayBackgroundUrl && cfg.excludeBackgroundOnPrint ? '0mm' : '10mm'}; }
    body {
      margin: 0;
      padding: 20px;
      font-family: -apple-system, 'PingFang SC', 'Microsoft YaHei', sans-serif;
      color: #1B1C1F;
      background: #FFFFFF;
    }
    .sheet-paper { position: relative; max-width: ${paperMaxW}px; margin: 0 auto; overflow: auto; }
    .yudao-overlay-bg { position: absolute; inset: 0; width: 100%; height: 100%; object-fit: contain; opacity: 0.35; pointer-events: none; z-index: 0; }
    @media print {
      body { padding: 0; }
      .sheet-paper { overflow: visible !important; }
      .yudao-overlay-bg.strip-on-print { display: none !important; }
      .yudao-sticky-row, .yudao-sticky-col, .yudao-sticky-corner {
        position: static !important;
        top: auto !important;
        left: auto !important;
      }
    }
    .yudao-watermark {
      position: fixed;
      inset: 0;
      pointer-events: none;
      z-index: 9;
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 60px;
      padding: 40px;
      opacity: 0.11;
    }
    .yudao-watermark span {
      transform: rotate(-28deg);
      font-size: 20px;
      font-weight: 700;
      color: #31363F;
      white-space: nowrap;
      user-select: none;
    }
    .print-header { position: relative; z-index: 1; display: flex; justify-content: space-between; align-items: center; gap: 8px; font-size: 11px; color: #4E5565; margin-bottom: 8px; }
    .print-header > span, .print-footer.yudao-page-footer-slots > span { flex: 1 1 0; }
    .print-header-left, .print-footer-left { text-align: left; }
    .print-header-center, .print-footer-center { text-align: center; }
    .print-header-right, .print-footer-right { text-align: right; }
    table { position: relative; z-index: 1; width: 100%; border-collapse: collapse; font-size: 10pt; table-layout: fixed; }
    thead { display: table-header-group; }
    tfoot { display: table-footer-group; }
    tr { page-break-inside: avoid; }
    .print-footer { position: relative; z-index: 1; margin-top: 12px; display: flex; justify-content: space-between; align-items: center; gap: 8px; font-size: 11px; color: #4E5565; }
  </style>
</head>
<body>
  ${watermarkTextHtml}
  ${watermarkImgHtml}
  <div class="sheet-paper" data-scale-mode="${scaleMode}" data-print-scope="${cfg.printScope ?? 'activeSheet'}" data-total-pages="${allRenderedSections.length}">
    ${overlayHtml}
    ${pagesHtml}
    ${cfg.showPageFooter && !Boolean(cfg.footerLeft || cfg.footerCenter || cfg.footerRight) ? `<div class="print-footer"><span>规格：${paperLabel} · 模式：${scaleMode}${splitCols > 1 ? ` · ${splitCols}栏折行排版` : ''}${cfg.excludeBackgroundOnPrint && cfg.overlayBackgroundUrl ? '（物理套打：打印自动剥离底图）' : ''}</span><span>起始页码：第 ${cfg.startPageNumber} 页</span></div>` : ''}
  </div>
</body>
</html>`;
}
