import {
  CellValueType,
  generateRandomId,
  type ICellData,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  LocaleType,
  type Nullable,
} from '@univerjs/core';
import type {
  ISheetCellDatasetFilterCondition,
  ISheetCellYudaoMeta,
  ISheetConditionCellStyle,
  ISheetConditionItem,
  ISheetConditionPropertyRule,
  ISheetCustomGroupBucket,
  ISheetDatasetField,
  ISheetDatasetGroup,
  ISheetDrillLink,
  ISheetDrillLinkParam,
  ISheetFloatingChart,
  ISheetPrintConfig,
  ISheetQueryParamField,
  ISheetTemplateMetadata,
  SheetBarcodeFormat,
  SheetCellFilterOperator,
  SheetConditionOperator,
} from '../types/sheet-report';
import { a1ToCellCoords, cellCoordsToA1 } from '../utils/sheet-dataset-engine';
import { getCellYudaoMeta } from '../utils/sheet-pro-analytics';

export interface IXmlReportImportResult {
  workbookData: IWorkbookData;
  metadata: ISheetTemplateMetadata;
}

const TEMPLATE_METADATA_RESOURCE_NAME = 'SHEET_TEMPLATE_METADATA_PLUGIN';
const ROOT_REPORT_OPEN_RE = /<(?:[a-z]-?)?report\b[^>]*>/i;

function escapeXml(raw: unknown): string {
  return String(raw ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function unescapeXmlText(raw: string): string {
  const cdataStripped = raw.replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1');
  return cdataStripped
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

function readAttr(attrs: string, name: string): string | undefined {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const m = attrs.match(new RegExp(`\\b${escaped}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'i'));
  const raw = m?.[1] ?? m?.[2];
  return raw !== undefined ? unescapeXmlText(raw) : undefined;
}

function parseXmlColorToHex(raw?: string): string | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  if (trimmed.startsWith('#')) {
    return trimmed.toUpperCase();
  }
  const rgbParts = trimmed.split(',').map((s) => Number(s.trim()));
  if (rgbParts.length >= 3 && rgbParts.slice(0, 3).every((n) => Number.isFinite(n))) {
    const [r, g, b] = rgbParts.map((n) => Math.max(0, Math.min(255, Math.round(n))));
    return `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b.toString(16).padStart(2, '0')}`.toUpperCase();
  }
  if (/^[0-9a-fA-F]{6}$/.test(trimmed)) {
    return `#${trimmed.toUpperCase()}`;
  }
  return undefined;
}

function hexToXmlRgbCsv(hex?: Nullable<string>): string | undefined {
  if (!hex) return undefined;
  const clean = hex.trim().replace(/^#/, '');
  let r = 0;
  let g = 0;
  let b = 0;
  if (/^[0-9a-fA-F]{6}$/.test(clean)) {
    r = parseInt(clean.slice(0, 2), 16);
    g = parseInt(clean.slice(2, 4), 16);
    b = parseInt(clean.slice(4, 6), 16);
  } else if (/^[0-9a-fA-F]{8}$/.test(clean)) {
    r = parseInt(clean.slice(2, 4), 16);
    g = parseInt(clean.slice(4, 6), 16);
    b = parseInt(clean.slice(6, 8), 16);
  } else if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    r = parseInt(clean[0] + clean[0], 16);
    g = parseInt(clean[1] + clean[1], 16);
    b = parseInt(clean[2] + clean[2], 16);
  } else {
    return undefined;
  }
  return `${r},${g},${b}`;
}

function mapXmlOpToConditionOp(rawOp?: string): SheetConditionOperator {
  const norm = (rawOp ?? '==').trim().toLowerCase();
  if (norm === '==' || norm === '=' || norm === 'eq' || norm === 'equals') return 'eq';
  if (norm === '!=' || norm === '<>' || norm === 'ne' || norm === 'neq' || norm === 'notequals') return 'neq';
  if (norm === '>' || norm === 'gt' || norm === 'greaterthan') return 'gt';
  if (norm === '>=' || norm === 'gte' || norm === 'equalgreatthan') return 'gte';
  if (norm === '<' || norm === 'lt' || norm === 'lessthan') return 'lt';
  if (norm === '<=' || norm === 'lte' || norm === 'equallessthan') return 'lte';
  if (norm === 'in') return 'in';
  if (norm === 'notin' || norm === 'not in' || norm === 'not_in') return 'notIn';
  if (norm === 'like' || norm === 'contains') return 'like';
  return 'eq';
}

function mapConditionOpToXml(op: SheetConditionOperator): string {
  if (op === 'eq') return '==';
  if (op === 'neq') return '!=';
  if (op === 'gt') return '>';
  if (op === 'gte') return '>=';
  if (op === 'lt') return '<';
  if (op === 'lte') return '<=';
  if (op === 'in') return 'in';
  if (op === 'notIn') return 'notIn';
  if (op === 'like') return 'like';
  return '==';
}

function mapXmlOpToCellFilterOp(rawOp?: string): SheetCellFilterOperator {
  const norm = (rawOp ?? '==').trim().toLowerCase();
  if (norm === '==' || norm === '=' || norm === 'eq' || norm === 'equals') return '==';
  if (norm === '!=' || norm === '<>' || norm === 'ne' || norm === 'neq' || norm === 'notequals') return '!=';
  if (norm === '>' || norm === 'gt' || norm === 'greaterthan') return '>';
  if (norm === '>=' || norm === 'gte' || norm === 'equalgreatthan') return '>=';
  if (norm === '<' || norm === 'lt' || norm === 'lessthan') return '<';
  if (norm === '<=' || norm === 'lte' || norm === 'equallessthan') return '<=';
  if (norm === 'in') return 'in';
  if (norm === 'notin' || norm === 'not in' || norm === 'not_in') return 'notIn';
  if (norm === 'contains') return 'contains';
  if (norm === 'like') return 'like';
  return '==';
}

function parseDatasetCellFilterConditions(
  xmlFragment: string,
  defaultProp: string
): ISheetCellDatasetFilterCondition[] {
  const items: ISheetCellDatasetFilterCondition[] = [];
  for (const m of xmlFragment.matchAll(
    /<condition\b([^>]*?)(?:\/>|>([\s\S]*?)<\/condition>)/gi
  )) {
    const cAttrs = m[1];
    const cInner = m[2] ?? '';
    const prop =
      readAttr(cAttrs, 'property') ??
      readAttr(cAttrs, 'left') ??
      (cInner.match(/<left\b[^>]*>([\s\S]*?)<\/left>/i)?.[1]
        ? unescapeXmlText(cInner.match(/<left\b[^>]*>([\s\S]*?)<\/left>/i)![1]).trim()
        : undefined) ??
      defaultProp;
    if (!prop) continue;
    const idAttr = readAttr(cAttrs, 'id');
    const opRaw = readAttr(cAttrs, 'op') ?? readAttr(cAttrs, 'operation');
    const rightAttr = readAttr(cAttrs, 'value') ?? readAttr(cAttrs, 'right');
    const rightChild = cInner.match(/<(?:right|value)\b[^>]*>([\s\S]*?)<\/(?:right|value)>/i)?.[1];
    const joinRaw = (readAttr(cAttrs, 'join') ?? 'and').toLowerCase();
    const rawValStr =
      rightAttr ?? (rightChild !== undefined ? unescapeXmlText(rightChild).trim() : '');
    let parsedVal: unknown = rawValStr;
    if (
      rawValStr !== '' &&
      !/^0\d+$/.test(rawValStr) &&
      /^-?\d+(?:\.\d+)?$/.test(rawValStr)
    ) {
      parsedVal = Number(rawValStr);
    }
    items.push({
      ...(idAttr ? { id: idAttr } : {}),
      property: prop,
      operator: mapXmlOpToCellFilterOp(opRaw),
      value: parsedVal,
      join: joinRaw === 'or' ? 'or' : 'and',
    });
  }
  return items;
}

function mapZxingFormatToBarcodeFormat(raw?: string): SheetBarcodeFormat {
  const norm = (raw ?? 'CODE_128').trim().toUpperCase().replace(/[\s-]+/g, '_');
  if (norm === 'EAN_13' || norm === 'EAN13') return 'EAN13';
  if (norm === 'EAN_8' || norm === 'EAN8') return 'EAN8';
  if (norm === 'UPC_A' || norm === 'UPCA' || norm === 'UPC') return 'UPC';
  if (norm === 'CODE_39' || norm === 'CODE39') return 'CODE39';
  if (norm === 'ITF' || norm === 'ITF_14' || norm === 'ITF14') return 'ITF14';
  if (norm === 'GS1_128' || norm === 'EAN_128') return 'GS1_128';
  if (norm === 'DATA_MATRIX' || norm === 'DATAMATRIX') return 'DATAMATRIX';
  if (norm === 'PDF_417' || norm === 'PDF417') return 'PDF417';
  return 'CODE128';
}

function mapBarcodeFormatToZxing(fmt?: SheetBarcodeFormat): string {
  switch (fmt) {
    case 'EAN13':
      return 'EAN_13';
    case 'EAN8':
      return 'EAN_8';
    case 'UPC':
      return 'UPC_A';
    case 'CODE39':
      return 'CODE_39';
    case 'ITF14':
      return 'ITF_14';
    case 'GS1_128':
      return 'GS1_128';
    case 'DATAMATRIX':
      return 'DATA_MATRIX';
    case 'PDF417':
      return 'PDF_417';
    default:
      return 'CODE_128';
  }
}

function parseConditionTags(xmlFragment: string): ISheetConditionItem[] {
  const items: ISheetConditionItem[] = [];
  for (const m of xmlFragment.matchAll(
    /<condition\b([^>]*?)(?:\/>|>([\s\S]*?)<\/condition>)/gi
  )) {
    const cAttrs = m[1];
    const cInner = m[2] ?? '';
    const prop = readAttr(cAttrs, 'property');
    const leftAttr = readAttr(cAttrs, 'left');
    const opRaw = readAttr(cAttrs, 'op') ?? readAttr(cAttrs, 'operation');
    const rightAttr = readAttr(cAttrs, 'value') ?? readAttr(cAttrs, 'right');
    const rightChild = cInner.match(/<(?:right|value)\b[^>]*>([\s\S]*?)<\/(?:right|value)>/i)?.[1];
    const leftChild = cInner.match(/<left\b[^>]*>([\s\S]*?)<\/left>/i)?.[1];
    const joinRaw = (readAttr(cAttrs, 'join') ?? 'and').toLowerCase();
    const rawValStr =
      rightAttr ?? (rightChild !== undefined ? unescapeXmlText(rightChild).trim() : '');
    let parsedVal: unknown = rawValStr;
    if (rawValStr !== '' && /^-?\d+(?:\.\d+)?$/.test(rawValStr)) {
      parsedVal = Number(rawValStr);
    }
    const exprText = prop || leftAttr || (leftChild ? unescapeXmlText(leftChild).trim() : undefined);
    items.push({
      left: prop ? 'field' : exprText ? 'expr' : 'current',
      ...(exprText ? { expr: exprText } : {}),
      op: mapXmlOpToConditionOp(opRaw),
      right: parsedVal,
      join: joinRaw === 'or' ? 'or' : 'and',
    });
  }
  return items;
}

function parseCellStyleElement(styleXml: string): IStyleData | null {
  const openMatch = styleXml.match(/<cell-style\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cell-style>)/i);
  if (!openMatch) return null;
  const attrs = openMatch[1];
  const inner = openMatch[2] ?? '';
  const st: IStyleData = {};

  const fsStr = readAttr(attrs, 'font-size');
  if (fsStr && Number.isFinite(Number(fsStr))) {
    st.fs = Number(fsStr);
  }
  const ff = readAttr(attrs, 'font-family');
  if (ff) st.ff = ff;

  const fgHex = parseXmlColorToHex(readAttr(attrs, 'forecolor'));
  if (fgHex) st.cl = { rgb: fgHex };

  const bgHex = parseXmlColorToHex(readAttr(attrs, 'bgcolor'));
  if (bgHex) st.bg = { rgb: bgHex };

  if (readAttr(attrs, 'bold') === 'true') st.bl = 1;
  if (readAttr(attrs, 'italic') === 'true') st.it = 1;
  if (readAttr(attrs, 'underline') === 'true') st.ul = { s: 1 };

  const align = (readAttr(attrs, 'align') ?? '').toLowerCase();
  if (align === 'left') st.ht = 1;
  else if (align === 'center') st.ht = 2;
  else if (align === 'right') st.ht = 3;

  const valign = (readAttr(attrs, 'valign') ?? '').toLowerCase();
  if (valign === 'top') st.vt = 1;
  else if (valign === 'middle') st.vt = 2;
  else if (valign === 'bottom') st.vt = 3;

  if (readAttr(attrs, 'wrap-compute') === 'true') {
    st.tb = 3;
  }
  const fmt = readAttr(attrs, 'format');
  if (fmt) {
    st.n = { pattern: fmt };
  }

  const parseBorderEdge = (tagName: string) => {
    const bm = inner.match(new RegExp(`<${tagName}\\b([^>]*)\\/?>`, 'i'));
    if (!bm) return undefined;
    const bAttrs = bm[1];
    const bStyle = (readAttr(bAttrs, 'style') ?? 'solid').toLowerCase();
    if (bStyle === 'none') return undefined;
    const width = Number(readAttr(bAttrs, 'width') ?? 1);
    const colorHex = parseXmlColorToHex(readAttr(bAttrs, 'color')) ?? '#D8DCE6';
    const styleCode = bStyle === 'dashed' ? 2 : bStyle === 'dotted' ? 3 : width >= 2 ? 8 : 1;
    return { s: styleCode, cl: { rgb: colorHex } };
  };

  const bdL = parseBorderEdge('left-border');
  const bdR = parseBorderEdge('right-border');
  const bdT = parseBorderEdge('top-border');
  const bdB = parseBorderEdge('bottom-border');
  if (bdL || bdR || bdT || bdB) {
    st.bd = {
      ...(bdL ? { l: bdL } : {}),
      ...(bdR ? { r: bdR } : {}),
      ...(bdT ? { t: bdT } : {}),
      ...(bdB ? { b: bdB } : {}),
    };
  }

  return Object.keys(st).length > 0 ? st : null;
}

/**
 * Detects whether an XML text payload represents a standard cell-grid report template
 * (`<report>` / `<*-report>` containing `<cell>`, `<row>`, `<column>`, or `<paper>`).
 */
export function isXmlReportTemplateContent(xml: string): boolean {
  if (!xml) return false;
  const trimmed = xml.replace(/^\uFEFF/, '').trim();
  if (!trimmed.startsWith('<')) return false;
  if (/<(?:ss:)?Workbook\b/i.test(trimmed)) return false;
  return (
    ROOT_REPORT_OPEN_RE.test(trimmed) &&
    (/<cell\b/i.test(trimmed) || /<row\b/i.test(trimmed) || /<paper\b/i.test(trimmed))
  );
}

/**
 * Clean-Room Bidirectional XML Report Template Importer (`XML -> IWorkbookData + ISheetTemplateMetadata`).
 */
export function importXmlReportTemplateToWorkbook(
  rawXml: string,
  defaultName = 'Report Template'
): IXmlReportImportResult {
  const xml = String(rawXml ?? '').replace(/^\uFEFF/, '').trim();
  if (!ROOT_REPORT_OPEN_RE.test(xml)) {
    throw new Error('无效的报表 XML 模板：缺少根元素 <report>');
  }

  const sheetId = 'sheet-1';
  const cellData: Record<number, Record<number, ICellData>> = {};
  const rowData: Record<number, { h?: number; hd?: 0 | 1 } & Record<string, unknown>> = {};
  const columnData: Record<number, { w?: number; hd?: 0 | 1 }> = {};
  const mergeData: IRange[] = [];
  const styles: Record<string, IStyleData> = {};
  const styleSigMap = new Map<string, string>();
  let styleSeq = 1;

  const ensureStyleId = (st: IStyleData | null): string | undefined => {
    if (!st) return undefined;
    const sig = JSON.stringify(st);
    const hit = styleSigMap.get(sig);
    if (hit) return hit;
    const id = `s_${styleSeq++}`;
    styleSigMap.set(sig, id);
    styles[id] = st;
    return id;
  };

  const printConfig: Partial<ISheetPrintConfig> = {};
  const datasets: ISheetDatasetGroup[] = [];
  const queryParamFields: ISheetQueryParamField[] = [];
  const conditionProperties: ISheetConditionPropertyRule[] = [];
  const customGroupBuckets: Record<string, ISheetCustomGroupBucket[]> = {};
  const drillLinks: ISheetDrillLink[] = [];
  const charts: ISheetFloatingChart[] = [];

  let maxRow = 0;
  let maxCol = 0;
  let repeatHeaderMax = 0;
  let repeatFooterCount = 0;
  let paperFixedRows = 0;

  // 1. Parse `<row>` elements
  for (const rm of xml.matchAll(/<row\b([^>]*)\/?>/gi)) {
    const attrs = rm[1];
    const rowNum = Number(readAttr(attrs, 'row-number') ?? 0);
    if (!Number.isFinite(rowNum) || rowNum < 1) continue;
    const r0 = rowNum - 1;
    maxRow = Math.max(maxRow, r0);
    const heightPt = Number(readAttr(attrs, 'height') ?? 18);
    const band = readAttr(attrs, 'band')?.toLowerCase();
    const entry: { h?: number; hd?: 0 | 1 } & Record<string, unknown> = {
      h: Math.max(16, Math.round((Number.isFinite(heightPt) ? heightPt : 18) * (96 / 72))),
    };
    if (band) {
      entry.yudaoBand = band;
      if (band === 'headerrepeat') {
        repeatHeaderMax = Math.max(repeatHeaderMax, rowNum);
      } else if (band === 'footerrepeat') {
        repeatFooterCount++;
      }
    }
    rowData[r0] = entry;
  }
  if (repeatHeaderMax > 0) printConfig.repeatHeaderRow = repeatHeaderMax;
  if (repeatFooterCount > 0) printConfig.repeatFooterRows = repeatFooterCount;

  // 2. Parse `<column>` elements
  for (const cm of xml.matchAll(/<column\b([^>]*)\/?>/gi)) {
    const attrs = cm[1];
    const colNum = Number(readAttr(attrs, 'col-number') ?? 0);
    if (!Number.isFinite(colNum) || colNum < 1) continue;
    const c0 = colNum - 1;
    maxCol = Math.max(maxCol, c0);
    const widthPt = Number(readAttr(attrs, 'width') ?? 80);
    const hide = readAttr(attrs, 'hide') === 'true';
    columnData[c0] = {
      w: Math.max(24, Math.round((Number.isFinite(widthPt) ? widthPt : 80) * (96 / 72))),
      ...(hide ? { hd: 1 } : {}),
    };
  }

  // 3. Parse `<paper>`, `<header>`, `<footer>`
  const paperMatch = xml.match(/<paper\b([^>]*?)(?:\/>|>([\s\S]*?)<\/paper>)/i);
  if (paperMatch) {
    const pAttrs = paperMatch[1];
    const pType = (readAttr(pAttrs, 'type') ?? 'A4').toUpperCase();
    const orient = (readAttr(pAttrs, 'orientation') ?? 'portrait').toLowerCase();
    if (pType === 'A3') {
      printConfig.paperOrientation = 'A3_LANDSCAPE';
    } else if (orient === 'landscape') {
      printConfig.paperOrientation = 'A4_LANDSCAPE';
    } else {
      printConfig.paperOrientation = 'A4_PORTRAIT';
    }
    const pagingMode = (readAttr(pAttrs, 'paging-mode') ?? '').toLowerCase();
    const fixRowsAttr = Number(readAttr(pAttrs, 'fixrows') ?? 0);
    if (pagingMode === 'fitpage') {
      printConfig.scaleMode = 'fitSinglePage';
    } else if (pagingMode === 'fixrows') {
      printConfig.scaleMode = 'all';
      if (fixRowsAttr > 0) {
        paperFixedRows = fixRowsAttr;
        printConfig.fixedRowsPerPage = fixRowsAttr;
      }
    } else if (fixRowsAttr > 0) {
      paperFixedRows = fixRowsAttr;
      printConfig.fixedRowsPerPage = fixRowsAttr;
    }
    const bgImg = readAttr(pAttrs, 'bg-image');
    if (bgImg) {
      printConfig.backgroundImageUrl = bgImg;
      printConfig.overlayBackgroundUrl = bgImg;
    }

    const colMarginRaw = readAttr(pAttrs, 'column-margin');
    if (colMarginRaw !== undefined && Number.isFinite(Number(colMarginRaw)) && Number(colMarginRaw) >= 0) {
      printConfig.columnMarginPt = Number(colMarginRaw);
    }

    if (readAttr(pAttrs, 'column-enabled') === 'true') {
      const colCountRaw = Math.max(2, Math.min(4, Number(readAttr(pAttrs, 'column-count') ?? 2)));
      printConfig.multiColumnCount = colCountRaw as 2 | 3 | 4;
      if (paperFixedRows > 0) {
        printConfig.multiColumnRowsPerCol = paperFixedRows;
        printConfig.fixedRowsPerPage = paperFixedRows;
      }
    }
  }

  const readSlotChild = (inner: string, tagName: string): string | undefined => {
    const m = inner.match(new RegExp(`<${tagName}\\b[^>]*>([\\s\\S]*?)<\\/${tagName}>`, 'i'));
    return m ? unescapeXmlText(m[1]).trim() : undefined;
  };

  const headerMatch = xml.match(/<header\b([^>]*?)(?:\/>|>([\s\S]*?)<\/header>)/i);
  if (headerMatch) {
    const hAttrs = headerMatch[1];
    const hInner = headerMatch[2] ?? '';
    const hLeft = readAttr(hAttrs, 'left') ?? readSlotChild(hInner, 'left');
    const hCenter = readAttr(hAttrs, 'center') ?? readSlotChild(hInner, 'center');
    const hRight = readAttr(hAttrs, 'right') ?? readSlotChild(hInner, 'right');
    if (hLeft) printConfig.headerLeft = hLeft;
    if (hCenter) printConfig.headerCenter = hCenter;
    if (hRight) printConfig.headerRight = hRight;
    const title = hCenter || hLeft || hRight;
    if (title) printConfig.headerTitle = title;
  }

  const footerMatch = xml.match(/<footer\b([^>]*?)(?:\/>|>([\s\S]*?)<\/footer>)/i);
  if (footerMatch) {
    const fAttrs = footerMatch[1];
    const fInner = footerMatch[2] ?? '';
    const fLeft = readAttr(fAttrs, 'left') ?? readSlotChild(fInner, 'left') ?? '';
    const fCenter = readAttr(fAttrs, 'center') ?? readSlotChild(fInner, 'center') ?? '';
    const fRight = readAttr(fAttrs, 'right') ?? readSlotChild(fInner, 'right') ?? '';
    if (fLeft) printConfig.footerLeft = fLeft;
    if (fCenter) printConfig.footerCenter = fCenter;
    if (fRight) printConfig.footerRight = fRight;
    if (fLeft || fCenter || fRight) {
      printConfig.showPageFooter = true;
      printConfig.showPageNumbers = true;
      printConfig.pageNumberAlign = fCenter ? 'center' : fLeft && !fRight ? 'left' : 'right';
    }
  }

  // 4. Parse `<datasource>` -> `<dataset>` -> `<field>`
  for (const dsBlock of xml.matchAll(/<datasource\b[^>]*>([\s\S]*?)<\/datasource>/gi)) {
    const dsBody = dsBlock[1];
    for (const dsm of dsBody.matchAll(/<dataset\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dataset>)/gi)) {
      const dAttrs = dsm[1];
      const dInner = dsm[2] ?? '';
      const dsName = readAttr(dAttrs, 'name');
      if (!dsName) continue;
      const fields: ISheetDatasetField[] = [];
      for (const fm of dInner.matchAll(/<field\b([^>]*)\/?>/gi)) {
        const fName = readAttr(fm[1], 'name');
        if (fName) {
          fields.push({
            key: `#${dsName}.${fName}`,
            label: readAttr(fm[1], 'label') || fName,
            isListField: true,
          });
        }
      }
      datasets.push({
        id: dsName,
        name: readAttr(dAttrs, 'label') || dsName,
        isList: true,
        fields,
      });
    }
  }

  // 5. Parse `<search-form>` inputs -> `queryParamFields`
  const searchFormMatch = xml.match(/<search-form\b[^>]*>([\s\S]*?)<\/search-form>/i);
  if (searchFormMatch) {
    const sfBody = searchFormMatch[1];
    for (const im of sfBody.matchAll(
      /<input-(text|select|datetime|date|number|checkbox|radio)\b([^>]*?)(?:\/>|>([\s\S]*?)<\/input-\1>)/gi
    )) {
      const kind = im[1].toLowerCase();
      const iAttrs = im[2];
      const iInner = im[3] ?? '';
      const name = readAttr(iAttrs, 'bind-parameter') ?? readAttr(iAttrs, 'name');
      if (!name) continue;
      const label = readAttr(iAttrs, 'label') ?? name;
      const defVal = readAttr(iAttrs, 'default-value');
      const options: Array<{ label: string; value: string }> = [];
      for (const om of iInner.matchAll(/<option\b([^>]*)\/?>/gi)) {
        const oLbl = readAttr(om[1], 'label') ?? '';
        const oVal = readAttr(om[1], 'value') ?? oLbl;
        if (oVal || oLbl) options.push({ label: oLbl || oVal, value: oVal });
      }
      queryParamFields.push({
        name,
        label,
        widget:
          kind === 'select' || kind === 'radio'
            ? 'select'
            : kind === 'checkbox'
              ? 'multiSelect'
              : kind === 'datetime' || kind === 'date'
                ? 'date'
                : kind === 'number'
                  ? 'number'
                  : 'text',
        ...(defVal !== undefined ? { defaultValue: defVal } : {}),
        ...(options.length > 0 ? { options } : {}),
        ...(readAttr(iAttrs, 'dict-code') ? { dictCode: readAttr(iAttrs, 'dict-code') } : {}),
      });
    }
  }

  // 6. Parse `<cell>` elements
  for (const cellMatch of xml.matchAll(/<cell\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cell>)/gi)) {
    const cAttrs = cellMatch[1];
    const cInner = cellMatch[2] ?? '';
    const cellName = readAttr(cAttrs, 'name');
    if (!cellName) continue;
    const coords = a1ToCellCoords(cellName);
    if (!coords) continue;
    const { row: r0, col: c0 } = coords;

    const rowSpan = Math.max(1, Number(readAttr(cAttrs, 'row-span') ?? 1));
    const colSpan = Math.max(1, Number(readAttr(cAttrs, 'col-span') ?? 1));
    if (rowSpan > 1 || colSpan > 1) {
      mergeData.push({
        startRow: r0,
        endRow: r0 + rowSpan - 1,
        startColumn: c0,
        endColumn: c0 + colSpan - 1,
      });
    }
    maxRow = Math.max(maxRow, r0 + rowSpan - 1);
    maxCol = Math.max(maxCol, c0 + colSpan - 1);

    const yudaoMeta: ISheetCellYudaoMeta = {};
    const expandRaw = (readAttr(cAttrs, 'expand') ?? '').toLowerCase();
    if (expandRaw === 'down') yudaoMeta.expand = 'v';
    else if (expandRaw === 'right') yudaoMeta.expand = 'h';
    else if (expandRaw === 'none') yudaoMeta.expand = 'none';

    const leftCell = readAttr(cAttrs, 'left-cell');
    if (leftCell) yudaoMeta.leftParentCell = leftCell;
    const topCell = readAttr(cAttrs, 'top-cell');
    if (topCell) yudaoMeta.topParentCell = topCell;

    if (readAttr(cAttrs, 'fill-blank-rows') === 'true') {
      const mult = Number(readAttr(cAttrs, 'multiple') ?? paperFixedRows ?? 0);
      yudaoMeta.padBlankRowsToMultipleOf = mult > 1 ? mult : 10;
    }

    const linkUrl = readAttr(cAttrs, 'link-url');
    if (linkUrl) {
      const linkParams: ISheetDrillLinkParam[] = [];
      for (const lpm of cInner.matchAll(
        /<link-parameter\b([^>]*?)(?:\/>|>([\s\S]*?)<\/link-parameter>)/gi
      )) {
        const pName = readAttr(lpm[1], 'name');
        const pValAttr = readAttr(lpm[1], 'value');
        const pValInner = lpm[2]?.match(/<value[^>]*>([\s\S]*?)<\/value>/i)?.[1];
        const pVal = pValAttr ?? (pValInner ? unescapeXmlText(pValInner).trim() : '');
        if (pName) linkParams.push({ name: pName, valueExpr: pVal });
      }
      const linkTarget = readAttr(cAttrs, 'link-target-window');
      const linkObj: ISheetDrillLink = {
        id: `link_${cellName}`,
        rangeOrCell: cellName,
        linkType: 'url',
        url: linkUrl,
        targetWindow: linkTarget === '_self' ? '_self' : '_blank',
        params: linkParams,
      };
      drillLinks.push(linkObj);
      yudaoMeta.drillLink = linkObj;
      yudaoMeta.drillDown = {
        mode: 'url',
        target: linkUrl,
        ...(linkParams[0]?.name ? { paramName: linkParams[0].name } : {}),
      };
    }

    const cell: ICellData = {};
    const parsedStyle = parseCellStyleElement(cInner);
    const styleId = ensureStyleId(parsedStyle);
    if (styleId) cell.s = styleId;

    const simpleMatch = cInner.match(/<simple-value\b[^>]*>([\s\S]*?)<\/simple-value>/i);
    const dsValMatch = cInner.match(
      /<dataset-value\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dataset-value>)/i
    );
    const exprValMatch = cInner.match(/<expression-value\b[^>]*>([\s\S]*?)<\/expression-value>/i);
    const slashValMatch = cInner.match(/<slash-value\b[^>]*>([\s\S]*?)<\/slash-value>/i);
    const zxingValMatch = cInner.match(
      /<zxing-value\b([^>]*?)(?:\/>|>([\s\S]*?)<\/zxing-value>)/i
    );
    const imgValMatch = cInner.match(
      /<image-value\b([^>]*?)(?:\/>|>([\s\S]*?)<\/image-value>)/i
    );
    const chartValMatch = cInner.match(
      /<chart-value\b([^>]*?)(?:\/>|>([\s\S]*?)<\/chart-value>)/i
    );

    if (dsValMatch) {
      const dvAttrs = dsValMatch[1];
      const dvInner = dsValMatch[2] ?? '';
      const dsName = readAttr(dvAttrs, 'dataset-name') ?? 'data';
      const prop = readAttr(dvAttrs, 'property') ?? 'value';
      const agg = (readAttr(dvAttrs, 'aggregate') ?? 'select').toLowerCase();
      const orderRaw = (readAttr(dvAttrs, 'order') ?? '').toLowerCase();
      if (orderRaw === 'asc' || orderRaw === 'desc') {
        yudaoMeta.sortOrder = orderRaw;
      }

      const dvDirectInner = dvInner
        .replace(/<group-item\b[\s\S]*?<\/group-item>/gi, '')
        .replace(/<group-item\b[^>]*\/>/gi, '');
      const parsedCellFilters = parseDatasetCellFilterConditions(dvDirectInner, prop);
      if (parsedCellFilters.length > 0) {
        yudaoMeta.cellFilterConditions = parsedCellFilters;
      }

      if (agg === 'customgroup') {
        const bucketKey = `${dsName}.${prop}`;
        const buckets: ISheetCustomGroupBucket[] = [];
        for (const gim of dvInner.matchAll(
          /<group-item\b([^>]*?)(?:\/>|>([\s\S]*?)<\/group-item>)/gi
        )) {
          const gName = readAttr(gim[1], 'name') ?? '分组';
          const conds = parseConditionTags(gim[2] ?? '');
          buckets.push({ label: gName, conditions: conds });
        }
        if (buckets.length > 0) {
          customGroupBuckets[bucketKey] = buckets;
          yudaoMeta.customGroupBuckets = buckets;
          yudaoMeta.customGroupSourceField = prop;
        }
        yudaoMeta.group = true;
        cell.v = `#{${dsName}.group(${prop})}`;
        cell.t = CellValueType.STRING;
      } else if (agg === 'group') {
        yudaoMeta.group = true;
        cell.v = `#{${dsName}.group(${prop})}`;
        cell.t = CellValueType.STRING;
      } else if (agg === 'sum' || agg === 'count' || agg === 'max' || agg === 'min' || agg === 'avg') {
        cell.v = `#{${dsName}.${agg}(${prop})}`;
        cell.t = CellValueType.STRING;
      } else {
        cell.v = `#{${dsName}.${prop}}`;
        cell.t = CellValueType.STRING;
      }

      let dsEntry = datasets.find((d) => d.id === dsName);
      if (!dsEntry) {
        dsEntry = { id: dsName, name: dsName, isList: true, fields: [] };
        datasets.push(dsEntry);
      }
      const fieldKey = `#${dsName}.${prop}`;
      if (!dsEntry.fields.some((f: ISheetDatasetField) => f.key === fieldKey || f.key === prop)) {
        dsEntry.fields.push({ key: fieldKey, label: prop, isListField: true });
      }
    } else if (exprValMatch) {
      const exprText = unescapeXmlText(exprValMatch[1]).trim();
      const fStr = exprText.startsWith('=') ? exprText : `=${exprText}`;
      cell.f = fStr;
      cell.v = fStr;
      cell.t = CellValueType.STRING;
    } else if (slashValMatch) {
      const sBody = slashValMatch[1];
      const slashes: string[] = [];
      for (const sm of sBody.matchAll(/<slash\b([^>]*)\/?>/gi)) {
        const txt = readAttr(sm[1], 'text');
        if (txt !== undefined) slashes.push(txt);
      }
      const diagText = slashes.join(' | ');
      yudaoMeta.diagonal = {
        type: slashes.length >= 3 ? 'double' : 'single',
        text: diagText,
      };
      cell.v = diagText;
      cell.t = CellValueType.STRING;
    } else if (zxingValMatch) {
      const zAttrs = zxingValMatch[1];
      const zInner = zxingValMatch[2] ?? '';
      const category = (readAttr(zAttrs, 'category') ?? '').toLowerCase();
      const fmtRaw = (readAttr(zAttrs, 'format') ?? 'CODE_128').toUpperCase();
      const source = (readAttr(zAttrs, 'source') ?? 'text').toLowerCase();
      const codeDisplay = readAttr(zAttrs, 'code-display');
      const isQr = category === 'qrcode' || fmtRaw === 'QR_CODE' || fmtRaw === 'QRCODE';
      yudaoMeta.renderType = isQr ? 'qrcode' : 'barcode';
      if (!isQr) {
        yudaoMeta.barcodeFormat = mapZxingFormatToBarcodeFormat(fmtRaw);
        if (codeDisplay !== undefined) {
          yudaoMeta.showBarcodeText = codeDisplay !== 'false';
        }
      }
      const dataTag =
        zInner.match(/<(?:data|text)\b[^>]*>([\s\S]*?)<\/(?:data|text)>/i)?.[1] ??
        zInner.match(/<expression\b[^>]*>([\s\S]*?)<\/expression>/i)?.[1] ??
        '';
      const valText = unescapeXmlText(dataTag).trim();
      if (source === 'expression' && valText) {
        cell.f = valText.startsWith('=') ? valText : `=${valText}`;
        cell.v = cell.f;
      } else {
        cell.v = valText;
      }
      cell.t = CellValueType.STRING;
    } else if (imgValMatch) {
      const iAttrs = imgValMatch[1];
      const iInner = imgValMatch[2] ?? '';
      const source = (readAttr(iAttrs, 'source') ?? 'text').toLowerCase();
      yudaoMeta.renderType = 'image';
      const rawTag =
        iInner.match(/<(?:text|value|path)\b[^>]*>([\s\S]*?)<\/(?:text|value|path)>/i)?.[1] ??
        iInner.match(/<expression\b[^>]*>([\s\S]*?)<\/expression>/i)?.[1] ??
        '';
      let imgVal = unescapeXmlText(rawTag).trim();
      if (
        imgVal &&
        !imgVal.startsWith('http://') &&
        !imgVal.startsWith('https://') &&
        !imgVal.startsWith('data:') &&
        !imgVal.startsWith('/') &&
        !imgVal.startsWith('#{') &&
        !imgVal.startsWith('${') &&
        /^[A-Za-z0-9+/=\s]{24,}$/.test(imgVal)
      ) {
        imgVal = `data:image/png;base64,${imgVal.replace(/\s+/g, '')}`;
      }
      if (source === 'expression' && imgVal && !imgVal.startsWith('data:')) {
        cell.f = imgVal.startsWith('=') ? imgVal : `=${imgVal}`;
        cell.v = cell.f;
      } else {
        cell.v = imgVal;
      }
      cell.t = CellValueType.STRING;
    } else if (chartValMatch) {
      const chInner = chartValMatch[2] ?? '';
      const dsTagMatch = chInner.match(/<dataset\b([^>]*)\/?>/i);
      const rawChartType = (
        (dsTagMatch ? readAttr(dsTagMatch[1], 'type') : undefined) ??
        readAttr(chartValMatch[1], 'type') ??
        'bar'
      ).toLowerCase();
      const chartType = rawChartType.includes('line')
        ? 'line'
        : rawChartType.includes('pie')
          ? 'pie'
          : rawChartType.includes('doughnut') || rawChartType.includes('donut')
            ? 'doughnut'
            : rawChartType.includes('radar')
              ? 'radar'
              : rawChartType.includes('scatter')
                ? 'scatter'
                : rawChartType.includes('area')
                  ? 'area'
                  : 'bar';
      const dsName = dsTagMatch ? readAttr(dsTagMatch[1], 'dataset-name') : undefined;
      const catProp = dsTagMatch ? readAttr(dsTagMatch[1], 'category-property') : undefined;
      const valProp = dsTagMatch
        ? readAttr(dsTagMatch[1], 'series-property') ?? readAttr(dsTagMatch[1], 'value-property')
        : undefined;
      charts.push({
        id: `chart_${cellName}`,
        sheetId,
        chartType,
        title: (dsTagMatch ? readAttr(dsTagMatch[1], 'series-text') : undefined) || `${cellName} 图表`,
        categoryRange: dsName && catProp ? `${dsName}.${catProp}` : `${cellName}:${cellName}`,
        valueRange: dsName && valProp ? `${dsName}.${valProp}` : `${cellName}:${cellName}`,
        left: c0 * 96,
        top: r0 * 24,
        width: 360,
        height: 220,
      });
      cell.v = `[Chart:${chartType}]`;
      cell.t = CellValueType.STRING;
    } else if (simpleMatch) {
      const textVal = unescapeXmlText(simpleMatch[1]);
      const asNum = textVal.trim() !== '' ? Number(textVal) : Number.NaN;
      if (
        textVal.trim() !== '' &&
        Number.isFinite(asNum) &&
        !/^0\d+$/.test(textVal.trim())
      ) {
        cell.v = asNum;
        cell.t = CellValueType.NUMBER;
      } else {
        cell.v = textVal;
        cell.t = CellValueType.STRING;
      }
    }

    // 6h. `<condition-property-item>` (including legacy `beofore` spelling)
    for (const cpm of cInner.matchAll(
      /<condition-property-item\b([^>]*?)(?:\/>|>([\s\S]*?)<\/condition-property-item>)/gi
    )) {
      const cpAttrs = cpm[1];
      const cpInner = cpm[2] ?? '';
      const cpName = readAttr(cpAttrs, 'name') ?? `${cellName}_cond`;
      const rhRaw = readAttr(cpAttrs, 'row-height');
      const cwRaw = readAttr(cpAttrs, 'col-width');
      const newValAttr = readAttr(cpAttrs, 'new-value');
      const pagingObjMatch = cpInner.match(/<paging\b([^>]*)\/?>/i);
      const pagingPos = (
        readAttr(cpAttrs, 'paging-position') ??
        (pagingObjMatch ? readAttr(pagingObjMatch[1], 'position') : undefined) ??
        ''
      ).toLowerCase();
      const pagingLineRaw =
        readAttr(cpAttrs, 'paging-line') ??
        (pagingObjMatch ? readAttr(pagingObjMatch[1], 'line') : undefined);
      const cpStyle = parseCellStyleElement(cpInner);
      const conds = parseConditionTags(cpInner);

      const rule: ISheetConditionPropertyRule = {
        id: `cprop_${cellName}_${conditionProperties.length + 1}`,
        name: cpName,
        scopeRange: cellName,
        conditions: conds,
      };
      if (rhRaw !== undefined && Number.isFinite(Number(rhRaw))) {
        rule.rowHeight = Number(rhRaw);
      }
      if (cwRaw !== undefined && Number.isFinite(Number(cwRaw))) {
        rule.colWidth = Number(cwRaw);
      }
      if (newValAttr !== undefined) {
        rule.newValue = newValAttr;
      }
      if (pagingPos === 'before' || pagingPos === 'beofore') {
        rule.paging = {
          position: 'before',
          ...(pagingLineRaw !== undefined && Number.isFinite(Number(pagingLineRaw))
            ? { lineCount: Number(pagingLineRaw) }
            : {}),
        };
      } else if (pagingPos === 'after') {
        rule.paging = {
          position: 'after',
          ...(pagingLineRaw !== undefined && Number.isFinite(Number(pagingLineRaw))
            ? { lineCount: Number(pagingLineRaw) }
            : {}),
        };
      }
      const cpLinkUrl = readAttr(cpAttrs, 'link-url');
      if (cpLinkUrl) rule.linkUrl = cpLinkUrl;
      if (cpStyle) {
        const cStyle: ISheetConditionCellStyle = {};
        if (cpStyle.cl?.rgb) cStyle.fg = cpStyle.cl.rgb;
        if (cpStyle.bg?.rgb) cStyle.bg = cpStyle.bg.rgb;
        if (cpStyle.bl === 1) cStyle.bold = true;
        if (cpStyle.it === 1) cStyle.italic = true;
        if (cpStyle.fs) cStyle.fontSize = cpStyle.fs;
        if (cpStyle.ht === 1) cStyle.align = 'left';
        else if (cpStyle.ht === 2) cStyle.align = 'center';
        else if (cpStyle.ht === 3) cStyle.align = 'right';
        if (cpStyle.n?.pattern) cStyle.numfmt = cpStyle.n.pattern;
        if (Object.keys(cStyle).length > 0) rule.cellStyle = cStyle;
      }
      conditionProperties.push(rule);
    }

    if (Object.keys(yudaoMeta).length > 0) {
      cell.custom = { yudaoMeta };
    }

    if (cell.v !== undefined || cell.f !== undefined || cell.s !== undefined || cell.custom) {
      if (!cellData[r0]) cellData[r0] = {};
      cellData[r0][c0] = cell;
    }
  }

  const metadata: ISheetTemplateMetadata = {
    placeholderSyntax: 'hash',
    ...(datasets.length > 0 ? { datasets } : {}),
    ...(Object.keys(printConfig).length > 0 ? { printConfig } : {}),
    ...(queryParamFields.length > 0 ? { queryParamFields } : {}),
    ...(conditionProperties.length > 0 ? { conditionProperties } : {}),
    ...(Object.keys(customGroupBuckets).length > 0 ? { customGroupBuckets } : {}),
    ...(drillLinks.length > 0 ? { drillLinks } : {}),
    ...(charts.length > 0 ? { charts } : {}),
  };

  const workbookData: IWorkbookData = {
    id: `wb-${generateRandomId(6)}`,
    name: defaultName,
    appVersion: '1.6.204',
    locale: LocaleType.ZH_CN,
    styles,
    sheetOrder: [sheetId],
    sheets: {
      [sheetId]: {
        id: sheetId,
        name: defaultName,
        cellData,
        ...(mergeData.length > 0 ? { mergeData } : {}),
        ...(Object.keys(rowData).length > 0 ? { rowData: rowData as IWorksheetData['rowData'] } : {}),
        ...(Object.keys(columnData).length > 0 ? { columnData } : {}),
        rowCount: Math.max(50, maxRow + 20),
        columnCount: Math.max(26, maxCol + 6),
      } as IWorksheetData,
    },
    resources: [
      {
        name: TEMPLATE_METADATA_RESOURCE_NAME,
        data: JSON.stringify(metadata),
      },
    ],
  };

  (workbookData as unknown as Record<string, unknown>).__templateMetadata = metadata;

  return { workbookData, metadata };
}

function serializeStyleToXml(st?: Nullable<IStyleData>): string {
  if (!st) return '';
  const attrs: string[] = [];
  if (st.fs) attrs.push(`font-size="${st.fs}"`);
  if (st.ff) attrs.push(`font-family="${escapeXml(st.ff)}"`);
  const fgCsv = hexToXmlRgbCsv(st.cl?.rgb);
  if (fgCsv) attrs.push(`forecolor="${fgCsv}"`);
  const bgCsv = hexToXmlRgbCsv(st.bg?.rgb);
  if (bgCsv) attrs.push(`bgcolor="${bgCsv}"`);
  if (st.bl === 1) attrs.push('bold="true"');
  if (st.it === 1) attrs.push('italic="true"');
  if (st.ul?.s === 1) attrs.push('underline="true"');
  if (st.ht === 1) attrs.push('align="left"');
  else if (st.ht === 2) attrs.push('align="center"');
  else if (st.ht === 3) attrs.push('align="right"');
  if (st.vt === 1) attrs.push('valign="top"');
  else if (st.vt === 2) attrs.push('valign="middle"');
  else if (st.vt === 3) attrs.push('valign="bottom"');
  if (st.tb === 3) attrs.push('wrap-compute="true"');
  if (st.n?.pattern) attrs.push(`format="${escapeXml(st.n.pattern)}"`);

  const borderTags: string[] = [];
  const pushEdge = (tag: string, edge?: Nullable<{ s?: number; cl?: { rgb?: Nullable<string> } }>) => {
    if (!edge || edge.s === 0) return;
    const width = edge.s && edge.s >= 8 ? 2 : 1;
    const style = edge.s === 2 ? 'dashed' : edge.s === 3 ? 'dotted' : 'solid';
    const rgb = hexToXmlRgbCsv(edge.cl?.rgb) ?? '216,220,230';
    borderTags.push(`<${tag} width="${width}" style="${style}" color="${rgb}"/>`);
  };
  pushEdge('left-border', st.bd?.l);
  pushEdge('right-border', st.bd?.r);
  pushEdge('top-border', st.bd?.t);
  pushEdge('bottom-border', st.bd?.b);

  if (attrs.length === 0 && borderTags.length === 0) return '';
  const attrPart = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
  return borderTags.length > 0
    ? `<cell-style${attrPart}>${borderTags.join('')}</cell-style>`
    : `<cell-style${attrPart}/>`;
}

/**
 * Clean-Room Bidirectional XML Report Template Exporter (`IWorkbookData + ISheetTemplateMetadata -> XML`).
 */
export function exportWorkbookToXmlReportTemplate(
  workbook: IWorkbookData,
  explicitMetadata?: ISheetTemplateMetadata
): string {
  let metadata: ISheetTemplateMetadata =
    explicitMetadata ??
    ((workbook as unknown as Record<string, unknown>).__templateMetadata as
      | ISheetTemplateMetadata
      | undefined) ??
    {};
  if (!explicitMetadata && Object.keys(metadata).length === 0 && Array.isArray(workbook.resources)) {
    const res = workbook.resources.find((r) => r.name === TEMPLATE_METADATA_RESOURCE_NAME);
    if (res?.data) {
      try {
        metadata = JSON.parse(res.data) as ISheetTemplateMetadata;
      } catch {
        // ignore invalid resource JSON
      }
    }
  }

  const firstSheetId = workbook.sheetOrder?.[0] ?? Object.keys(workbook.sheets ?? {})[0];
  const sheet: Partial<IWorksheetData> =
    (firstSheetId ? workbook.sheets?.[firstSheetId] : undefined) ?? {};
  const cells = sheet.cellData ?? {};
  const merges = sheet.mergeData ?? [];
  const stylesMap = workbook.styles ?? {};
  const pCfg: Partial<ISheetPrintConfig> = metadata.printConfig ?? {};

  const mergeMaster = new Map<string, { rowSpan: number; colSpan: number }>();
  const mergeCovered = new Set<string>();
  for (const m of merges) {
    const rs = Math.max(1, m.endRow - m.startRow + 1);
    const cs = Math.max(1, m.endColumn - m.startColumn + 1);
    if (rs === 1 && cs === 1) continue;
    mergeMaster.set(`${m.startRow}:${m.startColumn}`, { rowSpan: rs, colSpan: cs });
    for (let r = m.startRow; r <= m.endRow; r++) {
      for (let c = m.startColumn; c <= m.endColumn; c++) {
        if (r !== m.startRow || c !== m.startColumn) {
          mergeCovered.add(`${r}:${c}`);
        }
      }
    }
  }

  let maxR = 0;
  let maxC = 0;
  for (const [rk, rowObj] of Object.entries(cells)) {
    const r = Number(rk);
    if (Number.isNaN(r) || !rowObj) continue;
    maxR = Math.max(maxR, r);
    for (const ck of Object.keys(rowObj)) {
      const c = Number(ck);
      if (!Number.isNaN(c)) maxC = Math.max(maxC, c);
    }
  }
  for (const m of merges) {
    maxR = Math.max(maxR, m.endRow);
    maxC = Math.max(maxC, m.endColumn);
  }
  for (const rk of Object.keys(sheet.rowData ?? {})) {
    const r = Number(rk);
    if (!Number.isNaN(r)) maxR = Math.max(maxR, r);
  }
  for (const ck of Object.keys(sheet.columnData ?? {})) {
    const c = Number(ck);
    if (!Number.isNaN(c)) maxC = Math.max(maxC, c);
  }

  const lines: string[] = ['<?xml version="1.0" encoding="UTF-8"?>', '<report>'];

  const condPropsByCell = new Map<string, ISheetConditionPropertyRule[]>();
  for (const cp of metadata.conditionProperties ?? []) {
    const key = (cp.scopeRange ?? '').toUpperCase();
    if (!key) continue;
    const list = condPropsByCell.get(key) ?? [];
    list.push(cp);
    condPropsByCell.set(key, list);
  }
  const drillByCell = new Map<string, ISheetDrillLink>();
  for (const dl of metadata.drillLinks ?? []) {
    if (dl.rangeOrCell && !dl.rangeOrCell.includes(':')) {
      drillByCell.set(dl.rangeOrCell.toUpperCase(), dl);
    }
  }

  // 1. Emit `<cell>` elements
  for (let r = 0; r <= maxR; r++) {
    for (let c = 0; c <= maxC; c++) {
      if (mergeCovered.has(`${r}:${c}`)) continue;
      const cell = cells[r]?.[c];
      const span = mergeMaster.get(`${r}:${c}`);
      const a1 = cellCoordsToA1(r, c);
      const cellConds = condPropsByCell.get(a1) ?? [];
      if (!cell && !span && cellConds.length === 0) continue;

      const meta = getCellYudaoMeta(cell);
      const cellAttrs: string[] = [`name="${a1}"`];
      if (meta?.expand === 'v') cellAttrs.push('expand="Down"');
      else if (meta?.expand === 'h') cellAttrs.push('expand="Right"');
      else cellAttrs.push('expand="None"');

      if (meta?.leftParentCell) cellAttrs.push(`left-cell="${escapeXml(meta.leftParentCell)}"`);
      if (meta?.topParentCell) cellAttrs.push(`top-cell="${escapeXml(meta.topParentCell)}"`);
      if (span && span.rowSpan > 1) cellAttrs.push(`row-span="${span.rowSpan}"`);
      if (span && span.colSpan > 1) cellAttrs.push(`col-span="${span.colSpan}"`);

      if (meta?.padBlankRowsToMultipleOf && meta.padBlankRowsToMultipleOf > 0) {
        cellAttrs.push('fill-blank-rows="true"');
        cellAttrs.push(`multiple="${meta.padBlankRowsToMultipleOf}"`);
      }

      const dLink = drillByCell.get(a1) ?? meta?.drillLink;
      const effectiveLinkUrl = dLink?.url ?? meta?.drillDown?.target;
      if (effectiveLinkUrl) {
        cellAttrs.push(`link-url="${escapeXml(effectiveLinkUrl)}"`);
        cellAttrs.push(
          `link-target-window="${dLink?.targetWindow === '_self' ? '_self' : '_blank'}"`
        );
      }

      const children: string[] = [];
      const stObj =
        typeof cell?.s === 'string' ? stylesMap[cell.s] : (cell?.s as Nullable<IStyleData>);
      const styleXml = serializeStyleToXml(stObj);
      if (styleXml) children.push(styleXml);

      if (dLink?.params && dLink.params.length > 0) {
        for (const p of dLink.params) {
          children.push(
            `<link-parameter name="${escapeXml(p.name)}"><value><![CDATA[${p.valueExpr}]]></value></link-parameter>`
          );
        }
      }

      const rawV = cell?.v != null ? String(cell.v) : '';
      const dsTokenMatch = rawV.match(
        /^\s*(?:#|\$)\{#?([\p{L}\p{N}_-]+)\.(?:(group|groupRight|select|sum|count|max|min|avg|average)\(\s*([^)]*?)\s*\)|([\p{L}\p{N}_.-]+))\}\s*$/iu
      );

      if (meta?.diagonal) {
        const parts = meta.diagonal.text.split('|').map((s) => s.trim());
        const slashTags = parts.map((p) => `<slash text="${escapeXml(p)}"/>`).join('');
        children.push(`<slash-value>${slashTags}</slash-value>`);
      } else if (meta?.renderType === 'qrcode' || meta?.renderType === 'barcode') {
        const isQr = meta.renderType === 'qrcode';
        const fmt = isQr ? 'QR_CODE' : mapBarcodeFormatToZxing(meta.barcodeFormat);
        const isExpr = Boolean(cell?.f);
        const zAttrs = [
          `category="${isQr ? 'qrcode' : 'barcode'}"`,
          `format="${fmt}"`,
          `source="${isExpr ? 'expression' : 'text'}"`,
          `code-display="${meta.showBarcodeText === false ? 'false' : 'true'}"`,
        ];
        const payloadText = isExpr ? String(cell?.f ?? '').replace(/^=/, '') : rawV;
        const innerTag = isExpr ? 'expression' : 'data';
        children.push(
          `<zxing-value ${zAttrs.join(' ')}><${innerTag}><![CDATA[${payloadText}]]></${innerTag}></zxing-value>`
        );
      } else if (meta?.renderType === 'image') {
        const isExpr = Boolean(cell?.f);
        const payloadText = isExpr ? String(cell?.f ?? '').replace(/^=/, '') : rawV;
        const innerTag = isExpr ? 'expression' : 'text';
        children.push(
          `<image-value source="${isExpr ? 'expression' : 'text'}"><${innerTag}><![CDATA[${payloadText}]]></${innerTag}></image-value>`
        );
      } else if (dsTokenMatch) {
        const dsCode = dsTokenMatch[1];
        const rawFnAgg = dsTokenMatch[2]?.toLowerCase();
        const fnAgg =
          rawFnAgg === 'average'
            ? 'avg'
            : rawFnAgg === 'groupright'
              ? 'group'
              : rawFnAgg === 'select'
                ? 'select'
                : rawFnAgg;
        const prop = (dsTokenMatch[3] ?? dsTokenMatch[4]).trim();
        const bucketKey = `${dsCode}.${prop}`;
        const buckets = meta?.customGroupBuckets ?? metadata.customGroupBuckets?.[bucketKey];
        const aggAttr =
          (fnAgg === 'group' || meta?.group) && buckets && buckets.length > 0
            ? 'customgroup'
            : fnAgg || (meta?.group ? 'group' : 'select');
        const dvAttrs = [
          `dataset-name="${escapeXml(dsCode)}"`,
          `aggregate="${aggAttr}"`,
          `property="${escapeXml(prop)}"`,
        ];
        if (meta?.sortOrder && meta.sortOrder !== 'none') {
          dvAttrs.push(`order="${meta.sortOrder}"`);
        }
        const giXml =
          aggAttr === 'customgroup' && buckets && buckets.length > 0
            ? buckets
                .map((b) => {
                  const cTags = (b.conditions ?? [])
                    .map(
                      (ci) =>
                        `<condition property="${escapeXml(ci.expr ?? prop)}" op="${escapeXml(mapConditionOpToXml(ci.op))}" value="${escapeXml(ci.right ?? '')}" join="${ci.join ?? 'and'}"/>`
                    )
                    .join('');
                  return `<group-item name="${escapeXml(b.label)}">${cTags}</group-item>`;
                })
                .join('')
            : '';
        const filterCondXml = (meta?.cellFilterConditions ?? [])
          .filter((fc) => Boolean(fc && fc.property))
          .map(
            (fc) =>
              `<condition${fc.id ? ` id="${escapeXml(fc.id)}"` : ''} property="${escapeXml(fc.property)}" op="${escapeXml(fc.operator)}" value="${escapeXml(fc.value ?? '')}" join="${fc.join ?? 'and'}"/>`
          )
          .join('');
        const dvInnerXml = `${giXml}${filterCondXml}`;
        if (dvInnerXml) {
          children.push(`<dataset-value ${dvAttrs.join(' ')}>${dvInnerXml}</dataset-value>`);
        } else {
          children.push(`<dataset-value ${dvAttrs.join(' ')}/>`);
        }
      } else if (cell?.f) {
        const exprBody = cell.f.replace(/^=/, '');
        children.push(`<expression-value><![CDATA[${exprBody}]]></expression-value>`);
      } else if (cell?.v !== undefined && cell?.v !== null && rawV !== '') {
        children.push(`<simple-value><![CDATA[${rawV}]]></simple-value>`);
      }

      for (const cp of cellConds) {
        const cpAttrs: string[] = [`name="${escapeXml(cp.name || cp.id)}"`];
        if (cp.rowHeight !== undefined) cpAttrs.push(`row-height="${cp.rowHeight}"`);
        if (cp.colWidth !== undefined) cpAttrs.push(`col-width="${cp.colWidth}"`);
        if (cp.newValue !== undefined) cpAttrs.push(`new-value="${escapeXml(cp.newValue)}"`);
        if (cp.paging?.position === 'before' || cp.paging?.position === 'after') {
          cpAttrs.push(`paging-position="${cp.paging.position}"`);
          if (cp.paging.lineCount !== undefined) {
            cpAttrs.push(`paging-line="${cp.paging.lineCount}"`);
          }
        }
        if (cp.linkUrl) cpAttrs.push(`link-url="${escapeXml(cp.linkUrl)}"`);
        const cpStyleObj: IStyleData = {};
        if (cp.cellStyle?.fg) cpStyleObj.cl = { rgb: cp.cellStyle.fg };
        if (cp.cellStyle?.bg) cpStyleObj.bg = { rgb: cp.cellStyle.bg };
        if (cp.cellStyle?.bold) cpStyleObj.bl = 1;
        if (cp.cellStyle?.italic) cpStyleObj.it = 1;
        if (cp.cellStyle?.fontSize) cpStyleObj.fs = cp.cellStyle.fontSize;
        if (cp.cellStyle?.align === 'left') cpStyleObj.ht = 1;
        else if (cp.cellStyle?.align === 'center') cpStyleObj.ht = 2;
        else if (cp.cellStyle?.align === 'right') cpStyleObj.ht = 3;
        if (cp.cellStyle?.numfmt) cpStyleObj.n = { pattern: cp.cellStyle.numfmt };
        const cpStyleXml = serializeStyleToXml(cpStyleObj);
        const condTags = cp.conditions
          .map(
            (ci) =>
              `<condition property="${escapeXml(ci.expr ?? '')}" op="${escapeXml(mapConditionOpToXml(ci.op))}" value="${escapeXml(ci.right ?? '')}" join="${ci.join ?? 'and'}"/>`
          )
          .join('');
        children.push(
          `<condition-property-item ${cpAttrs.join(' ')}>${cpStyleXml}${condTags}</condition-property-item>`
        );
      }

      lines.push(`  <cell ${cellAttrs.join(' ')}>${children.join('')}</cell>`);
    }
  }

  // 2. Emit `<row>` elements
  const repeatHeaderMax = pCfg.repeatHeaderRow ?? 0;
  for (let r = 0; r <= maxR; r++) {
    const rMeta = (sheet.rowData?.[r] ?? {}) as { h?: number } & Record<string, unknown>;
    const hPt = Math.max(12, Math.round((rMeta.h ?? 24) * 0.75));
    const explicitBand = typeof rMeta.yudaoBand === 'string' ? rMeta.yudaoBand : undefined;
    const band = explicitBand ?? (r + 1 <= repeatHeaderMax ? 'headerrepeat' : undefined);
    lines.push(
      `  <row row-number="${r + 1}" height="${hPt}"${band ? ` band="${escapeXml(band)}"` : ''}/>`
    );
  }

  // 3. Emit `<column>` elements
  for (let c = 0; c <= maxC; c++) {
    const cMeta = sheet.columnData?.[c];
    const wPt = Math.max(18, Math.round((cMeta?.w ?? 96) * 0.75));
    const hideAttr = cMeta?.hd === 1 ? ' hide="true"' : '';
    lines.push(`  <column col-number="${c + 1}" width="${wPt}"${hideAttr}/>`);
  }

  // 4. Emit `<paper>`, `<header>`, `<footer>`
  const preset = pCfg.paperOrientation ?? 'A4_PORTRAIT';
  const paperType = preset === 'A3_LANDSCAPE' ? 'A3' : 'A4';
  const orient = preset === 'A4_PORTRAIT' ? 'portrait' : 'landscape';
  const pagingMode = pCfg.scaleMode === 'fitSinglePage' ? 'fitpage' : 'fixrows';
  const paperAttrs = [
    `type="${paperType}"`,
    `orientation="${orient}"`,
    `paging-mode="${pagingMode}"`,
  ];
  const fixRowsOut = pCfg.fixedRowsPerPage ?? pCfg.multiColumnRowsPerCol;
  if (fixRowsOut && fixRowsOut > 0) {
    paperAttrs.push(`fixrows="${fixRowsOut}"`);
  }
  const bgUrl = pCfg.backgroundImageUrl || pCfg.overlayBackgroundUrl;
  if (bgUrl) {
    paperAttrs.push(`bg-image="${escapeXml(bgUrl)}"`);
  }
  if (pCfg.multiColumnCount && pCfg.multiColumnCount >= 2) {
    paperAttrs.push('column-enabled="true"');
    paperAttrs.push(`column-count="${pCfg.multiColumnCount}"`);
  }
  if (pCfg.columnMarginPt !== undefined && Number.isFinite(pCfg.columnMarginPt)) {
    paperAttrs.push(`column-margin="${pCfg.columnMarginPt}"`);
  }
  lines.push(`  <paper ${paperAttrs.join(' ')}/>`);

  const hLeft = pCfg.headerLeft;
  const hCenter = pCfg.headerCenter ?? pCfg.headerTitle;
  const hRight = pCfg.headerRight;
  if (hLeft || hCenter || hRight) {
    const hAttrs: string[] = [];
    if (hLeft) hAttrs.push(`left="${escapeXml(hLeft)}"`);
    if (hCenter) hAttrs.push(`center="${escapeXml(hCenter)}"`);
    if (hRight) hAttrs.push(`right="${escapeXml(hRight)}"`);
    lines.push(`  <header ${hAttrs.join(' ')}/>`);
  }

  const fLeft = pCfg.footerLeft;
  const fCenter = pCfg.footerCenter;
  const fRight = pCfg.footerRight;
  if (fLeft || fCenter || fRight) {
    const fAttrs: string[] = [];
    if (fLeft) fAttrs.push(`left="${escapeXml(fLeft)}"`);
    if (fCenter) fAttrs.push(`center="${escapeXml(fCenter)}"`);
    if (fRight) fAttrs.push(`right="${escapeXml(fRight)}"`);
    lines.push(`  <footer ${fAttrs.join(' ')}/>`);
  } else if (pCfg.showPageFooter || pCfg.showPageNumbers) {
    const alignAttr = pCfg.pageNumberAlign ?? 'right';
    lines.push(`  <footer ${alignAttr}="Page #[PAGE] / #[PAGES]"/>`);
  }

  // 5. Emit `<datasource>` & `<dataset>`
  if (metadata.datasets && metadata.datasets.length > 0) {
    const dsItems = metadata.datasets
      .map((ds) => {
        const fXml = ds.fields
          .map((f) => {
            const rawFieldName = f.key.replace(/^#?[a-zA-Z0-9_]+\./, '');
            return `<field name="${escapeXml(rawFieldName)}" label="${escapeXml(f.label)}"/>`;
          })
          .join('');
        return `<dataset name="${escapeXml(ds.id)}" label="${escapeXml(ds.name)}">${fXml}</dataset>`;
      })
      .join('');
    lines.push(`  <datasource name="default" type="jdbc">${dsItems}</datasource>`);
  }

  // 6. Emit `<search-form>`
  if (metadata.queryParamFields && metadata.queryParamFields.length > 0) {
    const inputsXml = metadata.queryParamFields
      .map((qf) => {
        const tag =
          qf.widget === 'select' || qf.widget === 'cascader'
            ? 'input-select'
            : qf.widget === 'multiSelect'
              ? 'input-checkbox'
              : qf.widget === 'date' || qf.widget === 'dateRange'
                ? 'input-datetime'
                : qf.widget === 'number'
                  ? 'input-number'
                  : 'input-text';
        const attrs = [
          `bind-parameter="${escapeXml(qf.name)}"`,
          `label="${escapeXml(qf.label)}"`,
        ];
        if (qf.defaultValue !== undefined) {
          attrs.push(`default-value="${escapeXml(qf.defaultValue)}"`);
        }
        if (qf.dictCode) attrs.push(`dict-code="${escapeXml(qf.dictCode)}"`);
        const optXml = (qf.options ?? [])
          .map((o) => `<option label="${escapeXml(o.label)}" value="${escapeXml(o.value)}"/>`)
          .join('');
        return optXml ? `<${tag} ${attrs.join(' ')}>${optXml}</${tag}>` : `<${tag} ${attrs.join(' ')}/>`;
      })
      .join('');
    lines.push(`  <search-form>${inputsXml}</search-form>`);
  }

  lines.push('</report>');
  return lines.join('\n');
}
