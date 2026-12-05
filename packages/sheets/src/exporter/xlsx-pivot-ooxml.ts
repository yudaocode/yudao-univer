import type { ICellData, IRange, IWorkbookData, IWorksheetData } from '@univerjs/core';
import type {
  ISheetPivotCalculatedField,
  ISheetPivotConfig,
  ISheetPivotFilterField,
  ISheetPivotValueField,
  SheetPivotAggFunc,
} from '../types/sheet-report';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  colIndexToLetter,
  parseA1Range,
} from '../utils/sheet-dataset-engine';
import { buildPivotTableSheetData, getCellYudaoMeta } from '../utils/sheet-pro-analytics';

export const XLSX_PIVOT_TABLE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml';
export const XLSX_PIVOT_CACHE_DEF_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml';
export const XLSX_PIVOT_CACHE_RECORDS_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml';

export const XLSX_PIVOT_TABLE_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable';
export const XLSX_PIVOT_CACHE_DEF_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition';
export const XLSX_PIVOT_CACHE_RECORDS_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords';

const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = '(?:[\\w-]+:)?';

function escapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function unescapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

function findSheetByIdOrName(
  workbook: Partial<IWorkbookData>,
  idOrName: string | undefined
): Partial<IWorksheetData> | undefined {
  if (!idOrName || !workbook.sheets) return undefined;
  if (workbook.sheets[idOrName]) return workbook.sheets[idOrName];
  return Object.values(workbook.sheets).find((s) => s?.id === idOrName || s?.name === idOrName);
}

function parseSourceRangeAndSheet(
  rawSourceRange: string | undefined,
  explicitSourceSheetId: string | undefined,
  workbook: Partial<IWorkbookData>,
  fallbackSheet: Partial<IWorksheetData> | undefined
): { sheet: Partial<IWorksheetData>; range: IRange; refA1: string } | null {
  let rangePart = rawSourceRange?.trim() ?? '';
  let sheetHint = explicitSourceSheetId;
  if (rangePart.includes('!')) {
    const bang = rangePart.lastIndexOf('!');
    const qual = rangePart.slice(0, bang).trim().replace(/^'|'$/g, '').replace(/''/g, "'");
    rangePart = rangePart.slice(bang + 1).trim();
    if (!sheetHint && qual) sheetHint = qual;
  }

  const sheet =
    (sheetHint ? findSheetByIdOrName(workbook, sheetHint) : undefined) ??
    fallbackSheet ??
    Object.values(workbook.sheets ?? {})[0];
  if (!sheet) return null;

  let rng = rangePart ? parseA1Range(rangePart) : null;
  if (!rng) {
    const cellData = sheet.cellData ?? {};
    const rows = Object.keys(cellData)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
      .sort((a, b) => a - b);
    if (rows.length === 0) return null;
    const minR = rows[0];
    const maxR = rows[rows.length - 1];
    let maxC = 0;
    for (const r of rows) {
      for (const ck of Object.keys(cellData[r] ?? {}).map(Number)) {
        if (!Number.isNaN(ck)) maxC = Math.max(maxC, ck);
      }
    }
    rng = { startRow: minR, endRow: maxR, startColumn: 0, endColumn: maxC };
  }

  const refA1 = `${colIndexToLetter(rng.startColumn)}${rng.startRow + 1}:${colIndexToLetter(rng.endColumn)}${rng.endRow + 1}`;
  return { sheet, range: rng, refA1 };
}

function aggFuncToOoxmlSubtotal(fn: SheetPivotAggFunc | undefined): string {
  const upper = String(fn ?? 'SUM').trim().toUpperCase();
  switch (upper) {
    case 'COUNT':
    case 'COUNTA':
      return 'count';
    case 'AVG':
      return 'average';
    case 'MAX':
      return 'max';
    case 'MIN':
      return 'min';
    case 'PRODUCT':
      return 'product';
    case 'STDEV':
      return 'stdDev';
    case 'STDEVP':
      return 'stdDevp';
    case 'VAR':
      return 'var';
    case 'VARP':
      return 'varp';
    case 'SUM':
    default:
      return 'sum';
  }
}

function ooxmlSubtotalToAggFunc(raw: string | undefined): SheetPivotAggFunc {
  const lower = String(raw ?? 'sum').trim().toLowerCase();
  switch (lower) {
    case 'count':
    case 'countnums':
      return 'count';
    case 'average':
      return 'avg';
    case 'max':
      return 'max';
    case 'min':
      return 'min';
    case 'product':
      return 'PRODUCT';
    case 'stddev':
      return 'STDEV';
    case 'stddevp':
      return 'STDEVP';
    case 'var':
      return 'VAR';
    case 'varp':
      return 'VARP';
    case 'sum':
    default:
      return 'sum';
  }
}

export interface IXlsxGeneratedPivotBundle {
  pivotIndex: number;
  cacheId: number;
  targetSheetId: string;
  pivotTablePath: string;
  pivotTableXml: string;
  pivotTableRelsPath: string;
  pivotTableRelsXml: string;
  cacheDefPath: string;
  cacheDefXml: string;
  cacheDefRelsPath: string;
  cacheDefRelsXml: string;
  cacheRecordsPath: string;
  cacheRecordsXml: string;
}

/**
 * Generates OOXML PivotTable + PivotCache parts AND materializes computed summary cells onto
 * the target worksheet in `workbook` so viewers without live recalculation display values immediately.
 */
export function buildXlsxPivotParts(
  pivots: ISheetPivotConfig[],
  workbook: IWorkbookData
): IXlsxGeneratedPivotBundle[] {
  const bundles: IXlsxGeneratedPivotBundle[] = [];
  if (!Array.isArray(pivots) || pivots.length === 0) return bundles;

  const defaultSheetId = workbook.sheetOrder?.[0] ?? Object.keys(workbook.sheets ?? {})[0] ?? '';

  pivots.forEach((pivot, idx) => {
    const pivotIndex = idx + 1;
    const cacheId = pivotIndex;
    const fallbackSheet = defaultSheetId ? workbook.sheets?.[defaultSheetId] : undefined;
    const srcInfo = parseSourceRangeAndSheet(
      pivot.sourceRange,
      pivot.sourceSheetId,
      workbook,
      fallbackSheet
    );
    if (!srcInfo) return;

    const { sheet: srcSheet, range: srcRange, refA1 } = srcInfo;
    const srcSheetName = srcSheet.name || 'Sheet1';
    const targetSheetId =
      (pivot.targetSheetId && findSheetByIdOrName(workbook, pivot.targetSheetId)?.id) ||
      pivot.targetSheetId ||
      defaultSheetId;
    const targetSheet = findSheetByIdOrName(workbook, targetSheetId);
    if (!targetSheet || !targetSheet.id) return;

    const rOff = Math.max(0, pivot.targetRow ?? 0);
    const cOff = Math.max(0, pivot.targetCol ?? 0);

    // Materialize computed PivotTable cells onto targetSheet if not already populated or at custom anchor
    const computedSheet = buildPivotTableSheetData(
      srcSheet,
      { ...pivot, targetRow: rOff, targetCol: cOff },
      targetSheet.id
    );
    targetSheet.cellData = targetSheet.cellData ?? {};
    let minOutR = rOff;
    let maxOutR = rOff + 2;
    let minOutC = cOff;
    let maxOutC = cOff + 1;
    for (const [rk, rowObj] of Object.entries(computedSheet.cellData ?? {})) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      minOutR = Math.min(minOutR, r);
      maxOutR = Math.max(maxOutR, r);
      targetSheet.cellData[r] = targetSheet.cellData[r] ?? {};
      for (const [ck, cell] of Object.entries(rowObj as Record<string, ICellData>)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell) continue;
        minOutC = Math.min(minOutC, c);
        maxOutC = Math.max(maxOutC, c);
        if (!targetSheet.cellData[r][c] || targetSheet.cellData[r][c]?.v === undefined) {
          targetSheet.cellData[r][c] = cell;
        }
      }
    }

    // Build cacheFields from source header row
    const srcCells = srcSheet.cellData ?? {};
    const baseCols: Array<{
      srcCol: number;
      fieldIdx: number;
      name: string;
      sharedItems: string[];
      itemIndexMap: Map<string, number>;
      allNumeric: boolean;
    }> = [];

    const usedNames = new Set<string>();
    for (let c = srcRange.startColumn; c <= srcRange.endColumn; c++) {
      const hCell = srcCells[srcRange.startRow]?.[c];
      const diag = getCellYudaoMeta(hCell)?.diagonal?.text;
      let baseName = diag
        ? diag.split('|')[0]?.trim() || `列${c - srcRange.startColumn + 1}`
        : hCell?.v != null && String(hCell.v).trim() !== ''
          ? String(hCell.v).trim()
          : `列${c - srcRange.startColumn + 1}`;
      if (usedNames.has(baseName)) {
        baseName = `${baseName}_${c - srcRange.startColumn + 1}`;
      }
      usedNames.add(baseName);

      const sharedItems: string[] = [];
      const itemIndexMap = new Map<string, number>();
      let allNumeric = true;
      let hasAnyValue = false;

      for (let r = srcRange.startRow + 1; r <= srcRange.endRow; r++) {
        const raw = srcCells[r]?.[c]?.v;
        if (raw === undefined || raw === null || String(raw).trim() === '') continue;
        hasAnyValue = true;
        const sVal = String(raw).trim();
        const num = Number(sVal.replace(/,/g, ''));
        if (!Number.isFinite(num) || typeof raw === 'string') {
          allNumeric = false;
        }
        if (!itemIndexMap.has(sVal)) {
          itemIndexMap.set(sVal, sharedItems.length);
          sharedItems.push(sVal);
        }
      }

      baseCols.push({
        srcCol: c,
        fieldIdx: c - srcRange.startColumn,
        name: baseName,
        sharedItems,
        itemIndexMap,
        allNumeric: hasAnyValue && allNumeric,
      });
    }

    const resolveFieldIdx = (fieldOrCol: string | number | undefined): number | null => {
      if (typeof fieldOrCol === 'number' && Number.isFinite(fieldOrCol)) {
        const bySrc = baseCols.find((bc) => bc.srcCol === fieldOrCol);
        if (bySrc) return bySrc.fieldIdx;
        if (fieldOrCol >= 0 && fieldOrCol < baseCols.length) return fieldOrCol;
      }
      if (typeof fieldOrCol === 'string') {
        const clean = fieldOrCol.trim();
        const byName = baseCols.find((bc) => bc.name.toLowerCase() === clean.toLowerCase());
        if (byName) return byName.fieldIdx;
        if (/^\d+$/.test(clean)) {
          const n = Number(clean);
          const bySrc = baseCols.find((bc) => bc.srcCol === n);
          if (bySrc) return bySrc.fieldIdx;
        }
      }
      return null;
    };

    const rowFieldIndices = (
      pivot.rowFields && pivot.rowFields.length > 0 ? pivot.rowFields : (pivot.rowDimCols ?? [])
    )
      .map(resolveFieldIdx)
      .filter((n): n is number => n !== null);
    if (rowFieldIndices.length === 0 && baseCols.length > 0) {
      rowFieldIndices.push(0);
    }

    const colFieldIndices = (
      pivot.columnFields && pivot.columnFields.length > 0
        ? pivot.columnFields
        : (pivot.colDimCols ?? [])
    )
      .map(resolveFieldIdx)
      .filter((n): n is number => n !== null);

    const valueFieldSpecs: Array<{ fld: number; aggFunc: SheetPivotAggFunc; name: string }> =
      pivot.valueFields && pivot.valueFields.length > 0
        ? pivot.valueFields
            .map((vf) => {
              const fld = resolveFieldIdx(vf.colIndex ?? vf.field);
              if (fld === null) return null;
              const colMeta = baseCols[fld];
              const sub = aggFuncToOoxmlSubtotal(vf.aggFunc);
              return {
                fld,
                aggFunc: vf.aggFunc,
                name: vf.name?.trim() || `${sub.toUpperCase()} - ${colMeta.name}`,
              };
            })
            .filter((v): v is { fld: number; aggFunc: SheetPivotAggFunc; name: string } => v !== null)
        : [
            (() => {
              const fld =
                resolveFieldIdx(pivot.valueCol) ?? Math.max(0, baseCols.length - 1);
              const colMeta = baseCols[fld];
              const af = pivot.aggFunc ?? 'sum';
              return {
                fld,
                aggFunc: af,
                name: `${aggFuncToOoxmlSubtotal(af).toUpperCase()} - ${colMeta?.name ?? 'Value'}`,
              };
            })(),
          ];

    const filterFieldSpecs: Array<{ fld: number; selectedValues?: string[] }> = (
      pivot.filterFields ?? []
    )
      .map((ff): { fld: number; selectedValues?: string[] } | null => {
        const fld = resolveFieldIdx(ff.colIndex ?? ff.field);
        return fld !== null
          ? { fld, ...(ff.selectedValues ? { selectedValues: ff.selectedValues } : {}) }
          : null;
      })
      .filter((f): f is { fld: number; selectedValues?: string[] } => f !== null);

    const calcFields = pivot.calculatedFields ?? [];

    // Build cacheFields XML
    const cacheFieldsXmlList: string[] = baseCols.map((bc) => {
      if (bc.sharedItems.length === 0) {
        return `<cacheField name="${escapeXml(bc.name)}" numFmtId="0"><sharedItems/></cacheField>`;
      }
      const itemsXml = bc.sharedItems
        .map((it) => {
          const num = Number(it.replace(/,/g, ''));
          return bc.allNumeric && Number.isFinite(num)
            ? `<n v="${num}"/>`
            : `<s v="${escapeXml(it)}"/>`;
        })
        .join('');
      const numAttrs = bc.allNumeric
        ? ' containsSemiMixedTypes="0" containsString="0" containsNumber="1"'
        : '';
      return `<cacheField name="${escapeXml(bc.name)}" numFmtId="0"><sharedItems count="${bc.sharedItems.length}"${numAttrs}>${itemsXml}</sharedItems></cacheField>`;
    });

    for (const cf of calcFields) {
      cacheFieldsXmlList.push(
        `<cacheField name="${escapeXml(cf.name)}" numFmtId="0" formula="${escapeXml(cf.formula)}" databaseField="0"/>`
      );
    }

    // Build pivotCacheRecords XML
    const recordXmlList: string[] = [];
    for (let r = srcRange.startRow + 1; r <= srcRange.endRow; r++) {
      const rowObj = srcCells[r];
      if (!rowObj) continue;
      const cellsXml = baseCols
        .map((bc) => {
          const raw = rowObj[bc.srcCol]?.v;
          if (raw === undefined || raw === null || String(raw).trim() === '') {
            return '<m/>';
          }
          const sVal = String(raw).trim();
          const itemIdx = bc.itemIndexMap.get(sVal);
          if (itemIdx !== undefined) {
            return `<x v="${itemIdx}"/>`;
          }
          const num = Number(sVal.replace(/,/g, ''));
          return Number.isFinite(num) ? `<n v="${num}"/>` : `<s v="${escapeXml(sVal)}"/>`;
        })
        .join('');
      recordXmlList.push(`<r>${cellsXml}</r>`);
    }

    const cacheDefXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheDefinition xmlns="${SPREADSHEET_NS}" xmlns:r="${REL_NS}" r:id="rId1" refreshOnLoad="1" refreshedVersion="3" createdVersion="3" recordCount="${recordXmlList.length}"><cacheSource type="worksheet"><worksheetSource ref="${refA1}" sheet="${escapeXml(srcSheetName)}"/></cacheSource><cacheFields count="${cacheFieldsXmlList.length}">${cacheFieldsXmlList.join('')}</cacheFields></pivotCacheDefinition>`;

    const cacheRecordsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheRecords xmlns="${SPREADSHEET_NS}" xmlns:r="${REL_NS}" count="${recordXmlList.length}">${recordXmlList.join('')}</pivotCacheRecords>`;

    // Build pivotFields XML
    const rowSet = new Set(rowFieldIndices);
    const colSet = new Set(colFieldIndices);
    const filterMap = new Map(filterFieldSpecs.map((f) => [f.fld, f]));
    const dataSet = new Set(valueFieldSpecs.map((v) => v.fld));

    const pivotFieldsXmlList: string[] = baseCols.map((bc) => {
      const filterSpec = filterMap.get(bc.fieldIdx);
      const axis = filterSpec
        ? 'axisPage'
        : rowSet.has(bc.fieldIdx)
          ? 'axisRow'
          : colSet.has(bc.fieldIdx)
            ? 'axisCol'
            : undefined;
      const isData = dataSet.has(bc.fieldIdx);
      const axisAttr = axis ? ` axis="${axis}"` : '';
      const dataAttr = isData ? ' dataField="1"' : '';
      const multiItemAttr =
        filterSpec?.selectedValues && filterSpec.selectedValues.length > 0
          ? ' multipleItemSelectionAllowed="1"'
          : '';

      if (filterSpec && bc.sharedItems.length > 0) {
        const selSet =
          filterSpec.selectedValues && filterSpec.selectedValues.length > 0
            ? new Set(filterSpec.selectedValues.map((v) => String(v).trim()))
            : null;
        const itemTags = bc.sharedItems
          .map((val, xIdx) => {
            const hidden = selSet && !selSet.has(val) ? ' h="1"' : '';
            return `<item x="${xIdx}"${hidden}/>`;
          })
          .join('');
        return `<pivotField${axisAttr}${dataAttr}${multiItemAttr} showAll="0"><items count="${bc.sharedItems.length + 1}">${itemTags}<item t="default"/></items></pivotField>`;
      }
      if (axis) {
        const itemTags = bc.sharedItems.map((_val, xIdx) => `<item x="${xIdx}"/>`).join('');
        return `<pivotField${axisAttr}${dataAttr} showAll="0"><items count="${bc.sharedItems.length + 1}">${itemTags}<item t="default"/></items></pivotField>`;
      }
      return `<pivotField${dataAttr} showAll="0"/>`;
    });

    for (let i = 0; i < calcFields.length; i++) {
      pivotFieldsXmlList.push('<pivotField dataField="1" showAll="0"/>');
    }

    const rowFieldsXml =
      rowFieldIndices.length > 0
        ? `<rowFields count="${rowFieldIndices.length}">${rowFieldIndices.map((f) => `<field x="${f}"/>`).join('')}</rowFields>`
        : '';

    const colFieldEntries = [
      ...colFieldIndices,
      ...(valueFieldSpecs.length > 1 ? [-2] : []),
    ];
    const colFieldsXml =
      colFieldEntries.length > 0
        ? `<colFields count="${colFieldEntries.length}">${colFieldEntries.map((f) => `<field x="${f}"/>`).join('')}</colFields>`
        : '';

    const pageFieldsXml =
      filterFieldSpecs.length > 0
        ? `<pageFields count="${filterFieldSpecs.length}">${filterFieldSpecs
            .map((ff) => {
              const colMeta = baseCols[ff.fld];
              return `<pageField fld="${ff.fld}" name="${escapeXml(colMeta?.name ?? `Field${ff.fld}`)}" hierarch="-1"/>`;
            })
            .join('')}</pageFields>`
        : '';

    const dataFieldsXml =
      valueFieldSpecs.length > 0
        ? `<dataFields count="${valueFieldSpecs.length}">${valueFieldSpecs
            .map(
              (vf) =>
                `<dataField name="${escapeXml(vf.name)}" fld="${vf.fld}" subtotal="${aggFuncToOoxmlSubtotal(vf.aggFunc)}"/>`
            )
            .join('')}</dataFields>`
        : '';

    const locRef = `${cellCoordsToA1(minOutR, minOutC)}:${cellCoordsToA1(maxOutR, maxOutC)}`;
    const pivName = pivot.name?.trim() || pivot.id?.trim() || `PivotTable${pivotIndex}`;

    const pivotTableXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="${escapeXml(pivName)}" cacheId="${cacheId}" dataCaption="Values" updatedVersion="3" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="3" indent="0" compact="0" compactData="0" gridDropZones="1"><location ref="${locRef}" firstHeaderRow="1" firstDataRow="2" firstDataCol="${Math.max(1, rowFieldIndices.length)}"/><pivotFields count="${pivotFieldsXmlList.length}">${pivotFieldsXmlList.join('')}</pivotFields>${rowFieldsXml}${colFieldsXml}${pageFieldsXml}${dataFieldsXml}</pivotTableDefinition>`;

    const cacheDefPath = `xl/pivotCache/pivotCacheDefinition${pivotIndex}.xml`;
    const cacheRecordsPath = `xl/pivotCache/pivotCacheRecords${pivotIndex}.xml`;
    const cacheDefRelsPath = `xl/pivotCache/_rels/pivotCacheDefinition${pivotIndex}.xml.rels`;
    const cacheDefRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${XLSX_PIVOT_CACHE_RECORDS_REL_TYPE}" Target="pivotCacheRecords${pivotIndex}.xml"/></Relationships>`;

    const pivotTablePath = `xl/pivotTables/pivotTable${pivotIndex}.xml`;
    const pivotTableRelsPath = `xl/pivotTables/_rels/pivotTable${pivotIndex}.xml.rels`;
    const pivotTableRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${XLSX_PIVOT_CACHE_DEF_REL_TYPE}" Target="../pivotCache/pivotCacheDefinition${pivotIndex}.xml"/></Relationships>`;

    bundles.push({
      pivotIndex,
      cacheId,
      targetSheetId: targetSheet.id,
      pivotTablePath,
      pivotTableXml,
      pivotTableRelsPath,
      pivotTableRelsXml,
      cacheDefPath,
      cacheDefXml,
      cacheDefRelsPath,
      cacheDefRelsXml,
      cacheRecordsPath,
      cacheRecordsXml,
    });
  });

  return bundles;
}

function getRelsPath(partPath: string): string {
  const slashIdx = partPath.lastIndexOf('/');
  if (slashIdx < 0) return `_rels/${partPath}.rels`;
  return `${partPath.slice(0, slashIdx)}/_rels/${partPath.slice(slashIdx + 1)}.rels`;
}

function resolveRelTarget(basePartPath: string, target: string): string {
  const cleanTarget = target.replace(/^\/+/, '');
  if (target.startsWith('/')) return cleanTarget;
  const baseSegments = basePartPath.split('/').slice(0, -1);
  for (const seg of cleanTarget.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') baseSegments.pop();
    else baseSegments.push(seg);
  }
  return baseSegments.join('/');
}

export interface IXlsxParsedPivotResult {
  pivots: ISheetPivotConfig[];
  unparsedCount: number;
}

/**
 * Parses `xl/pivotTables/pivotTable*.xml` + `xl/pivotCache/pivotCacheDefinition*.xml` back into
 * live `ISheetPivotConfig` entries. Incomplete/stub XML without a valid `<worksheetSource>` is
 * counted in `unparsedCount` so `UNSUPPORTED_PIVOT` warnings remain accurate on unparseable stubs.
 */
export function parseXlsxPivotParts(
  files: Map<string, string>,
  sheetPathToSheetId: Map<string, string>,
  sheets: Record<string, Partial<IWorksheetData>>
): IXlsxParsedPivotResult {
  const pivotTablePaths = Array.from(files.keys())
    .filter((k) => /^xl\/pivotTables\/pivotTable\d+\.xml$/i.test(k))
    .sort();
  if (pivotTablePaths.length === 0) {
    return { pivots: [], unparsedCount: 0 };
  }

  // Map pivotTablePath -> targetSheetId via worksheet `.rels`
  const pivotToTargetSheetId = new Map<string, string>();
  for (const [sheetPath, sheetId] of sheetPathToSheetId.entries()) {
    const relsXml = files.get(getRelsPath(sheetPath));
    if (!relsXml) continue;
    for (const rm of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
      const attrs = rm[1];
      const rType = attrs.match(/\bType="([^"]+)"/)?.[1] ?? '';
      const rTarget = attrs.match(/\bTarget="([^"]+)"/)?.[1];
      if (rTarget && rType.endsWith('/pivotTable')) {
        pivotToTargetSheetId.set(resolveRelTarget(sheetPath, rTarget), sheetId);
      }
    }
  }

  // Map cacheId -> cacheDefPath via `xl/workbook.xml` + `xl/_rels/workbook.xml.rels`
  const cacheIdToDefPath = new Map<string, string>();
  const wbXml = files.get('xl/workbook.xml') ?? '';
  const wbRelsXml = files.get('xl/_rels/workbook.xml.rels') ?? '';
  const wbRelMap = new Map<string, string>();
  for (const rm of wbRelsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const rId = rm[1].match(/\bId="([^"]+)"/)?.[1];
    const rTarget = rm[1].match(/\bTarget="([^"]+)"/)?.[1];
    if (rId && rTarget) {
      wbRelMap.set(rId, resolveRelTarget('xl/workbook.xml', rTarget));
    }
  }
  for (const pcm of wbXml.matchAll(new RegExp(`<${NS}pivotCache\\b([^>]*)/?>`, 'g'))) {
    const cid = pcm[1].match(/\bcacheId="([^"]+)"/)?.[1];
    const rid = pcm[1].match(/\br:id="([^"]+)"/)?.[1];
    const targetPath = rid ? wbRelMap.get(rid) : undefined;
    if (cid && targetPath) {
      cacheIdToDefPath.set(cid, targetPath);
    }
  }

  const pivots: ISheetPivotConfig[] = [];
  let unparsedCount = 0;

  pivotTablePaths.forEach((ptPath, idx) => {
    const ptXml = files.get(ptPath) ?? '';
    const defOpen = ptXml.match(new RegExp(`<${NS}pivotTableDefinition\\b([^>]*)>`))?.[1] ?? '';
    const rawName = defOpen ? unescapeXml(defOpen.match(/\bname="([^"]*)"/)?.[1] ?? '') : '';
    const cacheId = defOpen ? defOpen.match(/\bcacheId="([^"]*)"/)?.[1] : undefined;

    // Resolve cacheDefinition XML via pivotTable `.rels`, workbook `<pivotCaches>`, or index fallback
    let cacheDefPath: string | undefined;
    const ptRels = files.get(getRelsPath(ptPath));
    if (ptRels) {
      for (const rm of ptRels.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
        const rType = rm[1].match(/\bType="([^"]+)"/)?.[1] ?? '';
        const rTarget = rm[1].match(/\bTarget="([^"]+)"/)?.[1];
        if (rTarget && rType.endsWith('/pivotCacheDefinition')) {
          cacheDefPath = resolveRelTarget(ptPath, rTarget);
          break;
        }
      }
    }
    if (!cacheDefPath && cacheId) {
      cacheDefPath = cacheIdToDefPath.get(cacheId);
    }
    if (!cacheDefPath) {
      const numSuffix = ptPath.match(/pivotTable(\d+)\.xml$/i)?.[1] ?? String(idx + 1);
      if (files.has(`xl/pivotCache/pivotCacheDefinition${numSuffix}.xml`)) {
        cacheDefPath = `xl/pivotCache/pivotCacheDefinition${numSuffix}.xml`;
      }
    }

    const cacheXml = cacheDefPath ? (files.get(cacheDefPath) ?? '') : '';
    const wsSrcAttrs = cacheXml.match(new RegExp(`<${NS}worksheetSource\\b([^>]*)/?>`))?.[1];
    if (!wsSrcAttrs) {
      unparsedCount++;
      return;
    }

    const srcRef = wsSrcAttrs.match(/\bref="([^"]+)"/)?.[1];
    const srcSheetName = unescapeXml(wsSrcAttrs.match(/\bsheet="([^"]*)"/)?.[1] ?? '');
    if (!srcRef) {
      unparsedCount++;
      return;
    }
    const parsedSrcRange = parseA1Range(srcRef);
    if (!parsedSrcRange) {
      unparsedCount++;
      return;
    }

    const srcSheetEntry = Object.values(sheets).find(
      (s) => s?.name === srcSheetName || s?.id === srcSheetName
    );
    const srcSheetId = srcSheetEntry?.id ?? Object.keys(sheets)[0];
    const qualifiedSourceRange = srcSheetName
      ? /[^A-Za-z0-9_\u4e00-\u9fa5]/.test(srcSheetName)
        ? `'${srcSheetName.replace(/'/g, "''")}'!${srcRef}`
        : `${srcSheetName}!${srcRef}`
      : srcRef;

    // Parse cacheFields (base fields + calculated fields)
    interface IParsedCacheField {
      name: string;
      formula?: string;
      sharedItems: string[];
    }
    const cacheFields: IParsedCacheField[] = [];
    const cacheFieldsBody =
      cacheXml.match(new RegExp(`<${NS}cacheFields\\b[^>]*>([\\s\\S]*?)</${NS}cacheFields>`))?.[1] ??
      '';
    for (const cfMatch of cacheFieldsBody.matchAll(
      new RegExp(`<${NS}cacheField\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NS}cacheField>)`, 'g')
    )) {
      const attrs = cfMatch[1] ?? '';
      const inner = cfMatch[2] ?? '';
      const name = unescapeXml(attrs.match(/\bname="([^"]*)"/)?.[1] ?? '');
      const formulaRaw = attrs.match(/\bformula="([^"]*)"/)?.[1];
      const formula = formulaRaw !== undefined ? unescapeXml(formulaRaw) : undefined;
      const sharedItems: string[] = [];
      const sharedBody = inner.match(
        new RegExp(`<${NS}sharedItems\\b[^>]*>([\\s\\S]*?)</${NS}sharedItems>`)
      )?.[1];
      if (sharedBody) {
        for (const itMatch of sharedBody.matchAll(
          new RegExp(`<${NS}(s|n|b|d)\\b([^>]*)/?>`, 'g')
        )) {
          const vAttr = itMatch[2].match(/\bv="([^"]*)"/)?.[1];
          if (vAttr !== undefined) sharedItems.push(unescapeXml(vAttr));
        }
      }
      cacheFields.push({ name, formula, sharedItems });
    }

    const calculatedFields: ISheetPivotCalculatedField[] = cacheFields
      .filter((cf) => cf.formula !== undefined && cf.formula !== '')
      .map((cf) => ({ name: cf.name, formula: cf.formula! }));

    // Parse `<location ref="..."/>`
    const locRef = ptXml.match(new RegExp(`<${NS}location\\b[^>]*\\bref="([^"]+)"`))?.[1];
    const locFirstCell = locRef ? locRef.split(':')[0] : 'A1';
    const locCoords = a1ToCellCoords(locFirstCell) ?? { row: 0, col: 0 };
    const targetSheetId = pivotToTargetSheetId.get(ptPath) ?? Object.keys(sheets)[0];

    // Parse `<pivotFields>` item visibility for filterFields
    const pivotFieldHiddenIndices: Array<Set<number>> = [];
    const pivotFieldsBody =
      ptXml.match(new RegExp(`<${NS}pivotFields\\b[^>]*>([\\s\\S]*?)</${NS}pivotFields>`))?.[1] ??
      '';
    for (const pfMatch of pivotFieldsBody.matchAll(
      new RegExp(`<${NS}pivotField\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NS}pivotField>)`, 'g')
    )) {
      const inner = pfMatch[2] ?? '';
      const hiddenSet = new Set<number>();
      for (const itemMatch of inner.matchAll(new RegExp(`<${NS}item\\b([^>]*)/?>`, 'g'))) {
        const iAttrs = itemMatch[1];
        const xVal = iAttrs.match(/\bx="(\d+)"/)?.[1];
        const isHidden = iAttrs.match(/\bh="(1|true)"/i) !== null;
        if (xVal !== undefined && isHidden) {
          hiddenSet.add(Number(xVal));
        }
      }
      pivotFieldHiddenIndices.push(hiddenSet);
    }

    const parseFieldIndices = (sectionTag: string): number[] => {
      const body = ptXml.match(
        new RegExp(`<${NS}${sectionTag}\\b[^>]*>([\\s\\S]*?)</${NS}${sectionTag}>`)
      )?.[1];
      if (!body) return [];
      const out: number[] = [];
      for (const fm of body.matchAll(new RegExp(`<${NS}field\\b[^>]*\\bx="(-?\\d+)"`, 'g'))) {
        const x = Number(fm[1]);
        if (Number.isFinite(x) && x >= 0) out.push(x);
      }
      return out;
    };

    const rowFldIdx = parseFieldIndices('rowFields');
    const colFldIdx = parseFieldIndices('colFields');

    const rowDimCols = rowFldIdx.map((f) => parsedSrcRange.startColumn + f);
    const colDimCols = colFldIdx.map((f) => parsedSrcRange.startColumn + f);
    const rowFields = rowFldIdx.map((f) => cacheFields[f]?.name ?? `列${f + 1}`);
    const columnFields = colFldIdx.map((f) => cacheFields[f]?.name ?? `列${f + 1}`);

    // Parse `<pageFields>` -> `filterFields`
    const filterFields: ISheetPivotFilterField[] = [];
    const pageFieldsBody = ptXml.match(
      new RegExp(`<${NS}pageFields\\b[^>]*>([\\s\\S]*?)</${NS}pageFields>`)
    )?.[1];
    if (pageFieldsBody) {
      for (const pfm of pageFieldsBody.matchAll(new RegExp(`<${NS}pageField\\b([^>]*)/?>`, 'g'))) {
        const attrs = pfm[1];
        const fld = Number(attrs.match(/\bfld="(\d+)"/)?.[1]);
        if (!Number.isFinite(fld)) continue;
        const cf = cacheFields[fld];
        const hiddenSet = pivotFieldHiddenIndices[fld];
        let selectedValues: string[] | undefined;
        if (cf && cf.sharedItems.length > 0 && hiddenSet && hiddenSet.size > 0) {
          selectedValues = cf.sharedItems.filter((_it, xIdx) => !hiddenSet.has(xIdx));
        } else {
          const singleItemIdx = attrs.match(/\bitem="(\d+)"/)?.[1];
          if (singleItemIdx !== undefined && cf?.sharedItems[Number(singleItemIdx)] !== undefined) {
            selectedValues = [cf.sharedItems[Number(singleItemIdx)]];
          }
        }
        filterFields.push({
          colIndex: parsedSrcRange.startColumn + fld,
          field: cf?.name ?? `列${fld + 1}`,
          ...(selectedValues ? { selectedValues } : {}),
        });
      }
    }

    // Parse `<dataFields>` -> `valueFields`
    const valueFields: ISheetPivotValueField[] = [];
    const dataFieldsBody = ptXml.match(
      new RegExp(`<${NS}dataFields\\b[^>]*>([\\s\\S]*?)</${NS}dataFields>`)
    )?.[1];
    if (dataFieldsBody) {
      for (const dfm of dataFieldsBody.matchAll(new RegExp(`<${NS}dataField\\b([^>]*)/?>`, 'g'))) {
        const attrs = dfm[1];
        const fld = Number(attrs.match(/\bfld="(\d+)"/)?.[1]);
        if (!Number.isFinite(fld)) continue;
        const cf = cacheFields[fld];
        if (cf?.formula) continue;
        const subtotalRaw = attrs.match(/\bsubtotal="([^"]+)"/)?.[1];
        const dfName = attrs.match(/\bname="([^"]*)"/)?.[1];
        valueFields.push({
          colIndex: parsedSrcRange.startColumn + fld,
          field: cf?.name ?? `列${fld + 1}`,
          ...(dfName ? { name: unescapeXml(dfName) } : {}),
          aggFunc: ooxmlSubtotalToAggFunc(subtotalRaw),
        });
      }
    }

    const primaryVal = valueFields[0];
    const pivotId = rawName || `pivot_${idx + 1}`;
    pivots.push({
      id: pivotId,
      name: rawName || pivotId,
      sourceSheetId: srcSheetId,
      sourceRange: qualifiedSourceRange,
      targetSheetId,
      targetRow: locCoords.row,
      targetCol: locCoords.col,
      rowFields,
      columnFields,
      valueFields,
      ...(filterFields.length > 0 ? { filterFields } : {}),
      ...(calculatedFields.length > 0 ? { calculatedFields } : {}),
      rowDimCols,
      colDimCols,
      valueCol: primaryVal?.colIndex ?? parsedSrcRange.endColumn,
      aggFunc: primaryVal?.aggFunc ?? 'sum',
      showSubtotals: true,
    });
  });

  return { pivots, unparsedCount };
}
