import { CellValueType, type ICellData, type IDocumentData, type IWorkbookData, type IWorksheetData } from '@univerjs/core';
import {
  buildSdtPropertiesFromSpec,
  computeSdtVisualStyle,
  evaluateComputedSdtControlsInPlace,
  extractDocFormValues,
  formatSdtDisplayText,
  listDocSdtControls,
  listDocTables,
  matchSdtHighlightRule,
  spliceDocumentBodySpan,
} from '@yudao/univer-docs';
import {
  createDefaultElement,
  PdfElementType,
  type IPdfPageElement,
  type IPdfUnitData,
} from '@yudao/univer-pdfs';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  evaluateBasicSheetFormulas,
  evaluateSafeArithmetic,
  parseA1Range,
} from '@yudao/univer-sheets';
import { createEmbedRegistry, type IEmbedRegistry } from './embed-manager';
import {
  compareUnitSnapshots,
  deepCloneSnapshot,
  extractDocParagraphs,
} from './history-compare';
import type { DesignerType } from './types';
import { inspectUnitVisualHealth } from './visual-inspection';
import {
  createWorktreeManager,
  type IWorktreeManager,
  type WorktreeConflictStrategy,
} from './worktree-manager';

export interface IMcpJsonSchema {
  type: 'object';
  description?: string;
  required?: string[];
  properties: Record<string, Record<string, unknown>>;
  additionalProperties?: boolean;
}

export interface IMcpToolDefinition {
  name: string;
  description: string;
  inputSchema: IMcpJsonSchema;
}

export interface IMcpToolCallResult<TStructured = unknown> {
  isError?: boolean;
  content: Array<{ type: 'text'; text: string }>;
  structuredResult?: TStructured;
}

export interface IAgentRegisteredUnit<TSnapshot = unknown> {
  unitId: string;
  unitType: DesignerType;
  name?: string;
  snapshot: TSnapshot;
}

export type InitialAgentUnitsInput =
  | IAgentRegisteredUnit[]
  | Record<string, { unitType: DesignerType; snapshot: unknown; name?: string }>;

export interface IUniverAgentTooling {
  readonly worktreeManager: IWorktreeManager;
  readonly embedRegistry: IEmbedRegistry;
  registerUnit<TSnapshot = unknown>(
    unitId: string,
    unitType: DesignerType,
    snapshot: TSnapshot,
    name?: string
  ): IAgentRegisteredUnit<TSnapshot>;
  getUnit<TSnapshot = unknown>(unitId: string): IAgentRegisteredUnit<TSnapshot> | undefined;
  listTools(): IMcpToolDefinition[];
  callTool(name: string, args?: Record<string, unknown>): IMcpToolCallResult;
}

function buildCellFromRawInput(raw: unknown): ICellData {
  if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
    const obj = raw as Record<string, unknown>;
    if ('v' in obj || 'f' in obj || 's' in obj) {
      return deepCloneSnapshot(obj as ICellData);
    }
  }
  if (typeof raw === 'string' && raw.trim().startsWith('=')) {
    return { f: raw.trim() };
  }
  if (typeof raw === 'number') {
    return { v: raw, t: CellValueType.NUMBER };
  }
  if (typeof raw === 'boolean') {
    return { v: raw ? 1 : 0, t: CellValueType.BOOLEAN };
  }
  if (raw === null || raw === undefined) {
    return {};
  }
  return { v: String(raw), t: CellValueType.STRING };
}

function resolveTargetWorksheet(
  workbook: Partial<IWorkbookData>,
  requestedSheetId?: string
): { sheetKey: string; sheet: Partial<IWorksheetData> } {
  workbook.sheets = workbook.sheets ?? {};
  if (requestedSheetId) {
    if (workbook.sheets[requestedSheetId]) {
      return { sheetKey: requestedSheetId, sheet: workbook.sheets[requestedSheetId] };
    }
    for (const [k, s] of Object.entries(workbook.sheets)) {
      if (s?.id === requestedSheetId || s?.name === requestedSheetId) {
        return { sheetKey: k, sheet: s };
      }
    }
  }
  const firstKey = workbook.sheetOrder?.[0] ?? Object.keys(workbook.sheets)[0] ?? 'sheet-1';
  if (!workbook.sheets[firstKey]) {
    workbook.sheets[firstKey] = { id: firstKey, name: 'Sheet1', cellData: {} };
    workbook.sheetOrder = workbook.sheetOrder ?? [firstKey];
  }
  return { sheetKey: firstKey, sheet: workbook.sheets[firstKey] };
}

function applyCellWritesToWorkbook(
  workbook: Partial<IWorkbookData>,
  sheetId: string | undefined,
  cellsInput: unknown
): { sheetId: string; updatedCount: number } {
  const { sheetKey, sheet } = resolveTargetWorksheet(workbook, sheetId);
  sheet.cellData = sheet.cellData ?? {};
  let updatedCount = 0;

  if (Array.isArray(cellsInput)) {
    for (const item of cellsInput) {
      if (!item || typeof item !== 'object') continue;
      const entry = item as Record<string, unknown>;
      let r = typeof entry.row === 'number' ? entry.row : undefined;
      let c = typeof entry.col === 'number' ? entry.col : undefined;
      const a1Ref = (entry.cell ?? entry.a1) as string | undefined;
      if ((r === undefined || c === undefined) && typeof a1Ref === 'string') {
        const coords = a1ToCellCoords(a1Ref);
        if (coords) {
          r = coords.row;
          c = coords.col;
        }
      }
      if (r === undefined || c === undefined) continue;
      sheet.cellData[r] = sheet.cellData[r] ?? {};
      const cellPayload =
        entry.formula !== undefined
          ? {
              f: String(entry.formula),
              ...(entry.value !== undefined ? { v: entry.value as string | number } : {}),
            }
          : buildCellFromRawInput(entry.value);
      sheet.cellData[r][c] = cellPayload;
      updatedCount++;
    }
  } else if (cellsInput && typeof cellsInput === 'object') {
    for (const [a1Key, val] of Object.entries(cellsInput as Record<string, unknown>)) {
      const coords = a1ToCellCoords(a1Key);
      if (!coords) continue;
      sheet.cellData[coords.row] = sheet.cellData[coords.row] ?? {};
      sheet.cellData[coords.row][coords.col] = buildCellFromRawInput(val);
      updatedCount++;
    }
  }

  evaluateBasicSheetFormulas(
    sheet.cellData as Record<number, Record<number, ICellData>>,
    undefined,
    sheet.mergeData
  );
  return { sheetId: sheetKey, updatedCount };
}

function applySdtUpdatesToDoc(
  docSnapshot: IDocumentData,
  valuesRecord: Record<string, string | boolean>
): { updatedControls: string[] } {
  const updatedControls: string[] = [];

  for (const [targetKey, nextVal] of Object.entries(valuesRecord)) {
    const controls = listDocSdtControls(docSnapshot);
    const matched = controls.find(
      (ctrl) => ctrl.id === targetKey || ctrl.tag === targetKey || ctrl.alias === targetKey
    );
    if (!matched || !docSnapshot.body) continue;

    const formatted = formatSdtDisplayText(matched, nextVal);
    const matchedHighlight = matchSdtHighlightRule(
      matched.highlightRules,
      formatted.normalizedValue
    );
    const textStyle = computeSdtVisualStyle(
      matched.kind,
      matched.lock,
      formatted.showingPlaceholder,
      Boolean(matched.bindingPath),
      matchedHighlight,
      matched.visualChrome
    );
    const updatedProps = buildSdtPropertiesFromSpec(
      matched,
      formatted.showingPlaceholder,
      formatted.normalizedValue
    );

    docSnapshot.body = spliceDocumentBodySpan(
      docSnapshot.body,
      matched.startIndex,
      matched.endIndex,
      formatted.text,
      {
        targetRangeId: matched.id,
        updatedRangeProperties: updatedProps,
        textStyle,
      }
    );
    updatedControls.push(matched.id);
  }

  evaluateComputedSdtControlsInPlace(docSnapshot);
  return { updatedControls };
}

function evaluateIntraSheetFormula(
  sheet: Partial<IWorksheetData>,
  rawFormula: string
): number | string | boolean | null {
  const formula = rawFormula.trim().startsWith('=') ? rawFormula.trim() : `=${rawFormula.trim()}`;
  const workingCells = deepCloneSnapshot(sheet.cellData ?? {}) as Record<
    number,
    Record<number, ICellData>
  >;
  evaluateBasicSheetFormulas(workingCells, undefined, sheet.mergeData);

  const scratchRow = 999_999;
  const scratchCol = 999_999;
  workingCells[scratchRow] = { [scratchCol]: { f: formula } };
  evaluateBasicSheetFormulas(workingCells, undefined, sheet.mergeData);

  const cached = workingCells[scratchRow]?.[scratchCol]?.v;
  if (cached !== undefined && cached !== null && cached !== '') {
    return cached as number | string | boolean;
  }

  // Fallback for direct cell ref or arithmetic across cells (e.g. =A1+B1*2)
  const exprBody = formula.slice(1).trim();
  const singleCoords = a1ToCellCoords(exprBody.replace(/\$/g, ''));
  if (singleCoords) {
    return (workingCells[singleCoords.row]?.[singleCoords.col]?.v as
      | number
      | string
      | boolean
      | undefined) ?? 0;
  }

  const substituted = exprBody.replace(/\$?[A-Za-z]+\$?\d+/g, (ref) => {
    const coords = a1ToCellCoords(ref.replace(/\$/g, ''));
    if (!coords) return '0';
    const v = workingCells[coords.row]?.[coords.col]?.v;
    const n = v === undefined || v === null || v === '' ? 0 : Number(v);
    return Number.isFinite(n) ? String(n) : '0';
  });
  if (/\/\s*0(?![.\d])/.test(substituted)) {
    return '#DIV/0!';
  }
  return evaluateSafeArithmetic(substituted);
}

const MCP_TOOL_DEFINITIONS: IMcpToolDefinition[] = [
  {
    name: 'unit_list',
    description: 'List all registered Excel, Word, and PDF units available to the agent.',
    inputSchema: {
      type: 'object',
      properties: {
        unitType: {
          type: 'string',
          enum: ['excel', 'word', 'pdf'],
          description: 'Optional product type filter.',
        },
      },
    },
  },
  {
    name: 'unit_inspect_health',
    description:
      'Inspect visual layout and formula health (formula errors, unexpanded placeholders, text clipping, unfilled required SDTs, out-of-bounds/overlapping PDF elements).',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string', description: 'Target unit identifier.' },
      },
    },
  },
  {
    name: 'unit_compare',
    description:
      'Compare two unit snapshots (or two registered units) and return structured added/removed/modified entries.',
    inputSchema: {
      type: 'object',
      properties: {
        baseUnitId: { type: 'string' },
        targetUnitId: { type: 'string' },
        unitType: { type: 'string', enum: ['excel', 'word', 'pdf'] },
        baseSnapshot: { type: 'object' },
        targetSnapshot: { type: 'object' },
      },
    },
  },
  {
    name: 'sheets_read_range',
    description: 'Read a rectangular A1 range of cell values and formulas from an Excel workbook unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'range'],
      properties: {
        unitId: { type: 'string' },
        sheetId: { type: 'string' },
        range: { type: 'string', description: 'A1 range such as "A1:D10" or "B2".' },
      },
    },
  },
  {
    name: 'sheets_write_cells',
    description: 'Write cell values or formulas into an Excel workbook unit and recalculate formulas.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'cells'],
      properties: {
        unitId: { type: 'string' },
        sheetId: { type: 'string' },
        cells: {
          type: 'object',
          description:
            'Map of A1 cell references to values/formulas (e.g. {"A1":"Item","B2":120,"C2":"=B2*2"}) or array of cell write descriptors.',
        },
      },
    },
  },
  {
    name: 'sheets_evaluate_formula',
    description:
      'Evaluate a spreadsheet or cross-workbook formula expression against registered workbook snapshots.',
    inputSchema: {
      type: 'object',
      required: ['formula'],
      properties: {
        unitId: { type: 'string', description: 'Optional context workbook unitId for local refs.' },
        sheetId: { type: 'string' },
        formula: { type: 'string', description: 'Formula string such as "=SUM(B2:B10)".' },
      },
    },
  },
  {
    name: 'docs_get_text_and_controls',
    description: 'Extract plain text, paragraphs, tables, and structured SDT controls from a Word document unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
      },
    },
  },
  {
    name: 'docs_update_sdt_values',
    description: 'Update structured SDT form controls by controlId, tag, or alias in a Word document unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'values'],
      properties: {
        unitId: { type: 'string' },
        values: {
          type: 'object',
          description: 'Key-value map of SDT controlId/tag/alias to new string or boolean value.',
        },
      },
    },
  },
  {
    name: 'pdfs_list_elements',
    description: 'List pages and positioned elements on a PDF template/document unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        pageId: { type: 'string' },
      },
    },
  },
  {
    name: 'pdfs_add_or_update_element',
    description: 'Add a new PDF page element or update an existing element by ID on a PDF unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'element'],
      properties: {
        unitId: { type: 'string' },
        pageId: { type: 'string' },
        element: { type: 'object', description: 'PDF element payload (id, type, transform, content, etc.).' },
      },
    },
  },
  {
    name: 'worktree_create_and_commit',
    description:
      'Create an isolated draft worktree from a trunk unit (or commit onto an existing worktree) without modifying trunk.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        worktreeId: { type: 'string' },
        author: { type: 'string' },
        summary: { type: 'string' },
        snapshot: { type: 'object' },
        cellWrites: { type: 'object' },
        sdtValues: { type: 'object' },
        markReady: { type: 'boolean' },
      },
    },
  },
  {
    name: 'worktree_preview_and_merge',
    description:
      'Preview a 3-way merge of a worktree against the latest trunk snapshot and optionally merge clean changes into trunk.',
    inputSchema: {
      type: 'object',
      required: ['worktreeId'],
      properties: {
        worktreeId: { type: 'string' },
        previewOnly: { type: 'boolean' },
        merge: { type: 'boolean' },
        conflictStrategy: { type: 'string', enum: ['fail', 'ours', 'theirs'] },
      },
    },
  },
];

function okResult<T>(structuredResult: T): IMcpToolCallResult<T> {
  return {
    isError: false,
    content: [{ type: 'text', text: JSON.stringify(structuredResult) }],
    structuredResult,
  };
}

function errResult(message: string): IMcpToolCallResult<{ error: string }> {
  return {
    isError: true,
    content: [{ type: 'text', text: message }],
    structuredResult: { error: message },
  };
}

export function createUniverAgentTooling(
  initialUnits?: InitialAgentUnitsInput
): IUniverAgentTooling {
  const units = new Map<string, IAgentRegisteredUnit>();
  const worktreeManager = createWorktreeManager();
  const embedRegistry = createEmbedRegistry();

  function registerUnit<TSnapshot = unknown>(
    unitId: string,
    unitType: DesignerType,
    snapshot: TSnapshot,
    name?: string
  ): IAgentRegisteredUnit<TSnapshot> {
    const cloned = deepCloneSnapshot(snapshot);
    const inferredName =
      name ??
      ((cloned as Record<string, unknown> | undefined)?.name as string | undefined) ??
      ((cloned as Record<string, unknown> | undefined)?.title as string | undefined);
    const entry: IAgentRegisteredUnit<TSnapshot> = {
      unitId,
      unitType,
      name: inferredName,
      snapshot: cloned,
    };
    units.set(unitId, entry as IAgentRegisteredUnit);
    embedRegistry.registerUnit(unitId, unitType, cloned, { alias: inferredName });
    return deepCloneSnapshot(entry);
  }

  function syncUpdatedUnit(unit: IAgentRegisteredUnit) {
    units.set(unit.unitId, unit);
    if (embedRegistry.getUnit(unit.unitId)) {
      embedRegistry.updateUnitSnapshot(unit.unitId, unit.snapshot);
    } else {
      embedRegistry.registerUnit(unit.unitId, unit.unitType, unit.snapshot, {
        alias: unit.name,
      });
    }
  }

  if (Array.isArray(initialUnits)) {
    for (const u of initialUnits) {
      registerUnit(u.unitId, u.unitType, u.snapshot, u.name);
    }
  } else if (initialUnits && typeof initialUnits === 'object') {
    for (const [unitId, spec] of Object.entries(initialUnits)) {
      registerUnit(unitId, spec.unitType, spec.snapshot, spec.name);
    }
  }

  return {
    worktreeManager,
    embedRegistry,
    registerUnit,

    getUnit<TSnapshot = unknown>(unitId: string) {
      const found = units.get(unitId);
      return found ? (deepCloneSnapshot(found) as IAgentRegisteredUnit<TSnapshot>) : undefined;
    },

    listTools() {
      return deepCloneSnapshot(MCP_TOOL_DEFINITIONS);
    },

    callTool(name: string, args: Record<string, unknown> = {}): IMcpToolCallResult {
      try {
        switch (name) {
          case 'unit_list': {
            const filterType = args.unitType as DesignerType | undefined;
            const items = Array.from(units.values())
              .filter((u) => !filterType || u.unitType === filterType)
              .map((u) => ({
                unitId: u.unitId,
                unitType: u.unitType,
                name: u.name ?? u.unitId,
              }));
            return okResult({ units: items, count: items.length });
          }

          case 'unit_inspect_health': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit) return errResult(`Unit "${unitId}" not found.`);
            const report = inspectUnitVisualHealth(unit.unitType, unit.snapshot);
            return okResult({ unitId, ...report });
          }

          case 'unit_compare': {
            const baseUnit = args.baseUnitId ? units.get(String(args.baseUnitId)) : undefined;
            const targetUnit = args.targetUnitId ? units.get(String(args.targetUnitId)) : undefined;
            const unitType =
              (args.unitType as DesignerType | undefined) ??
              baseUnit?.unitType ??
              targetUnit?.unitType;
            if (!unitType) {
              return errResult('unit_compare requires baseUnitId/targetUnitId or explicit unitType.');
            }
            const baseSnap = args.baseSnapshot ?? baseUnit?.snapshot;
            const targetSnap = args.targetSnapshot ?? targetUnit?.snapshot;
            if (baseSnap === undefined || targetSnap === undefined) {
              return errResult('Both base and target snapshots/units must be provided.');
            }
            const comparison = compareUnitSnapshots(unitType, baseSnap, targetSnap);
            return okResult(comparison);
          }

          case 'sheets_read_range': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'excel') {
              return errResult(`Excel unit "${unitId}" not found.`);
            }
            const rawRange = String(args.range ?? 'A1');
            const cleanRange = rawRange.replace(/\$/g, '').toUpperCase();
            const parsed = cleanRange.includes(':')
              ? parseA1Range(cleanRange)
              : (() => {
                  const single = a1ToCellCoords(cleanRange);
                  return single
                    ? {
                        startRow: single.row,
                        endRow: single.row,
                        startColumn: single.col,
                        endColumn: single.col,
                      }
                    : null;
                })();
            if (!parsed) {
              return errResult(`Invalid A1 range "${rawRange}".`);
            }
            const wb = unit.snapshot as Partial<IWorkbookData>;
            const { sheetKey, sheet } = resolveTargetWorksheet(
              wb,
              args.sheetId ? String(args.sheetId) : undefined
            );
            const values: unknown[][] = [];
            const formulas: Array<Array<string | null>> = [];
            for (let r = parsed.startRow; r <= parsed.endRow; r++) {
              const rowVals: unknown[] = [];
              const rowFormulas: Array<string | null> = [];
              for (let c = parsed.startColumn; c <= parsed.endColumn; c++) {
                const cell = sheet.cellData?.[r]?.[c];
                rowVals.push(cell?.v ?? null);
                rowFormulas.push(cell?.f ?? null);
              }
              values.push(rowVals);
              formulas.push(rowFormulas);
            }
            return okResult({
              unitId,
              sheetId: sheetKey,
              range: `${cellCoordsToA1(parsed.startRow, parsed.startColumn)}:${cellCoordsToA1(parsed.endRow, parsed.endColumn)}`,
              values,
              formulas,
            });
          }

          case 'sheets_write_cells': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'excel') {
              return errResult(`Excel unit "${unitId}" not found.`);
            }
            const wb = deepCloneSnapshot(unit.snapshot as Partial<IWorkbookData>);
            const writeRes = applyCellWritesToWorkbook(
              wb,
              args.sheetId ? String(args.sheetId) : undefined,
              args.cells
            );
            unit.snapshot = wb;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              sheetId: writeRes.sheetId,
              updatedCount: writeRes.updatedCount,
            });
          }

          case 'sheets_evaluate_formula': {
            const formula = String(args.formula ?? '');
            if (!formula) {
              return errResult('Formula expression is required.');
            }
            if (formula.includes('[') && formula.includes(']')) {
              const value = embedRegistry.evaluateCrossUnitFormula(formula);
              return okResult({ formula, value });
            }
            const unitId = args.unitId ? String(args.unitId) : Array.from(units.keys())[0];
            const unit = unitId ? units.get(unitId) : undefined;
            if (unit && unit.unitType === 'excel') {
              const wb = unit.snapshot as Partial<IWorkbookData>;
              const { sheet } = resolveTargetWorksheet(
                wb,
                args.sheetId ? String(args.sheetId) : undefined
              );
              const value = evaluateIntraSheetFormula(sheet, formula);
              return okResult({ unitId, formula, value });
            }
            const fallbackVal = embedRegistry.evaluateCrossUnitFormula(formula);
            return okResult({ formula, value: fallbackVal });
          }

          case 'docs_get_text_and_controls': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'word') {
              return errResult(`Word unit "${unitId}" not found.`);
            }
            const doc = unit.snapshot as IDocumentData;
            const paragraphs = extractDocParagraphs(doc);
            const controls = listDocSdtControls(doc);
            const formValues = extractDocFormValues(doc);
            const tables = listDocTables(doc);
            return okResult({
              unitId,
              title: doc.title,
              text: paragraphs.join('\n'),
              paragraphs,
              controls,
              formValues,
              tables,
            });
          }

          case 'docs_update_sdt_values': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'word') {
              return errResult(`Word unit "${unitId}" not found.`);
            }
            const valuesInput = (args.values ?? {}) as Record<string, string | boolean>;
            const clonedDoc = deepCloneSnapshot(unit.snapshot as IDocumentData);
            const { updatedControls } = applySdtUpdatesToDoc(clonedDoc, valuesInput);
            unit.snapshot = clonedDoc;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              updatedControls,
              formValues: extractDocFormValues(clonedDoc),
            });
          }

          case 'pdfs_list_elements': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'pdf') {
              return errResult(`PDF unit "${unitId}" not found.`);
            }
            const pdf = unit.snapshot as IPdfUnitData;
            const filterPage = args.pageId ? String(args.pageId) : undefined;
            const pageIds = filterPage
              ? [filterPage]
              : (pdf.document?.pageOrder ?? Object.keys(pdf.editState?.elementsByPage ?? {}));
            const elements: Array<{ pageId: string; element: IPdfPageElement }> = [];
            for (const pid of pageIds) {
              const pageMap = pdf.editState?.elementsByPage?.[pid] ?? {};
              const order = pdf.editState?.elementOrderByPage?.[pid] ?? Object.keys(pageMap);
              for (const eid of order) {
                if (pageMap[eid]) {
                  elements.push({ pageId: pid, element: deepCloneSnapshot(pageMap[eid]) });
                }
              }
            }
            return okResult({
              unitId,
              pageCount: pdf.document?.pageOrder?.length ?? pageIds.length,
              elements,
            });
          }

          case 'pdfs_add_or_update_element': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'pdf') {
              return errResult(`PDF unit "${unitId}" not found.`);
            }
            const rawEl = args.element as Partial<IPdfPageElement> | undefined;
            if (!rawEl || typeof rawEl !== 'object') {
              return errResult('pdfs_add_or_update_element requires an element object.');
            }

            const pdf = deepCloneSnapshot(unit.snapshot as IPdfUnitData);
            const pageId =
              (args.pageId ? String(args.pageId) : undefined) ??
              pdf.document?.pageOrder?.[0] ??
              Object.keys(pdf.document?.pages ?? {})[0] ??
              'page-1';

            pdf.document = pdf.document ?? {
              pageSize: { width: 595.28, height: 841.89, preset: 'A4' },
              pages: { [pageId]: { id: pageId, title: 'Page 1' } },
              pageOrder: [pageId],
            };
            if (!pdf.document.pages[pageId]) {
              pdf.document.pages[pageId] = { id: pageId, title: pageId };
              pdf.document.pageOrder.push(pageId);
            }

            pdf.editState = pdf.editState ?? { elementsByPage: {}, elementOrderByPage: {} };
            pdf.editState.elementsByPage[pageId] = pdf.editState.elementsByPage[pageId] ?? {};
            pdf.editState.elementOrderByPage[pageId] =
              pdf.editState.elementOrderByPage[pageId] ?? [];

            const existing = rawEl.id ? pdf.editState.elementsByPage[pageId][rawEl.id] : undefined;
            let finalElement: IPdfPageElement;
            if (existing) {
              finalElement = {
                ...existing,
                ...deepCloneSnapshot(rawEl),
                transform: {
                  ...existing.transform,
                  ...(rawEl.transform ?? {}),
                },
              } as IPdfPageElement;
            } else {
              const elType = (rawEl.type ?? PdfElementType.TEXT) as PdfElementType;
              finalElement = createDefaultElement(elType, rawEl);
            }

            pdf.editState.elementsByPage[pageId][finalElement.id] = finalElement;
            if (!pdf.editState.elementOrderByPage[pageId].includes(finalElement.id)) {
              pdf.editState.elementOrderByPage[pageId].push(finalElement.id);
            }

            unit.snapshot = pdf;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              pageId,
              elementId: finalElement.id,
              action: existing ? 'updated' : 'added',
              element: deepCloneSnapshot(finalElement),
            });
          }

          case 'worktree_create_and_commit': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit) {
              return errResult(`Unit "${unitId}" not found.`);
            }
            const requestedWtId = args.worktreeId ? String(args.worktreeId) : undefined;
            let wtRecord;
            try {
              wtRecord = requestedWtId ? worktreeManager.getWorktree(requestedWtId) : undefined;
            } catch {
              wtRecord = undefined;
            }

            if (!wtRecord) {
              wtRecord = worktreeManager.createWorktree({
                id: requestedWtId,
                unitId: unit.unitId,
                unitType: unit.unitType,
                baselineSnapshot: unit.snapshot,
                author: args.author ? String(args.author) : 'mcp-agent',
              });
            }

            let nextDraft = args.snapshot
              ? deepCloneSnapshot(args.snapshot)
              : deepCloneSnapshot(wtRecord.draftSnapshot);

            if (args.cellWrites && unit.unitType === 'excel') {
              applyCellWritesToWorkbook(
                nextDraft as Partial<IWorkbookData>,
                args.sheetId ? String(args.sheetId) : undefined,
                args.cellWrites
              );
            }
            if (args.sdtValues && unit.unitType === 'word') {
              applySdtUpdatesToDoc(
                nextDraft as IDocumentData,
                args.sdtValues as Record<string, string | boolean>
              );
            }

            if (args.snapshot || args.cellWrites || args.sdtValues) {
              wtRecord = worktreeManager.commit(
                wtRecord.id,
                nextDraft,
                args.summary ? String(args.summary) : 'Agent draft commit',
                args.author ? String(args.author) : undefined
              );
            }

            if (args.markReady === true) {
              wtRecord = worktreeManager.markReady(wtRecord.id);
            }

            return okResult({
              worktreeId: wtRecord.id,
              unitId: wtRecord.unitId,
              status: wtRecord.status,
              baselineRevision: wtRecord.baselineRevision,
              draftHeadRevision: wtRecord.draftHeadRevision,
              readyHeadRevision: wtRecord.readyHeadRevision,
            });
          }

          case 'worktree_preview_and_merge': {
            const worktreeId = String(args.worktreeId ?? '');
            const wt = worktreeManager.getWorktree(worktreeId);
            const unit = units.get(wt.unitId);
            if (!unit) {
              return errResult(`Host trunk unit "${wt.unitId}" not found.`);
            }

            const preview = worktreeManager.evaluateUnitMerge(worktreeId, unit.snapshot);
            const previewOnly = args.previewOnly === true || args.merge === false;
            if (previewOnly) {
              return okResult({
                worktreeId,
                unitId: wt.unitId,
                merged: false,
                status: wt.status,
                canAutoMerge: preview.canAutoMerge,
                appliedChanges: preview.appliedChanges,
                conflicts: preview.conflicts,
              });
            }

            const strategy = (args.conflictStrategy ?? 'fail') as WorktreeConflictStrategy;
            const mergeRes = worktreeManager.mergeWorktree(worktreeId, unit.snapshot, {
              conflictStrategy: strategy,
            });

            if (mergeRes.merged) {
              unit.snapshot = deepCloneSnapshot(mergeRes.mergedSnapshot);
              syncUpdatedUnit(unit);
            }

            return okResult({
              worktreeId,
              unitId: wt.unitId,
              merged: mergeRes.merged,
              status: mergeRes.status,
              canAutoMerge: preview.canAutoMerge,
              appliedChanges: mergeRes.appliedChanges,
              conflicts: mergeRes.conflicts,
            });
          }

          default:
            return errResult(`Unknown MCP tool: "${name}"`);
        }
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        return errResult(msg);
      }
    },
  };
}
