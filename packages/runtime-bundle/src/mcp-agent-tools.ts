import {
  CellValueType,
  generateRandomId,
  type ICellData,
  type IDocumentData,
  type IWorkbookData,
  type IWorksheetData,
} from '@univerjs/core';
import {
  type BaseAutomationTriggerType,
  type BaseCellValue,
  type BaseFieldType,
  computeBasePivotView,
  type IBaseField,
  type IBaseFieldConfig,
  type IBaseFilterRule,
  type IBasePivotViewConfig,
  type IBaseRecord,
  type IBaseSortRule,
  type IBaseTable,
  type IBaseUnitData,
  isComputedBaseField,
  queryBaseTableView,
  runBaseAutomationsInPlaceSync,
} from '@yudaocode/univer-bases';
import {
  type BoardElementType,
  type BoardMindmapDirection,
  computeBoardVotingLeaderboard,
  createDefaultBoardElement,
  detectMermaidDiagramType,
  exportBoardToMermaid,
  type FlowchartDirection,
  type IBoardElement,
  type IBoardUnitData,
  layoutBoardMindmap,
  parseMermaidToBoardElements,
} from '@yudaocode/univer-boards';
import {
  buildSdtPropertiesFromSpec,
  computeSdtVisualStyle,
  evaluateComputedSdtControlsInPlace,
  extractDocFormValues,
  formatSdtDisplayText,
  importMarkdownToDocData,
  listDocSdtControls,
  listDocTables,
  matchSdtHighlightRule,
  spliceDocumentBodySpan,
} from '@yudaocode/univer-docs';
import {
  convertPdfUnitToCsv,
  convertPdfUnitToDocxBytes,
  convertPdfUnitToPptxBytes,
  convertPdfUnitToXlsxBytes,
  createDefaultElement,
  extractPdfFormValues,
  fillPdfFormValues,
  type IPdfCropBox,
  type IPdfNativeTextSpan,
  type IPdfPage,
  type IPdfPageElement,
  type IPdfTextElement,
  type IPdfTextStyle,
  type IPdfUnitData,
  PdfElementType,
  type PdfPageRotation,
  validatePdfFormFields,
  validatePdfTemplateVariables,
} from '@yudaocode/univer-pdfs';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  evaluateBasicSheetFormulas,
  evaluateSafeArithmetic,
  parseA1Range,
} from '@yudaocode/univer-sheets';
import {
  compileSlidesWithDataset,
  createDefaultSlideLayouts,
  createDefaultSlideUnitData,
  createElementsFromLayout,
  findLayoutByTypeOrId,
  type ISlideElement,
  type ISlidePage,
  type ISlideTextElement,
  type ISlideTransition,
  type ISlideUnitData,
  SLIDE_SIZE_PRESETS,
  SLIDE_THEME_PRESETS,
  type SlideElementType,
  syncTextAndParagraphs,
} from '@yudaocode/univer-slides';
import { createEmbedRegistry, type IEmbedRegistry } from './embed-manager';
import {
  compareUnitSnapshots,
  deepCloneSnapshot,
  extractDocParagraphs,
  prepareUnitComparison,
  type UnitDiffChangeType,
} from './history-compare';
import type { DesignerType } from './types';
import {
  inspectBoardConnectorRouteLint,
  inspectSlideGlyphInkLint,
  inspectUnitVisualHealth,
  type IScreenshotBounds,
  renderUnitScreenshotSvg,
} from './visual-inspection';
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

export interface IPdfWorktreeElementWrite {
  pageIndex?: number;
  pageId?: string;
  elementId?: string;
  fieldKey?: string;
  patch: Record<string, unknown>;
}

function ensurePdfStructure(pdf: IPdfUnitData): IPdfUnitData {
  const fallbackPageId =
    pdf.document?.pageOrder?.[0] ?? Object.keys(pdf.document?.pages ?? {})[0] ?? 'page-1';
  pdf.document = pdf.document ?? {
    pageSize: { width: 595.28, height: 841.89, preset: 'A4' },
    pages: { [fallbackPageId]: { id: fallbackPageId, title: 'Page 1' } },
    pageOrder: [fallbackPageId],
  };
  if (pdf.document.pageOrder.length === 0) {
    const keys = Object.keys(pdf.document.pages);
    if (keys.length > 0) {
      pdf.document.pageOrder = [...keys];
    } else {
      pdf.document.pages[fallbackPageId] = { id: fallbackPageId, title: 'Page 1' };
      pdf.document.pageOrder = [fallbackPageId];
    }
  }
  pdf.editState = pdf.editState ?? { elementsByPage: {}, elementOrderByPage: {} };
  pdf.editState.elementsByPage = pdf.editState.elementsByPage ?? {};
  pdf.editState.elementOrderByPage = pdf.editState.elementOrderByPage ?? {};
  return pdf;
}

function applyPdfElementWritesToUnit(
  pdf: IPdfUnitData,
  writes: IPdfWorktreeElementWrite[]
): { updatedElementIds: string[] } {
  ensurePdfStructure(pdf);
  const updatedElementIds: string[] = [];

  for (const item of writes) {
    if (!item || typeof item !== 'object' || !item.patch || typeof item.patch !== 'object') {
      continue;
    }

    const candidatePageIds: string[] = item.pageId
      ? [item.pageId]
      : typeof item.pageIndex === 'number' && pdf.document.pageOrder[item.pageIndex]
        ? [pdf.document.pageOrder[item.pageIndex]]
        : pdf.document.pageOrder;

    let matchedPageId: string | undefined;
    let matchedElement: IPdfPageElement | undefined;

    for (const pid of candidatePageIds) {
      const pageEls = pdf.editState.elementsByPage[pid] ?? {};
      if (item.elementId && pageEls[item.elementId]) {
        matchedPageId = pid;
        matchedElement = pageEls[item.elementId];
        break;
      }
      if (item.fieldKey) {
        const byField = Object.values(pageEls).find(
          (el) =>
            el.fieldKey === item.fieldKey ||
            el.formFieldName === item.fieldKey ||
            el.bindingField === item.fieldKey ||
            el.name === item.fieldKey
        );
        if (byField) {
          matchedPageId = pid;
          matchedElement = byField;
          break;
        }
      }
    }

    const targetPageId = matchedPageId ?? candidatePageIds[0] ?? pdf.document.pageOrder[0];
    if (!pdf.document.pages[targetPageId]) {
      pdf.document.pages[targetPageId] = { id: targetPageId, title: targetPageId };
      if (!pdf.document.pageOrder.includes(targetPageId)) {
        pdf.document.pageOrder.push(targetPageId);
      }
    }
    pdf.editState.elementsByPage[targetPageId] = pdf.editState.elementsByPage[targetPageId] ?? {};
    pdf.editState.elementOrderByPage[targetPageId] =
      pdf.editState.elementOrderByPage[targetPageId] ?? [];

    const clonedPatch = deepCloneSnapshot(item.patch);
    if (matchedElement) {
      const existingStyle = (matchedElement as unknown as { style?: Record<string, unknown> }).style;
      const patchStyle = clonedPatch.style as Record<string, unknown> | undefined;
      const updated = {
        ...matchedElement,
        ...clonedPatch,
        id: matchedElement.id,
        transform: {
          ...matchedElement.transform,
          ...((clonedPatch.transform as Record<string, unknown> | undefined) ?? {}),
        },
        ...(existingStyle || patchStyle
          ? { style: { ...(existingStyle ?? {}), ...(patchStyle ?? {}) } }
          : {}),
      } as IPdfPageElement;
      pdf.editState.elementsByPage[targetPageId][updated.id] = updated;
      if (!pdf.editState.elementOrderByPage[targetPageId].includes(updated.id)) {
        pdf.editState.elementOrderByPage[targetPageId].push(updated.id);
      }
      updatedElementIds.push(updated.id);
    } else {
      const elType = ((clonedPatch.type as PdfElementType | undefined) ??
        PdfElementType.TEXT) as PdfElementType;
      const created = createDefaultElement(elType, {
        ...(item.elementId ? { id: item.elementId } : {}),
        ...(item.fieldKey ? { fieldKey: item.fieldKey } : {}),
        ...(clonedPatch as Partial<IPdfPageElement>),
      });
      pdf.editState.elementsByPage[targetPageId][created.id] = created;
      if (!pdf.editState.elementOrderByPage[targetPageId].includes(created.id)) {
        pdf.editState.elementOrderByPage[targetPageId].push(created.id);
      }
      updatedElementIds.push(created.id);
    }
  }

  return { updatedElementIds };
}

function applyPdfFormValuesToUnitInPlace(
  pdf: IPdfUnitData,
  values: Record<string, string | boolean>
): IPdfUnitData {
  ensurePdfStructure(pdf);
  const filled = fillPdfFormValues(pdf, values);
  // Also match direct element.id keys if caller keyed by elementId instead of fieldKey
  for (const pid of filled.document.pageOrder) {
    const pageEls = filled.editState.elementsByPage[pid] ?? {};
    for (const [eid, el] of Object.entries(pageEls)) {
      if (!(eid in values)) continue;
      const val = values[eid];
      if (el.type === PdfElementType.CHECKBOX || el.type === PdfElementType.CIRCLE_MARK) {
        el.checked = Boolean(val) && val !== 'false';
      } else if (
        el.type === PdfElementType.RADIO_GROUP ||
        el.type === PdfElementType.SELECT ||
        el.type === PdfElementType.DATE_TIME
      ) {
        el.value = String(val);
      } else if (el.type === PdfElementType.TEXT) {
        el.content = String(val);
      }
    }
  }
  return filled;
}

export interface IBaseWorktreeRecordWrite {
  tableId?: string;
  recordId?: string;
  cells: Record<string, BaseCellValue>;
}

export interface ISlideWorktreeElementWrite {
  slideId?: string;
  slideIndex?: number;
  elementId?: string;
  patch: Record<string, unknown>;
}

function resolveTargetBaseTable(
  base: IBaseUnitData,
  requestedTableId?: string
): IBaseTable | undefined {
  const tables = base.tables ?? {};
  if (requestedTableId) {
    return (
      tables[requestedTableId] ??
      Object.values(tables).find((t) => t?.id === requestedTableId || t?.name === requestedTableId)
    );
  }
  const activeId = base.activeTableId || base.tableOrder?.[0] || Object.keys(tables)[0];
  return activeId ? tables[activeId] : undefined;
}

function upsertBaseRecordInTable(
  base: IBaseUnitData,
  table: IBaseTable,
  recordId: string | undefined,
  cellsInput: Record<string, unknown>,
  runAutomations = true
): { recordId: string; action: 'inserted' | 'updated'; changedFieldIds: string[]; automationLogsCount: number } {
  const now = new Date().toISOString().replace('T', ' ').slice(0, 19);
  const existing = recordId ? table.records[recordId] : undefined;
  const resolvedCells: Record<string, BaseCellValue> = existing ? { ...existing.cells } : {};
  const previousCells: Record<string, BaseCellValue> = existing ? { ...existing.cells } : {};
  const changedFieldIds: string[] = [];

  for (const [k, v] of Object.entries(cellsInput)) {
    const field =
      table.fields[k] ?? Object.values(table.fields).find((f) => f?.name === k);
    if (!field || isComputedBaseField(field.type)) continue;
    resolvedCells[field.id] = v as BaseCellValue;
    changedFieldIds.push(field.id);
  }

  let finalId: string;
  let action: 'inserted' | 'updated';
  if (existing) {
    existing.cells = resolvedCells;
    existing.lastModifiedTime = now;
    finalId = existing.id;
    action = 'updated';
  } else {
    finalId = recordId || `rec_${generateRandomId(6)}`;
    const autoNum = table.nextAutoNumber ?? table.recordOrder.length + 1;
    table.nextAutoNumber = autoNum + 1;
    const created: IBaseRecord = {
      id: finalId,
      cells: resolvedCells,
      createdTime: now,
      lastModifiedTime: now,
      autoNumber: autoNum,
    };
    table.records[finalId] = created;
    if (!table.recordOrder.includes(finalId)) {
      table.recordOrder.push(finalId);
    }
    action = 'inserted';
  }

  base.rev = (base.rev ?? 1) + 1;
  let automationLogsCount = 0;
  if (runAutomations && (base.automations?.length ?? 0) > 0) {
    const autoRes = runBaseAutomationsInPlaceSync(base, {
      trigger: action === 'inserted' ? 'recordCreated' : 'recordUpdated',
      tableId: table.id,
      recordId: finalId,
      changedFieldIds,
      ...(action === 'updated' ? { previousCells } : {}),
    });
    automationLogsCount = autoRes.logs.length;
  }

  return { recordId: finalId, action, changedFieldIds, automationLogsCount };
}

function buildDefaultSlideElement(
  type: SlideElementType,
  patch: Record<string, unknown>
): ISlideElement {
  const id = typeof patch.id === 'string' && patch.id ? patch.id : `el-${generateRandomId(6)}`;
  const baseBox = {
    id,
    x: typeof patch.x === 'number' ? patch.x : 80,
    y: typeof patch.y === 'number' ? patch.y : 120,
    width: typeof patch.width === 'number' ? patch.width : 360,
    height: typeof patch.height === 'number' ? patch.height : 120,
  };

  if (type === 'shape') {
    return {
      ...baseBox,
      type: 'shape',
      shapeType: 'roundRect',
      fillColor: '#dbeafe',
      strokeColor: '#2563eb',
      strokeWidth: 2,
      text: '',
      ...(deepCloneSnapshot(patch) as Partial<ISlideElement>),
      id,
    } as ISlideElement;
  }
  if (type === 'table') {
    return {
      ...baseBox,
      type: 'table',
      rows: 2,
      cols: 2,
      colWidths: [180, 180],
      rowHeights: [36, 36],
      cells: [
        [{ text: '列 1', bold: true }, { text: '列 2', bold: true }],
        [{ text: '' }, { text: '' }],
      ],
      headerRow: true,
      ...(deepCloneSnapshot(patch) as Partial<ISlideElement>),
      id,
    } as ISlideElement;
  }
  if (type === 'chart') {
    return {
      ...baseBox,
      type: 'chart',
      chartType: 'column',
      categories: ['Q1', 'Q2', 'Q3', 'Q4'],
      series: [{ name: '指标', values: [120, 160, 190, 240] }],
      ...(deepCloneSnapshot(patch) as Partial<ISlideElement>),
      id,
    } as ISlideElement;
  }
  if (type === 'video' || type === 'audio') {
    return {
      ...baseBox,
      type,
      src: typeof patch.src === 'string' ? patch.src : '',
      ...(deepCloneSnapshot(patch) as Partial<ISlideElement>),
      id,
    } as ISlideElement;
  }

  const textEl: ISlideTextElement = syncTextAndParagraphs({
    ...baseBox,
    type: 'text',
    text: typeof patch.text === 'string' ? patch.text : '',
    fontSize: typeof patch.fontSize === 'number' ? patch.fontSize : 18,
    color: typeof patch.color === 'string' ? patch.color : '#0f172a',
    ...(deepCloneSnapshot(patch) as Partial<ISlideTextElement>),
    id,
  });
  return textEl;
}

function upsertSlideElementOnPage(
  deck: ISlideUnitData,
  slideIdOrIndex: string | number | undefined,
  rawPatch: Record<string, unknown>
): { slideId: string; elementId: string; action: 'added' | 'updated'; element: ISlideElement } {
  const slideOrder = deck.slideOrder ?? Object.keys(deck.slides ?? {});
  const resolvedSlideId =
    typeof slideIdOrIndex === 'number'
      ? slideOrder[slideIdOrIndex]
      : typeof slideIdOrIndex === 'string' && slideIdOrIndex
        ? slideIdOrIndex
        : deck.activeSlideId || slideOrder[0];

  const slide = resolvedSlideId ? deck.slides?.[resolvedSlideId] : undefined;
  if (!slide || !resolvedSlideId) {
    throw new Error(`Slide "${String(slideIdOrIndex ?? '')}" not found in deck.`);
  }
  slide.elements = slide.elements ?? {};
  slide.elementOrder = slide.elementOrder ?? [];

  const targetId = typeof rawPatch.id === 'string' ? rawPatch.id : undefined;
  const existing = targetId ? slide.elements[targetId] : undefined;
  let finalEl: ISlideElement;
  if (existing) {
    const merged = {
      ...existing,
      ...deepCloneSnapshot(rawPatch),
      id: existing.id,
    } as ISlideElement;
    finalEl = merged.type === 'text' ? syncTextAndParagraphs(merged) : merged;
  } else {
    const elType = ((rawPatch.type as SlideElementType | undefined) ?? 'text') as SlideElementType;
    finalEl = buildDefaultSlideElement(elType, rawPatch);
  }

  slide.elements[finalEl.id] = finalEl;
  if (!slide.elementOrder.includes(finalEl.id)) {
    slide.elementOrder.push(finalEl.id);
  }
  deck.rev = (deck.rev ?? 1) + 1;
  return {
    slideId: resolvedSlideId,
    elementId: finalEl.id,
    action: existing ? 'updated' : 'added',
    element: deepCloneSnapshot(finalEl),
  };
}

function upsertBoardElementsInPlace(
  board: IBoardUnitData,
  items: Array<Record<string, unknown>>
): { elementIds: string[] } {
  board.elements = board.elements ?? {};
  board.elementOrder = board.elementOrder ?? [];
  const elementIds: string[] = [];

  for (const raw of items) {
    if (!raw || typeof raw !== 'object') continue;
    const rawId = typeof raw.id === 'string' && raw.id ? raw.id : undefined;
    const existing = rawId ? board.elements[rawId] : undefined;
    let finalEl: IBoardElement;
    if (existing) {
      finalEl = {
        ...existing,
        ...deepCloneSnapshot(raw),
        id: existing.id,
      } as IBoardElement;
    } else {
      const elType = ((raw.type as BoardElementType | undefined) ?? 'sticky') as BoardElementType;
      const defaults = createDefaultBoardElement(elType, {
        x: typeof raw.x === 'number' ? raw.x : 120,
        y: typeof raw.y === 'number' ? raw.y : 120,
        ...(raw as Partial<IBoardElement>),
      });
      finalEl = {
        ...defaults,
        ...deepCloneSnapshot(raw),
        id: rawId ?? defaults.id,
      } as IBoardElement;
    }
    board.elements[finalEl.id] = finalEl;
    if (!board.elementOrder.includes(finalEl.id)) {
      board.elementOrder.push(finalEl.id);
    }
    elementIds.push(finalEl.id);
  }

  board.rev = (board.rev ?? 1) + 1;
  return { elementIds };
}

export type UniverApiPackageName =
  | '@univerjs/core'
  | '@univerjs/sheets'
  | '@univerjs/docs'
  | '@yudaocode/univer-sheets'
  | '@yudaocode/univer-docs'
  | '@yudaocode/univer-pdfs'
  | '@yudaocode/univer-bases'
  | '@yudaocode/univer-slides'
  | '@yudaocode/univer-boards'
  | '@yudaocode/univer-runtime-bundle';

export interface IUniverFacadeApiCatalogEntry {
  package: UniverApiPackageName;
  owner: string;
  name: string;
  signature: string;
  description: string;
  tags: string[];
}

export const UNIVER_FACADE_API_CATALOG: ReadonlyArray<IUniverFacadeApiCatalogEntry> = [
  // Core @univerjs/* & Shared Pro Facade Symbols
  {
    package: '@univerjs/core',
    owner: 'FUniver',
    name: 'createWorkbook',
    signature: 'createWorkbook(data: Partial<IWorkbookData>, options?: ICreateUnitOptions): FWorkbook',
    description: 'Creates a standard Univer spreadsheet workbook unit and returns its FWorkbook facade.',
    tags: ['core', 'sheets', 'workbook', 'create', 'facade'],
  },
  {
    package: '@univerjs/core',
    owner: 'FUniver',
    name: 'getActiveWorkbook',
    signature: 'getActiveWorkbook(): FWorkbook | null',
    description: 'Returns the currently focused FWorkbook facade instance, or null when none is active.',
    tags: ['core', 'sheets', 'workbook', 'active', 'facade'],
  },
  {
    package: '@univerjs/core',
    owner: 'FUniver',
    name: 'getActiveDocument',
    signature: 'getActiveDocument(): FDocument | null',
    description: 'Returns the currently focused FDocument facade instance, or null when none is active.',
    tags: ['core', 'docs', 'document', 'active', 'facade'],
  },
  {
    package: '@univerjs/core',
    owner: 'FUniver',
    name: 'getCollaboration',
    signature: 'getCollaboration(): FCollaboration',
    description: 'Returns the shared FCollaboration facade for collaborative unit loading, status inspection, flush, and presence.',
    tags: ['core', 'collaboration', 'presence', 'sync', 'facade'],
  },
  {
    package: '@univerjs/core',
    owner: 'FUniver',
    name: 'compareUnitData',
    signature: 'compareUnitData(input: IUnitComparisonInput, query?: IUnitComparisonQueryOptions): IUnitComparisonQueryResult',
    description: 'Runs semantic unit comparison across leftData and rightData snapshots with pagination, scopes, coverage, and diagnostics.',
    tags: ['core', 'compare', 'diff', 'history', 'facade'],
  },
  {
    package: '@univerjs/core',
    owner: 'FUniver',
    name: 'createEmbed',
    signature: 'createEmbed<TChild = unknown>(options: ICanonicalCreateEmbedInput | IFacadeCreateEmbedOptions): FEmbed<TChild>',
    description: 'Creates a cross-document embed across SheetFloating, SheetTab, DocBlock, SlideFloating, SlidePage, BoardFloating, or BaseTable surfaces.',
    tags: ['core', 'embed', 'cross-unit', 'surface', 'facade'],
  },
  {
    package: '@univerjs/core',
    owner: 'FUniver',
    name: 'getNetwork',
    signature: 'getNetwork(): FNetwork',
    description: 'Returns the FNetwork HTTP and SSE client facade (get, post, put, delete, patch, getSSE).',
    tags: ['core', 'network', 'http', 'sse', 'facade'],
  },
  {
    package: '@univerjs/sheets',
    owner: 'FWorkbook',
    name: 'getActiveSheet',
    signature: 'getActiveSheet(): FWorksheet',
    description: 'Returns the active FWorksheet in the workbook.',
    tags: ['sheets', 'workbook', 'worksheet', 'active', 'facade'],
  },
  {
    package: '@univerjs/sheets',
    owner: 'FWorkbook',
    name: 'getSheetByName',
    signature: 'getSheetByName(name: string): FWorksheet | null',
    description: 'Finds a worksheet in the workbook by its display name.',
    tags: ['sheets', 'workbook', 'worksheet', 'lookup', 'facade'],
  },
  {
    package: '@univerjs/sheets',
    owner: 'FWorksheet',
    name: 'getRange',
    signature: 'getRange(a1NotationOrRow: string | number, column?: number, numRows?: number, numColumns?: number): FRange',
    description: 'Resolves a rectangular cell range on the worksheet by A1 notation or 0-based coordinates.',
    tags: ['sheets', 'worksheet', 'range', 'a1', 'cells', 'facade'],
  },
  {
    package: '@univerjs/sheets',
    owner: 'FRange',
    name: 'setValue',
    signature: 'setValue(value: CellValue | ICellData): Promise<boolean> | boolean',
    description: 'Sets the value or formula of the top-left cell (or all cells) in the range.',
    tags: ['sheets', 'range', 'cell', 'write', 'value', 'facade'],
  },
  {
    package: '@univerjs/sheets',
    owner: 'FRange',
    name: 'setValues',
    signature: 'setValues(values: Array<Array<CellValue | ICellData>>): Promise<boolean> | boolean',
    description: 'Writes a 2D matrix of cell values or formulas into the range.',
    tags: ['sheets', 'range', 'matrix', 'write', 'values', 'facade'],
  },
  {
    package: '@univerjs/sheets',
    owner: 'FRange',
    name: 'getValues',
    signature: 'getValues(): Array<Array<Nullable<CellValue>>>',
    description: 'Reads the 2D matrix of evaluated cell values in the range.',
    tags: ['sheets', 'range', 'read', 'values', 'facade'],
  },
  {
    package: '@univerjs/docs',
    owner: 'FDocument',
    name: 'appendText',
    signature: 'appendText(text: string): Promise<boolean> | boolean',
    description: 'Appends plain text to the end of the document body.',
    tags: ['docs', 'document', 'text', 'append', 'facade'],
  },
  {
    package: '@yudaocode/univer-slides',
    owner: 'FPresentation',
    name: 'getSlides',
    signature: 'getSlides(): FSlide[]',
    description: 'Returns the ordered list of FSlide page facades in the presentation.',
    tags: ['slides', 'presentation', 'pages', 'facade'],
  },
  {
    package: '@yudaocode/univer-slides',
    owner: 'FSlide',
    name: 'insertShape',
    signature: 'insertShape(shapeType: string, options?: Record<string, unknown>): FPageElement',
    description: 'Inserts a vector shape element onto the slide page.',
    tags: ['slides', 'slide', 'shape', 'insert', 'facade'],
  },
  {
    package: '@yudaocode/univer-bases',
    owner: 'FBase',
    name: 'getTables',
    signature: 'getTables(): FBaseTable[]',
    description: 'Returns all relational FBaseTable instances in the Base unit.',
    tags: ['bases', 'table', 'list', 'facade'],
  },
  {
    package: '@yudaocode/univer-bases',
    owner: 'FBaseTable',
    name: 'insertRecord',
    signature: 'insertRecord(cells: Record<string, BaseCellValue>): FBaseTableRecord',
    description: 'Inserts a new record row into the Base table.',
    tags: ['bases', 'table', 'record', 'insert', 'facade'],
  },
  {
    package: '@yudaocode/univer-boards',
    owner: 'FBoard',
    name: 'insertMermaidAsync',
    signature: 'insertMermaidAsync(mermaidCode: string, options?: Record<string, unknown>): Promise<boolean>',
    description: 'Parses Mermaid diagram syntax and inserts editable shapes and connectors onto the board.',
    tags: ['boards', 'mermaid', 'diagram', 'insert', 'facade'],
  },
  // @yudaocode/univer-sheets
  {
    package: '@yudaocode/univer-sheets',
    owner: 'FUniver',
    name: 'createEnterpriseWorkbook',
    signature:
      'createEnterpriseWorkbook(data?: Partial<IWorkbookData>, metadata?: ISheetTemplateMetadata, options?: ICreateUnitOptions): FEnterpriseWorkbook',
    description:
      'Creates a multi-sheet Univer workbook unit with dataset bindings, dictionaries, and enterprise report metadata.',
    tags: ['excel', 'workbook', 'create', 'template', 'dataset'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'FUniver',
    name: 'getActiveEnterpriseWorkbook',
    signature: 'getActiveEnterpriseWorkbook(): FEnterpriseWorkbook | null',
    description: 'Returns the active FEnterpriseWorkbook facade instance for the focused spreadsheet unit.',
    tags: ['excel', 'workbook', 'active', 'facade'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'FEnterpriseWorkbook',
    name: 'compileWithDataset',
    signature:
      'compileWithDataset(data: Record<string, unknown>, options?: ICompileWorkbookOptions): IWorkbookData',
    description:
      'Expands vertical/horizontal list bindings, LoopBlocks, cross-tabs, subtotals, and dynamic formulas against runtime dataset records.',
    tags: ['excel', 'dataset', 'compile', 'expand', 'report', 'crosstab'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'FEnterpriseWorkbook',
    name: 'exportXlsx',
    signature:
      'exportXlsx(data?: Record<string, unknown>, options?: { target?: SheetIoTarget }): Promise<Uint8Array>',
    description:
      'Exports the workbook (optionally compiled with dataset records) to standard OOXML .xlsx bytes.',
    tags: ['excel', 'xlsx', 'export', 'io'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'FEnterpriseWorkbook',
    name: 'exportPdf',
    signature:
      'exportPdf(data?: Record<string, unknown>, printOptions?: ISheetPdfExportOptions, options?: { target?: SheetIoTarget }): Promise<Uint8Array>',
    description:
      'Renders and paginates the workbook with repeating headers, page breaks, and watermarks to PDF bytes.',
    tags: ['excel', 'pdf', 'print', 'export'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'Module',
    name: 'exportWorkbookToLegacyXlsBytes',
    signature: 'exportWorkbookToLegacyXlsBytes(workbookData: IWorkbookData): Uint8Array',
    description: 'Encodes a workbook snapshot to legacy BIFF8 .xls binary format.',
    tags: ['excel', 'xls', 'biff8', 'legacy', 'export'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'Module',
    name: 'exportSheetToDocxBytes',
    signature: 'exportSheetToDocxBytes(workbookData: IWorkbookData, sheetId?: string): Uint8Array',
    description: 'Exports a worksheet grid with merged cells and borders into a Word .docx table document.',
    tags: ['excel', 'docx', 'word', 'export', 'table'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'FEnterpriseWorkbook',
    name: 'generatePivotTable',
    signature: 'generatePivotTable(config: ISheetPivotConfig, sourceSheetId?: string): string | null',
    description:
      'Builds a multi-dimensional Pivot Table worksheet with subtotals, calculated fields, date/number grouping, and optional linked Pivot Chart.',
    tags: ['excel', 'pivot', 'bi', 'analytics', 'chart'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'FEnterpriseWorkbook',
    name: 'goalSeek',
    signature: 'goalSeek(options: ISheetGoalSeekOptions): ISheetGoalSeekResult',
    description:
      'Solves single-variable formula target values using numerical secant/bisection iteration on a worksheet.',
    tags: ['excel', 'formula', 'goalseek', 'what-if', 'solver'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'FEnterpriseWorkbook',
    name: 'validateFillForm',
    signature: 'validateFillForm(sheetId?: string): ISheetFillValidationResult',
    description:
      'Validates online data-entry cells against required rules, numeric bounds, regex patterns, uniqueness, and enterprise presets.',
    tags: ['excel', 'form', 'fill', 'validation', 'data-entry'],
  },
  {
    package: '@yudaocode/univer-sheets',
    owner: 'FEnterpriseWorkbook',
    name: 'getFillChangeset',
    signature: 'getFillChangeset(sheetId?: string): ISheetFillChangeset',
    description:
      'Computes inserted, updated, and deleted row records relative to the data-entry fill baseline.',
    tags: ['excel', 'form', 'fill', 'changeset', 'diff'],
  },
  // @yudaocode/univer-docs
  {
    package: '@yudaocode/univer-docs',
    owner: 'FUniver',
    name: 'createEnterpriseDoc',
    signature:
      'createEnterpriseDoc(data?: Partial<IDocumentData>, metadata?: IDocTemplateMetadata, options?: ICreateUnitOptions): FEnterpriseDoc',
    description:
      'Creates a structured Word/EMR document unit supporting SDT content controls, track changes, and dataset mail-merge.',
    tags: ['word', 'docs', 'create', 'sdt', 'emr', 'contract'],
  },
  {
    package: '@yudaocode/univer-docs',
    owner: 'FEnterpriseDoc',
    name: 'insertSdtControl',
    signature: 'insertSdtControl(spec: IDocInsertSdtSpec, insertIndex?: number): string | null',
    description:
      'Inserts a structured content control (text, date, dropDownList, checkbox, radio, multiSelect, cascader, number, repeatingSection).',
    tags: ['word', 'docs', 'sdt', 'control', 'form'],
  },
  {
    package: '@yudaocode/univer-docs',
    owner: 'FEnterpriseDoc',
    name: 'updateSdtValue',
    signature: 'updateSdtValue(controlIdOrTag: string, value: string | boolean): boolean',
    description:
      'Updates an SDT control value by ID, tag, or alias and automatically recalculates dependent computed expressions and cascade rules.',
    tags: ['word', 'docs', 'sdt', 'value', 'form', 'cascade'],
  },
  {
    package: '@yudaocode/univer-docs',
    owner: 'FEnterpriseDoc',
    name: 'validateForm',
    signature: 'validateForm(): IDocFormValidationResult',
    description:
      'Validates all required and format-constrained SDT controls and evaluates keyword risk-alert rules.',
    tags: ['word', 'docs', 'sdt', 'validation', 'risk'],
  },
  {
    package: '@yudaocode/univer-docs',
    owner: 'FEnterpriseDoc',
    name: 'fillDataset',
    signature: 'fillDataset(data: Record<string, unknown>): boolean',
    description:
      'Populates scalar placeholders, SDT bindings, repeating sections, conditional visibility clauses, and detail table row loops.',
    tags: ['word', 'docs', 'dataset', 'template', 'mail-merge'],
  },
  {
    package: '@yudaocode/univer-docs',
    owner: 'FEnterpriseDoc',
    name: 'exportDocx',
    signature:
      'exportDocx(data?: Record<string, unknown>, options?: { target?: DocIoTarget }): Promise<Uint8Array>',
    description: 'Exports the document (with native w:sdt tags, tables, headers/footers, and drawings) to OOXML .docx bytes.',
    tags: ['word', 'docs', 'docx', 'export', 'io'],
  },
  {
    package: '@yudaocode/univer-docs',
    owner: 'FEnterpriseDoc',
    name: 'exportPdf',
    signature:
      'exportPdf(pdfOptions?: IDocPdfExportOptions, options?: { target?: DocIoTarget; data?: Record<string, unknown> }): Promise<Uint8Array>',
    description: 'Renders the document with pagination, tables, SDT chrome, and watermarks to PDF bytes.',
    tags: ['word', 'docs', 'pdf', 'export', 'print'],
  },
  {
    package: '@yudaocode/univer-docs',
    owner: 'FEnterpriseDoc',
    name: 'setTrackChanges',
    signature: 'setTrackChanges(enabled: boolean, author?: string): boolean',
    description:
      'Enables or disables redline revision tracking (insertions/deletions with author & timestamp attribution).',
    tags: ['word', 'docs', 'track-changes', 'revision', 'review'],
  },
  {
    package: '@yudaocode/univer-docs',
    owner: 'FEnterpriseDoc',
    name: 'runMailMergeBatch',
    signature:
      'runMailMergeBatch(records: Array<Record<string, unknown>>, format?: "docx" | "pdf" | "html"): Promise<IDocMailMergeBatchResultItem[]>',
    description: 'Generates batch merged documents across an array of recipient/business records.',
    tags: ['word', 'docs', 'mail-merge', 'batch', 'export'],
  },
  // @yudaocode/univer-pdfs
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FUniver',
    name: 'createPdf',
    signature: 'createPdf(data?: Partial<IPdfUnitData>, options?: ICreateUnitOptions): FPdf',
    description:
      'Creates a millimeter-calibrated Univer PDF template/document unit and returns its FPdf facade.',
    tags: ['pdf', 'create', 'template', 'facade'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FUniver',
    name: 'importAcroFormPdf',
    signature:
      'importAcroFormPdf(pdfBytes: Uint8Array, options?: { unitId?: string; title?: string }): Promise<FPdf>',
    description:
      'Imports an interactive AcroForm PDF binary and converts its form widgets into editable FPdf elements.',
    tags: ['pdf', 'acroform', 'import', 'form'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'addElement',
    signature:
      'addElement(elementType: PdfElementType, element?: Partial<IPdfPageElement>, pageId?: string): boolean',
    description:
      'Adds a positioned element (text, table, qrcode, barcode, image, checkbox, select, signature, annotation, redaction) onto a PDF page.',
    tags: ['pdf', 'element', 'barcode', 'qrcode', 'table', 'add'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'exportPdf',
    signature:
      'exportPdf(data?: Record<string, unknown>, options?: { target?: PdfIoTarget } & IPdfExportOptions): Promise<Uint8Array>',
    description:
      'Compiles dynamic dataset variables, paginated tables, industrial 1D/2D barcodes, layers, bookmarks, and Bates numbers into PDF bytes.',
    tags: ['pdf', 'export', 'dataset', 'barcode', 'io'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'exportInteractiveFormPdf',
    signature:
      'exportInteractiveFormPdf(data?: Record<string, unknown>, options?: Omit<IPdfExportOptions, "interactiveForm">): Promise<Uint8Array>',
    description:
      'Exports standard PDF bytes with interactive AcroForm widgets (PDFTextField, PDFCheckBox, PDFRadioGroup, PDFDropdown).',
    tags: ['pdf', 'acroform', 'form', 'export'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'exportSignedPdf',
    signature:
      'exportSignedPdf(sealOptions: IPdfAuditSealOptions, data?: Record<string, unknown>): Promise<IPdfSignedAuditResult>',
    description:
      'Exports a tamper-evident PDF binary embedded with a deterministic SHA-256 cryptographic audit seal.',
    tags: ['pdf', 'signature', 'audit', 'sha256', 'compliance'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'loadBasePdfWithNativeText',
    signature: 'loadBasePdfWithNativeText(pdfBytes: Uint8Array | string): Promise<IPdfNativeTextSpan[]>',
    description:
      'Loads an imported base PDF background and extracts positioned native text spans across all pages for in-place editing.',
    tags: ['pdf', 'native-text', 'import', 'overlay'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'replaceNativeText',
    signature:
      'replaceNativeText(spanId: string, newText: string, style?: Partial<IPdfTextStyle>): string | null',
    description:
      'Suppresses a native base-PDF text span via suppressedSourceIds and promotes an editable TEXT element at the exact bounding box.',
    tags: ['pdf', 'native-text', 'replace', 'edit'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'rotatePage',
    signature: 'rotatePage(pageId: string, rotation: 0 | 90 | 180 | 270): boolean',
    description: 'Sets clockwise page rotation (0, 90, 180, or 270 degrees) on a PDF page.',
    tags: ['pdf', 'page', 'rotate', 'manipulate'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'reorderPages',
    signature: 'reorderPages(newPageOrder: string[]): boolean',
    description: 'Reorders PDF pages undoably according to newPageOrder.',
    tags: ['pdf', 'page', 'reorder', 'manipulate'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'setPageCropBox',
    signature: 'setPageCropBox(pageId: string, cropBox?: IPdfCropBox): boolean',
    description: 'Sets or clears the PostScript CropBox ({ left, top, width, height }) on a PDF page.',
    tags: ['pdf', 'page', 'crop', 'cropbox', 'manipulate'],
  },
  {
    package: '@yudaocode/univer-pdfs',
    owner: 'FPdf',
    name: 'fillFormValues',
    signature: 'fillFormValues(values: Record<string, unknown>): boolean',
    description: 'Populates interactive PDF form elements by fieldKey/formFieldName and recalculates formulas.',
    tags: ['pdf', 'form', 'fill', 'values'],
  },
  // @yudaocode/univer-bases
  {
    package: '@yudaocode/univer-bases',
    owner: 'FUniver',
    name: 'createBase',
    signature: 'createBase(data?: Partial<IBaseUnitData>): FBase',
    description:
      'Creates a relational multi-dimensional table (Airtable/Notion-style Base) unit with 27 field types, 8 views, dashboards, and multi-step automations.',
    tags: ['bases', 'airtable', 'database', 'table', 'kanban', 'gantt', 'list'],
  },
  {
    package: '@yudaocode/univer-bases',
    owner: 'Module',
    name: 'queryBaseTableView',
    signature:
      'queryBaseTableView(unitData: IBaseUnitData, tableId?: string, viewId?: string, overrides?: IBaseViewQueryOverrides): IBaseViewQueryResult',
    description:
      'Evaluates relational links, rollups, lookups, formulas, filters, multi-sorts, group trees, and column summaries for a Base table view.',
    tags: ['bases', 'query', 'view', 'filter', 'rollup', 'formula'],
  },
  {
    package: '@yudaocode/univer-bases',
    owner: 'Module',
    name: 'executeBaseAutomations',
    signature:
      'executeBaseAutomations(unitData: IBaseUnitData, event: IBaseAutomationTriggerEvent, options?: IBaseAutomationExecutionOptions): Promise<IBaseAutomationExecutionResult>',
    description:
      'Executes multi-step Base automation rules (updateRecord, createLinkedRecord, ifElse, loopRecords, httpWebhook, notify) with recursion guard and execution logs.',
    tags: ['bases', 'automation', 'workflow', 'webhook', 'trigger'],
  },
  {
    package: '@yudaocode/univer-bases',
    owner: 'Module',
    name: 'syncBaseTables',
    signature:
      'syncBaseTables(sourceUnit: IBaseUnitData, sourceTableId: string, targetUnit: IBaseUnitData, targetTableId: string, mapping?: IBaseSyncMapping): { targetUnit: IBaseUnitData; inserted: number; updated: number }',
    description:
      'Synchronizes records across Base units (1-way, 2-way conflict-resolved, and multi-source aggregation) with field mapping.',
    tags: ['bases', 'sync', 'cross-base', 'etl'],
  },
  // @yudaocode/univer-slides
  {
    package: '@yudaocode/univer-slides',
    owner: 'FUniver',
    name: 'createSlideDeck',
    signature: 'createSlideDeck(data?: Partial<ISlideUnitData>): FSlideDeck',
    description:
      'Creates a 16:9/4:3/A4 presentation slide deck unit with masters, layouts, charts, SmartArt, Morph transitions, and PPTX/PDF/PNG export.',
    tags: ['slides', 'pptx', 'presentation', 'deck', 'morph'],
  },
  {
    package: '@yudaocode/univer-slides',
    owner: 'Module',
    name: 'compileSlidesWithDataset',
    signature:
      'compileSlidesWithDataset(snapshot: ISlideUnitData, datasets: Record<string, unknown>, options?: ICompileSlideTemplateOptions): ISlideUnitData',
    description:
      'Compiles ${...} scalar tokens, dynamic chart series, and #{...} detail tables with automatic overflow continuation slide pagination.',
    tags: ['slides', 'dataset', 'template', 'compile', 'pagination'],
  },
  {
    package: '@yudaocode/univer-slides',
    owner: 'Module',
    name: 'computeMorphInterpolatedSlide',
    signature:
      'computeMorphInterpolatedSlide(fromSlide: ISlidePage, toSlide: ISlidePage, progress: number): ISlidePage',
    description:
      'Computes smooth cross-slide Morph keyframe interpolation across !!morphName / element name / geometry, rotation, colors, and font sizes.',
    tags: ['slides', 'morph', 'transition', 'animation', 'presenter'],
  },
  // @yudaocode/univer-boards
  {
    package: '@yudaocode/univer-boards',
    owner: 'FUniver',
    name: 'createBoard',
    signature: 'createBoard(data?: Partial<IBoardUnitData>): FBoard',
    description:
      'Creates an infinite whiteboard unit supporting sticky notes, shapes, orthogonal/bezier connectors, mindmaps, bidirectional Mermaid, voting, and brainstorm reveal.',
    tags: ['boards', 'whiteboard', 'canvas', 'mindmap', 'mermaid'],
  },
  {
    package: '@yudaocode/univer-boards',
    owner: 'Module',
    name: 'parseMermaidToBoardElements',
    signature:
      'parseMermaidToBoardElements(code: string, options?: IParseMermaidOptions): { kind: MermaidDiagramKind; elements: IBoardElement[] }',
    description:
      'Parses Mermaid flowchart, sequenceDiagram, classDiagram, stateDiagram-v2, and mindmap syntax into positioned editable whiteboard elements.',
    tags: ['boards', 'mermaid', 'diagram', 'flowchart', 'mindmap', 'import'],
  },
  {
    package: '@yudaocode/univer-boards',
    owner: 'Module',
    name: 'importDeckOrPdfToBoardFrames',
    signature:
      'importDeckOrPdfToBoardFrames(board: IBoardUnitData, source: { type: "slides"; deck: ISlideUnitData } | { type: "pdf"; pdf: IPdfUnitData }, options?: IImportDocTilerOptions): IBoardUnitData',
    description:
      'Tiles multi-page Slides decks or PDF documents into organized grid frames on the infinite whiteboard canvas for workshop review.',
    tags: ['boards', 'pdf', 'pptx', 'slides', 'tile', 'workshop'],
  },
  // @yudaocode/univer-runtime-bundle
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'mountDesigner',
    signature:
      'mountDesigner(container: HTMLElement, options: IMountDesignerOptions): Promise<IDesignerHandle>',
    description:
      'Unified on-demand mounter dynamically loading only the requested Excel, Word, or PDF runtime chunk.',
    tags: ['runtime', 'mount', 'excel', 'word', 'pdf', 'vue'],
  },
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'createWorktreeManager',
    signature: 'createWorktreeManager(): IWorktreeManager',
    description:
      'Creates a draft isolation and 3-way structural merge manager across Excel cells, Word paragraphs, and PDF pages/elements/metadata.',
    tags: ['runtime', 'worktree', 'merge', 'branch', 'agent'],
  },
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'prepareUnitComparison',
    signature:
      'prepareUnitComparison(unitType: DesignerType, baseSnapshot: unknown, targetSnapshot: unknown): IPreparedUnitComparisonSession',
    description:
      'Creates a bounded, cursor-paginated, and scope-filterable diff session for large Excel, Word, and PDF snapshots.',
    tags: ['runtime', 'compare', 'diff', 'pagination', 'history'],
  },
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'inspectUnitVisualHealth',
    signature:
      'inspectUnitVisualHealth(unitType: DesignerType, snapshot: unknown): IVisualHealthReport',
    description:
      'Audits formula errors, unexpanded placeholders, text clipping overflow, empty required fields, and rotation-aware AABB bounds.',
    tags: ['runtime', 'inspect', 'visual', 'health', 'validation'],
  },
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'createOfflineCollabClient',
    signature:
      'createOfflineCollabClient(transport?: CollabTransport, options?: { initialOnline?: boolean; defaultSessionId?: string }): IOfflineCollabClient',
    description:
      'Creates an offline-resilient changeset queue with (sessionId, reqId) idempotency deduplication and reactive subscribePresence.',
    tags: ['runtime', 'collab', 'offline', 'presence', 'idempotency'],
  },
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'createUnitRuntimePool',
    signature:
      'createUnitRuntimePool<T>(options?: IUnitRuntimePoolOptions<T>): IUnitRuntimePool<T>',
    description:
      'Creates a warm runtime instance pool with acquire/release/invalidate/disposeAll, maxIdle LRU eviction, and TTL expiration.',
    tags: ['runtime', 'pool', 'cache', 'lru', 'ttl', 'performance'],
  },
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'renderUnitScreenshotSvg',
    signature:
      'renderUnitScreenshotSvg(unitType: DesignerType, snapshot: unknown, options?: IUnitScreenshotOptions): IUnitScreenshotResult',
    description:
      'Deterministically renders Excel, Word, PDF, Bases, Slides (single or contact sheet), and Boards (with focusBounds) to standalone SVG.',
    tags: ['runtime', 'screenshot', 'svg', 'visual', 'contact-sheet'],
  },
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'inspectSlideGlyphInkLint',
    signature:
      'inspectSlideGlyphInkLint(deck: Partial<ISlideUnitData>, options?: ISlideGlyphInkLintOptions): ISlideGlyphInkLintReport',
    description:
      'Computes tight glyph-ink bounding boxes across slides and recursive groups to detect text-off-page, text-escapes-container, and text-overlaps-text.',
    tags: ['runtime', 'slides', 'lint', 'glyph', 'visual', 'layout'],
  },
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'inspectBoardConnectorRouteLint',
    signature:
      'inspectBoardConnectorRouteLint(board: Partial<IBoardUnitData>, options?: IBoardConnectorRouteLintOptions): IBoardConnectorRouteLintReport',
    description:
      'Audits rendered board connector polylines for connector-crosses-element, connector-intersection, colliding-arrowheads, and conflicting-labels.',
    tags: ['runtime', 'boards', 'connector', 'lint', 'routing', 'visual'],
  },
  {
    package: '@yudaocode/univer-runtime-bundle',
    owner: 'RuntimeBundle',
    name: 'createHtmlDataBindingEngine',
    signature:
      'createHtmlDataBindingEngine(options?: IHtmlDataBindingOptions): IHtmlDataBindingEngine',
    description:
      'Creates a multi-unit reactive two-way HTML DOM data binding engine supporting Workbooks and Bases.',
    tags: ['runtime', 'binding', 'html', 'reactive', 'sheets', 'bases'],
  },
];

export function searchUniverApiCatalog(options?: {
  query?: string;
  package?: UniverApiPackageName;
  limit?: number;
}): IUniverFacadeApiCatalogEntry[] {
  const pkgFilter = options?.package;
  const rawQuery = (options?.query ?? '').trim().toLowerCase();
  const tokens = rawQuery.split(/[\s,._/-]+/).filter(Boolean);
  const limit = Math.max(1, Math.floor(options?.limit ?? 20));

  const candidates = UNIVER_FACADE_API_CATALOG.filter(
    (entry) => !pkgFilter || entry.package === pkgFilter
  );

  if (tokens.length === 0) {
    return candidates.slice(0, limit).map((e) => deepCloneSnapshot(e));
  }

  const scored: Array<{ entry: IUniverFacadeApiCatalogEntry; score: number }> = [];
  for (const entry of candidates) {
    const nameLower = entry.name.toLowerCase();
    const ownerLower = entry.owner.toLowerCase();
    const sigLower = entry.signature.toLowerCase();
    const descLower = entry.description.toLowerCase();
    const tagsLower = entry.tags.map((t) => t.toLowerCase());

    let score = 0;
    let matchedTokens = 0;
    for (const tok of tokens) {
      let tokScore = 0;
      if (nameLower === tok) tokScore += 100;
      else if (nameLower.startsWith(tok)) tokScore += 60;
      else if (nameLower.includes(tok)) tokScore += 40;
      if (tagsLower.some((t) => t === tok)) tokScore += 35;
      else if (tagsLower.some((t) => t.includes(tok))) tokScore += 20;
      if (ownerLower.includes(tok)) tokScore += 15;
      if (sigLower.includes(tok)) tokScore += 12;
      if (descLower.includes(tok)) tokScore += 8;
      if (tokScore > 0) {
        matchedTokens += 1;
        score += tokScore;
      }
    }

    if (matchedTokens > 0) {
      score += matchedTokens * 25;
      scored.push({ entry, score });
    }
  }

  scored.sort((a, b) => b.score - a.score || a.entry.name.localeCompare(b.entry.name));
  return scored.slice(0, limit).map((s) => deepCloneSnapshot(s.entry));
}

export interface IShowUniverApiSymbolsResult {
  symbols: string[];
  found: IUniverFacadeApiCatalogEntry[];
  missing: string[];
}

/**
 * Exact symbol & signature lookup (`Univer 1.6.3 api-reference` `reference.show(symbols)` equivalent).
 * Accepts `"Owner.method"` (e.g. `"FRange.setValues"`), `"method"`, or `"Owner"` class names.
 */
export function showUniverApiSymbols(symbols: string[]): IShowUniverApiSymbolsResult {
  const requested = Array.isArray(symbols)
    ? symbols.map((s) => String(s ?? '').trim()).filter(Boolean)
    : [];
  const found: IUniverFacadeApiCatalogEntry[] = [];
  const missing: string[] = [];
  const seenKeys = new Set<string>();

  for (const sym of requested) {
    const lower = sym.toLowerCase();
    const dotIdx = lower.indexOf('.');
    const matches = UNIVER_FACADE_API_CATALOG.filter((entry) => {
      const ownerLower = entry.owner.toLowerCase();
      const nameLower = entry.name.toLowerCase();
      if (dotIdx > 0) {
        const reqOwner = lower.slice(0, dotIdx);
        const reqName = lower.slice(dotIdx + 1);
        return ownerLower === reqOwner && nameLower === reqName;
      }
      return nameLower === lower || ownerLower === lower;
    });

    if (matches.length === 0) {
      missing.push(sym);
      continue;
    }

    for (const m of matches) {
      const key = `${m.package}:${m.owner}.${m.name}`;
      if (!seenKeys.has(key)) {
        seenKeys.add(key);
        found.push(deepCloneSnapshot(m));
      }
    }
  }

  return {
    symbols: requested,
    found,
    missing,
  };
}

export const univerApiReference = {
  find: searchUniverApiCatalog,
  show: showUniverApiSymbols,
};

// ============================================================================
// Unified Selector-Based `inspectContent` (`Univer 1.6.3 content-inspection`)
// ============================================================================

export type ContentInspectionSelectorKind =
  | 'workbook'
  | 'worksheet'
  | 'range'
  | 'document'
  | 'paragraph'
  | 'presentation'
  | 'slide'
  | 'base'
  | 'board'
  | 'pdf';

export interface IContentInspectionSelector {
  kind?: ContentInspectionSelectorKind;
  sheetId?: string;
  range?: string;
  paragraphIndex?: number;
  offset?: number;
  limit?: number;
  slideId?: string;
  slideIndex?: number;
  tableId?: string;
  viewId?: string;
  frameId?: string;
  pageId?: string;
  pageIndex?: number;
}

export interface IContentInspectionResult<TData = Record<string, unknown>> {
  unitId: string;
  unitType: DesignerType;
  kind: ContentInspectionSelectorKind;
  data: TData;
}

export function inspectContent(
  unit: { unitId?: string; unitType: DesignerType; snapshot: unknown },
  selectorInput?: IContentInspectionSelector | string
): IContentInspectionResult {
  const unitId = unit.unitId ?? 'default-unit';
  const { unitType, snapshot } = unit;

  const sel: IContentInspectionSelector =
    typeof selectorInput === 'string'
      ? (() => {
          const trimmed = selectorInput.trim();
          if (
            trimmed === 'workbook' ||
            trimmed === 'worksheet' ||
            trimmed === 'document' ||
            trimmed === 'paragraph' ||
            trimmed === 'presentation' ||
            trimmed === 'slide' ||
            trimmed === 'base' ||
            trimmed === 'board' ||
            trimmed === 'pdf'
          ) {
            return { kind: trimmed };
          }
          if (unitType === 'excel') {
            if (trimmed.includes('!')) {
              const [sh, rng] = trimmed.split('!');
              return { kind: 'range', sheetId: sh.replace(/^'|'$/g, ''), range: rng };
            }
            if (parseA1Range(trimmed) || a1ToCellCoords(trimmed)) {
              return { kind: 'range', range: trimmed };
            }
            return { kind: 'worksheet', sheetId: trimmed };
          }
          if (unitType === 'slides') {
            return { kind: 'slide', slideId: trimmed };
          }
          if (unitType === 'bases') {
            return { kind: 'base', tableId: trimmed };
          }
          if (unitType === 'pdf') {
            return { kind: 'pdf', pageId: trimmed };
          }
          return {};
        })()
      : (selectorInput ?? {});

  if (unitType === 'excel') {
    const wb = (snapshot ?? {}) as Partial<IWorkbookData>;
    const sheets = wb.sheets ?? {};
    const order = wb.sheetOrder?.length ? wb.sheetOrder : Object.keys(sheets);
    const kind: ContentInspectionSelectorKind =
      sel.kind ?? (sel.range ? 'range' : sel.sheetId ? 'worksheet' : 'workbook');

    if (kind === 'workbook') {
      return {
        unitId,
        unitType,
        kind: 'workbook',
        data: {
          id: wb.id ?? unitId,
          name: wb.name ?? unitId,
          sheetCount: order.length,
          sheets: order.map((sid) => ({
            sheetId: sheets[sid]?.id ?? sid,
            name: sheets[sid]?.name ?? sid,
            rowCount: sheets[sid]?.rowCount ?? 100,
            columnCount: sheets[sid]?.columnCount ?? 26,
          })),
        },
      };
    }

    const { sheetKey, sheet } = resolveTargetWorksheet(deepCloneSnapshot(wb), sel.sheetId);
    const evaluatedCells = deepCloneSnapshot(sheet.cellData ?? {}) as Record<
      number,
      Record<number, ICellData>
    >;
    evaluateBasicSheetFormulas(evaluatedCells, undefined, sheet.mergeData);

    if (kind === 'worksheet') {
      let nonEmptyCount = 0;
      for (const rObj of Object.values(evaluatedCells)) {
        for (const c of Object.values(rObj ?? {})) {
          if (c && (c.v !== undefined || c.f)) nonEmptyCount++;
        }
      }
      return {
        unitId,
        unitType,
        kind: 'worksheet',
        data: {
          sheetId: sheet.id ?? sheetKey,
          name: sheet.name ?? sheetKey,
          nonEmptyCellCount: nonEmptyCount,
          mergeCount: (sheet.mergeData ?? []).length,
        },
      };
    }

    const rawRange = sel.range ?? 'A1:D5';
    const parsed = rawRange.includes(':')
      ? parseA1Range(rawRange)
      : (() => {
          const single = a1ToCellCoords(rawRange);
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
      throw new Error(`Invalid A1 range "${rawRange}" in inspectContent.`);
    }
    const values: unknown[][] = [];
    const formulas: Array<Array<string | null>> = [];
    for (let r = parsed.startRow; r <= parsed.endRow; r++) {
      const rVals: unknown[] = [];
      const rForms: Array<string | null> = [];
      for (let c = parsed.startColumn; c <= parsed.endColumn; c++) {
        const cell = evaluatedCells[r]?.[c];
        rVals.push(cell?.v ?? null);
        rForms.push(cell?.f ?? null);
      }
      values.push(rVals);
      formulas.push(rForms);
    }
    return {
      unitId,
      unitType,
      kind: 'range',
      data: {
        sheetId: sheet.id ?? sheetKey,
        sheetName: sheet.name ?? sheetKey,
        range: rawRange,
        values,
        formulas,
      },
    };
  }

  if (unitType === 'word') {
    const doc = (snapshot ?? {}) as Partial<IDocumentData>;
    const paragraphs = extractDocParagraphs(doc);
    const kind: ContentInspectionSelectorKind =
      sel.kind ?? (sel.paragraphIndex !== undefined ? 'paragraph' : 'document');

    if (kind === 'paragraph') {
      const start = Math.max(0, sel.paragraphIndex ?? sel.offset ?? 0);
      const count = Math.max(1, sel.limit ?? (sel.paragraphIndex !== undefined ? 1 : 20));
      return {
        unitId,
        unitType,
        kind: 'paragraph',
        data: {
          totalParagraphs: paragraphs.length,
          offset: start,
          paragraphs: paragraphs.slice(start, start + count).map((text, idx) => ({
            index: start + idx,
            text,
          })),
        },
      };
    }

    return {
      unitId,
      unitType,
      kind: 'document',
      data: {
        id: doc.id ?? unitId,
        title: doc.title ?? '',
        paragraphCount: paragraphs.length,
        paragraphs,
        tables: listDocTables(doc),
        sdtControls: listDocSdtControls(doc as IDocumentData),
      },
    };
  }

  if (unitType === 'slides') {
    const deck = (snapshot ?? {}) as Partial<ISlideUnitData>;
    const slides = deck.slides ?? {};
    const order = deck.slideOrder?.length ? deck.slideOrder : Object.keys(slides);
    const kind: ContentInspectionSelectorKind =
      sel.kind ??
      (sel.slideId !== undefined || sel.slideIndex !== undefined ? 'slide' : 'presentation');

    if (kind === 'slide') {
      const targetId =
        sel.slideId ??
        (sel.slideIndex !== undefined ? order[sel.slideIndex] : undefined) ??
        deck.activeSlideId ??
        order[0];
      const slide = targetId ? slides[targetId] : undefined;
      if (!slide) {
        throw new Error(`Slide "${String(targetId ?? '')}" not found.`);
      }
      const elOrder = slide.elementOrder?.length
        ? slide.elementOrder
        : Object.keys(slide.elements ?? {});
      return {
        unitId,
        unitType,
        kind: 'slide',
        data: {
          slideId: slide.id,
          title: slide.title,
          elementCount: elOrder.length,
          elements: elOrder.map((eid) => deepCloneSnapshot(slide.elements?.[eid])).filter(Boolean),
        },
      };
    }

    return {
      unitId,
      unitType,
      kind: 'presentation',
      data: {
        id: deck.id ?? unitId,
        name: deck.name ?? '',
        slideCount: order.length,
        slideSize: deck.slideSize ?? { widthPt: 960, heightPt: 540 },
        slides: order.map((sid, index) => ({
          slideId: sid,
          index,
          title: slides[sid]?.title ?? sid,
          elementCount: Object.keys(slides[sid]?.elements ?? {}).length,
        })),
      },
    };
  }

  if (unitType === 'bases') {
    const base = (snapshot ?? {}) as IBaseUnitData;
    const table = resolveTargetBaseTable(base, sel.tableId);
    if (!table) {
      return {
        unitId,
        unitType,
        kind: 'base',
        data: {
          id: base.id ?? unitId,
          name: base.name ?? '',
          tableCount: Object.keys(base.tables ?? {}).length,
          tables: [],
        },
      };
    }
    const q = queryBaseTableView(base, table.id, sel.viewId);
    return {
      unitId,
      unitType,
      kind: 'base',
      data: {
        id: base.id ?? unitId,
        name: base.name ?? '',
        tableId: table.id,
        tableName: table.name,
        viewId: q.view.id,
        recordCount: q.filteredRecordCount,
        fields: q.visibleFields.map((f) => ({ id: f.id, name: f.name, type: f.type })),
        rows: q.rows.slice(0, sel.limit ?? 50).map((r) => ({
          recordId: r.record.id,
          values: deepCloneSnapshot(r.values),
          displayValues: deepCloneSnapshot(r.displayValues),
        })),
      },
    };
  }

  if (unitType === 'boards') {
    const board = (snapshot ?? {}) as IBoardUnitData;
    const order = board.elementOrder?.length
      ? board.elementOrder
      : Object.keys(board.elements ?? {});
    const elements = order
      .map((eid) => board.elements?.[eid])
      .filter(
        (el): el is IBoardElement =>
          Boolean(el && !el.hidden && (!sel.frameId || el.frameId === sel.frameId || el.id === sel.frameId))
      );
    return {
      unitId,
      unitType,
      kind: 'board',
      data: {
        id: board.id ?? unitId,
        name: board.name ?? '',
        elementCount: elements.length,
        elements: elements.map((e) => deepCloneSnapshot(e)),
      },
    };
  }

  const pdf = ensurePdfStructure(deepCloneSnapshot((snapshot ?? {}) as IPdfUnitData));
  const targetPageId =
    sel.pageId ??
    (sel.pageIndex !== undefined ? pdf.document.pageOrder[sel.pageIndex] : undefined);
  const pageIds = targetPageId ? [targetPageId] : pdf.document.pageOrder;
  return {
    unitId,
    unitType,
    kind: 'pdf',
    data: {
      id: pdf.id ?? unitId,
      name: pdf.name ?? '',
      pageCount: pdf.document.pageOrder.length,
      pages: pageIds.map((pid) => ({
        pageId: pid,
        page: deepCloneSnapshot(pdf.document.pages[pid]),
        elements: Object.values(pdf.editState.elementsByPage[pid] ?? {}).map((el) =>
          deepCloneSnapshot(el)
        ),
      })),
    },
  };
}

// ============================================================================
// CSP-Safe Unit-Bound Facade Runner (`prepareContentExecutionProgram`)
// ZERO `eval` / ZERO `new Function` — Clean-Room Statement & Chain Interpreter
// ============================================================================

const FORBIDDEN_EXEC_IDENTIFIERS = new Set([
  'eval',
  'Function',
  'constructor',
  '__proto__',
  'prototype',
  'globalThis',
  'window',
  'process',
  'require',
]);

type SafeExprNode =
  | { type: 'literal'; value: unknown }
  | { type: 'identifier'; name: string }
  | { type: 'array'; items: SafeExprNode[] }
  | { type: 'object'; entries: Array<{ key: string; value: SafeExprNode }> }
  | { type: 'member'; object: SafeExprNode; property: string }
  | { type: 'call'; callee: SafeExprNode; args: SafeExprNode[] };

type SafeStmtNode =
  | { type: 'var'; name: string; expr: SafeExprNode }
  | { type: 'return'; expr: SafeExprNode | null }
  | { type: 'expr'; expr: SafeExprNode };

interface SafeToken {
  kind: 'ident' | 'string' | 'number' | 'punct';
  value: string;
}

function tokenizeFacadeProgram(code: string): SafeToken[] {
  const tokens: SafeToken[] = [];
  let i = 0;
  const len = code.length;

  while (i < len) {
    const ch = code[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '/' && code[i + 1] === '/') {
      while (i < len && code[i] !== '\n') i++;
      continue;
    }
    if (ch === '/' && code[i + 1] === '*') {
      i += 2;
      while (i < len && !(code[i] === '*' && code[i + 1] === '/')) i++;
      i += 2;
      continue;
    }
    if (ch === '"' || ch === "'" || ch === '`') {
      const quote = ch;
      i++;
      let str = '';
      while (i < len && code[i] !== quote) {
        if (code[i] === '\\' && i + 1 < len) {
          const next = code[i + 1];
          if (next === 'n') str += '\n';
          else if (next === 'r') str += '\r';
          else if (next === 't') str += '\t';
          else str += next;
          i += 2;
        } else {
          str += code[i++];
        }
      }
      if (i >= len) {
        throw new Error('Unterminated string literal in Facade program.');
      }
      i++;
      tokens.push({ kind: 'string', value: str });
      continue;
    }
    if (/[0-9]/.test(ch) || (ch === '-' && /[0-9]/.test(code[i + 1] ?? ''))) {
      let numStr = ch;
      i++;
      while (i < len && /[0-9.]/.test(code[i])) {
        numStr += code[i++];
      }
      tokens.push({ kind: 'number', value: numStr });
      continue;
    }
    if (/[A-Za-z_$]/.test(ch)) {
      let id = ch;
      i++;
      while (i < len && /[A-Za-z0-9_$]/.test(code[i])) {
        id += code[i++];
      }
      if (FORBIDDEN_EXEC_IDENTIFIERS.has(id)) {
        throw new Error(`Identifier "${id}" is forbidden in sandboxed Facade execution.`);
      }
      tokens.push({ kind: 'ident', value: id });
      continue;
    }
    if ('.,;:()[]{}=!'.includes(ch)) {
      tokens.push({ kind: 'punct', value: ch });
      i++;
      continue;
    }
    throw new Error(`Unsupported character "${ch}" in sandboxed Facade execution.`);
  }

  return tokens;
}

function parseFacadeStatements(code: string): SafeStmtNode[] {
  const tokens = tokenizeFacadeProgram(code);
  let pos = 0;

  const peek = (): SafeToken | undefined => tokens[pos];
  const consume = (): SafeToken => {
    const t = tokens[pos++];
    if (!t) throw new Error('Unexpected end of Facade program.');
    return t;
  };
  const matchPunct = (val: string): boolean => {
    if (peek()?.kind === 'punct' && peek()?.value === val) {
      pos++;
      return true;
    }
    return false;
  };
  const expectPunct = (val: string): void => {
    const t = consume();
    if (t.kind !== 'punct' || t.value !== val) {
      throw new Error(`Expected "${val}" but received "${t.value}".`);
    }
  };

  function parsePrimary(): SafeExprNode {
    while (peek()?.kind === 'ident' && peek()?.value === 'await') {
      consume();
    }
    const tok = peek();
    if (!tok) {
      throw new Error('Unexpected end of expression in Facade program.');
    }
    if (tok.kind === 'string') {
      consume();
      return { type: 'literal', value: tok.value };
    }
    if (tok.kind === 'number') {
      consume();
      return { type: 'literal', value: Number(tok.value) };
    }
    if (tok.kind === 'ident') {
      consume();
      if (tok.value === 'true') return { type: 'literal', value: true };
      if (tok.value === 'false') return { type: 'literal', value: false };
      if (tok.value === 'null') return { type: 'literal', value: null };
      if (tok.value === 'undefined') return { type: 'literal', value: undefined };
      return { type: 'identifier', name: tok.value };
    }
    if (matchPunct('(')) {
      const inner = parseExpression();
      expectPunct(')');
      return inner;
    }
    if (matchPunct('[')) {
      const items: SafeExprNode[] = [];
      while (peek() && !(peek()?.kind === 'punct' && peek()?.value === ']')) {
        items.push(parseExpression());
        if (!matchPunct(',')) break;
      }
      expectPunct(']');
      return { type: 'array', items };
    }
    if (matchPunct('{')) {
      const entries: Array<{ key: string; value: SafeExprNode }> = [];
      while (peek() && !(peek()?.kind === 'punct' && peek()?.value === '}')) {
        const keyTok = consume();
        if (keyTok.kind !== 'ident' && keyTok.kind !== 'string') {
          throw new Error(`Invalid object key "${keyTok.value}".`);
        }
        if (FORBIDDEN_EXEC_IDENTIFIERS.has(keyTok.value)) {
          throw new Error(`Property "${keyTok.value}" is forbidden.`);
        }
        if (matchPunct(':')) {
          const valExpr = parseExpression();
          entries.push({ key: keyTok.value, value: valExpr });
        } else {
          entries.push({
            key: keyTok.value,
            value: { type: 'identifier', name: keyTok.value },
          });
        }
        if (!matchPunct(',')) break;
      }
      expectPunct('}');
      return { type: 'object', entries };
    }
    throw new Error(`Unexpected token "${tok.value}" in Facade expression.`);
  }

  function parseExpression(): SafeExprNode {
    let expr = parsePrimary();
    while (peek()) {
      if (matchPunct('.')) {
        const propTok = consume();
        if (propTok.kind !== 'ident') {
          throw new Error(`Expected property identifier after ".", got "${propTok.value}".`);
        }
        if (FORBIDDEN_EXEC_IDENTIFIERS.has(propTok.value)) {
          throw new Error(`Property "${propTok.value}" is forbidden.`);
        }
        expr = { type: 'member', object: expr, property: propTok.value };
        continue;
      }
      if (matchPunct('[')) {
        const idxExpr = parseExpression();
        expectPunct(']');
        if (idxExpr.type !== 'literal') {
          throw new Error('Computed member access only supports string or numeric literals.');
        }
        const propName = String(idxExpr.value);
        if (FORBIDDEN_EXEC_IDENTIFIERS.has(propName)) {
          throw new Error(`Property "${propName}" is forbidden.`);
        }
        expr = { type: 'member', object: expr, property: propName };
        continue;
      }
      if (matchPunct('(')) {
        const callArgs: SafeExprNode[] = [];
        while (peek() && !(peek()?.kind === 'punct' && peek()?.value === ')')) {
          callArgs.push(parseExpression());
          if (!matchPunct(',')) break;
        }
        expectPunct(')');
        expr = { type: 'call', callee: expr, args: callArgs };
        continue;
      }
      break;
    }
    return expr;
  }

  const stmts: SafeStmtNode[] = [];
  while (pos < tokens.length) {
    while (matchPunct(';')) {
      // skip empty semicolons
    }
    if (pos >= tokens.length) break;

    const tok = peek()!;
    if (tok.kind === 'ident' && (tok.value === 'const' || tok.value === 'let')) {
      consume();
      const idTok = consume();
      if (idTok.kind !== 'ident') {
        throw new Error(`Expected variable name, received "${idTok.value}".`);
      }
      expectPunct('=');
      const initExpr = parseExpression();
      matchPunct(';');
      stmts.push({ type: 'var', name: idTok.value, expr: initExpr });
      continue;
    }
    if (tok.kind === 'ident' && tok.value === 'return') {
      consume();
      if (!peek() || (peek()?.kind === 'punct' && peek()?.value === ';')) {
        matchPunct(';');
        stmts.push({ type: 'return', expr: null });
      } else {
        const retExpr = parseExpression();
        matchPunct(';');
        stmts.push({ type: 'return', expr: retExpr });
      }
      continue;
    }
    const expr = parseExpression();
    matchPunct(';');
    stmts.push({ type: 'expr', expr });
  }

  return stmts;
}

function buildUnitBoundFacadeBindings(
  unitId: string,
  unitType: DesignerType,
  workingSnapshot: unknown,
  onMutate: () => void,
  logs: unknown[]
): Record<string, unknown> {
  const consoleFacade = {
    log: (...items: unknown[]) => {
      logs.push(items.length === 1 ? items[0] : items);
    },
  };

  if (unitType === 'excel') {
    const wb = workingSnapshot as Partial<IWorkbookData>;
    wb.id = wb.id || unitId;
    wb.sheets = wb.sheets ?? {};
    wb.sheetOrder = wb.sheetOrder?.length ? wb.sheetOrder : Object.keys(wb.sheets);
    if (wb.sheetOrder.length === 0) {
      wb.sheets['sheet-1'] = { id: 'sheet-1', name: 'Sheet1', cellData: {} };
      wb.sheetOrder = ['sheet-1'];
    }

    const createWorksheetFacade = (sheetKey: string) => {
      const sheet = wb.sheets![sheetKey]!;
      return {
        getSheetId: () => sheet.id ?? sheetKey,
        getSheetName: () => sheet.name ?? sheetKey,
        setName(nextName: string) {
          sheet.name = String(nextName);
          onMutate();
          return this;
        },
        getRange(
          a1OrRow: string | number,
          col?: number,
          numRows = 1,
          numCols = 1
        ) {
          let startRow = 0;
          let endRow = 0;
          let startColumn = 0;
          let endColumn = 0;
          if (typeof a1OrRow === 'string') {
            const clean = a1OrRow.includes('!') ? a1OrRow.split('!')[1] : a1OrRow;
            const parsed = clean.includes(':')
              ? parseA1Range(clean)
              : (() => {
                  const s = a1ToCellCoords(clean);
                  return s
                    ? { startRow: s.row, endRow: s.row, startColumn: s.col, endColumn: s.col }
                    : null;
                })();
            if (!parsed) throw new Error(`Invalid A1 range "${a1OrRow}".`);
            startRow = parsed.startRow;
            endRow = parsed.endRow;
            startColumn = parsed.startColumn;
            endColumn = parsed.endColumn;
          } else {
            startRow = Number(a1OrRow);
            startColumn = Number(col ?? 0);
            endRow = startRow + Math.max(1, Number(numRows)) - 1;
            endColumn = startColumn + Math.max(1, Number(numCols)) - 1;
          }

          const recalc = () => {
            sheet.cellData = sheet.cellData ?? {};
            evaluateBasicSheetFormulas(
              sheet.cellData as Record<number, Record<number, ICellData>>,
              undefined,
              sheet.mergeData
            );
          };

          const rangeFacade = {
            getA1Notation: () =>
              startRow === endRow && startColumn === endColumn
                ? cellCoordsToA1(startRow, startColumn)
                : `${cellCoordsToA1(startRow, startColumn)}:${cellCoordsToA1(endRow, endColumn)}`,
            getValue() {
              recalc();
              return sheet.cellData?.[startRow]?.[startColumn]?.v ?? null;
            },
            getValues() {
              recalc();
              const out: unknown[][] = [];
              for (let r = startRow; r <= endRow; r++) {
                const row: unknown[] = [];
                for (let c = startColumn; c <= endColumn; c++) {
                  row.push(sheet.cellData?.[r]?.[c]?.v ?? null);
                }
                out.push(row);
              }
              return out;
            },
            getFormula() {
              return sheet.cellData?.[startRow]?.[startColumn]?.f ?? '';
            },
            setValue(val: unknown) {
              sheet.cellData = sheet.cellData ?? {};
              for (let r = startRow; r <= endRow; r++) {
                sheet.cellData[r] = sheet.cellData[r] ?? {};
                for (let c = startColumn; c <= endColumn; c++) {
                  sheet.cellData[r][c] = buildCellFromRawInput(val);
                }
              }
              recalc();
              onMutate();
              return rangeFacade;
            },
            setValues(matrix: unknown[][]) {
              sheet.cellData = sheet.cellData ?? {};
              for (let r = 0; r <= endRow - startRow; r++) {
                sheet.cellData[startRow + r] = sheet.cellData[startRow + r] ?? {};
                for (let c = 0; c <= endColumn - startColumn; c++) {
                  sheet.cellData[startRow + r][startColumn + c] = buildCellFromRawInput(
                    matrix?.[r]?.[c] ?? null
                  );
                }
              }
              recalc();
              onMutate();
              return rangeFacade;
            },
            setFormula(formulaStr: string) {
              const f = formulaStr.startsWith('=') ? formulaStr : `=${formulaStr}`;
              return rangeFacade.setValue(f);
            },
          };
          return rangeFacade;
        },
      };
    };

    const workbookFacade = {
      getId: () => wb.id ?? unitId,
      getName: () => wb.name ?? unitId,
      setName(name: string) {
        wb.name = String(name);
        onMutate();
        return workbookFacade;
      },
      getActiveSheet: () => createWorksheetFacade(wb.sheetOrder![0]),
      getSheetByName: (name: string) => {
        const entry = Object.entries(wb.sheets ?? {}).find(
          ([k, s]) => s?.name === name || s?.id === name || k === name
        );
        return entry ? createWorksheetFacade(entry[0]) : null;
      },
      getSheetBySheetId: (id: string) => {
        const entry = Object.entries(wb.sheets ?? {}).find(
          ([k, s]) => k === id || s?.id === id
        );
        return entry ? createWorksheetFacade(entry[0]) : null;
      },
      getSheets: () => (wb.sheetOrder ?? []).map((sid) => createWorksheetFacade(sid)),
      save: () => deepCloneSnapshot(wb),
    };

    const activeSheet = workbookFacade.getActiveSheet();
    const univerAPI = {
      getActiveWorkbook: () => workbookFacade,
      getActiveEnterpriseWorkbook: () => workbookFacade,
    };
    return {
      console: consoleFacade,
      univerAPI,
      workbook: workbookFacade,
      worksheet: activeSheet,
      sheet: activeSheet,
    };
  }

  if (unitType === 'word') {
    const doc = workingSnapshot as IDocumentData;
    doc.id = doc.id || unitId;
    doc.body = doc.body ?? {
      dataStream: '\r\n',
      paragraphs: [{ startIndex: 0, paragraphId: 'p-0' }],
    };

    const docFacade = {
      getId: () => doc.id,
      getTitle: () => doc.title ?? '',
      setTitle(title: string) {
        doc.title = String(title);
        onMutate();
        return docFacade;
      },
      getParagraphs: () => extractDocParagraphs(doc),
      appendText(text: string) {
        const clean = String(text ?? '').replace(/\r\n/g, '\r').replace(/\n/g, '\r');
        const stream = doc.body?.dataStream ?? '\r\n';
        const insertAt = Math.max(0, stream.length - 2);
        doc.body = spliceDocumentBodySpan(doc.body!, insertAt, insertAt, clean);
        onMutate();
        return true;
      },
      updateSdtValue(controlIdOrTag: string, value: string | boolean) {
        const res = applySdtUpdatesToDoc(doc, { [controlIdOrTag]: value });
        if (res.updatedControls.length > 0) onMutate();
        return res.updatedControls.length > 0;
      },
      getSnapshot: () => deepCloneSnapshot(doc),
    };
    return {
      console: consoleFacade,
      univerAPI: {
        getActiveDocument: () => docFacade,
        getActiveEnterpriseDoc: () => docFacade,
      },
      doc: docFacade,
      document: docFacade,
    };
  }

  if (unitType === 'slides') {
    const deck = workingSnapshot as ISlideUnitData;
    deck.id = deck.id || unitId;
    deck.slides = deck.slides ?? {};
    deck.slideOrder = deck.slideOrder?.length ? deck.slideOrder : Object.keys(deck.slides);

    const wrapSlide = (sid: string) => {
      const slide = deck.slides[sid]!;
      return {
        getId: () => slide.id,
        getTitle: () => slide.title ?? '',
        setTitle(title: string) {
          slide.title = String(title);
          onMutate();
          return this;
        },
        insertText(text: string, patch?: Record<string, unknown>) {
          const added = upsertSlideElementOnPage(deck, sid, {
            ...(patch ?? {}),
            type: 'text',
            text,
          });
          onMutate();
          return added.element;
        },
        insertShape(shapeType: string, patch?: Record<string, unknown>) {
          const added = upsertSlideElementOnPage(deck, sid, {
            ...(patch ?? {}),
            type: 'shape',
            shapeType,
          });
          onMutate();
          return added.element;
        },
        getElements: () =>
          (slide.elementOrder ?? Object.keys(slide.elements ?? {})).map(
            (eid) => slide.elements[eid]
          ),
      };
    };

    const presentationFacade = {
      getId: () => deck.id,
      getName: () => deck.name ?? '',
      setName(name: string) {
        deck.name = String(name);
        onMutate();
        return presentationFacade;
      },
      getSlides: () => deck.slideOrder.map((sid) => wrapSlide(sid)),
      getActiveSlide: () => wrapSlide(deck.activeSlideId || deck.slideOrder[0]),
      insertSlide(title = 'New Slide') {
        const newId = `slide-${generateRandomId(6)}`;
        deck.slides[newId] = {
          id: newId,
          title,
          layoutId: 'blank',
          elements: {},
          elementOrder: [],
          animations: [],
        };
        deck.slideOrder.push(newId);
        onMutate();
        return wrapSlide(newId);
      },
      getSnapshot: () => deepCloneSnapshot(deck),
    };
    return {
      console: consoleFacade,
      univerAPI: {
        getActiveSlideDeck: () => presentationFacade,
        getActivePresentation: () => presentationFacade,
      },
      presentation: presentationFacade,
      deck: presentationFacade,
    };
  }

  if (unitType === 'bases') {
    const base = workingSnapshot as IBaseUnitData;
    const wrapTable = (table: IBaseTable) => ({
      getId: () => table.id,
      getName: () => table.name,
      insertRecord(cells: Record<string, unknown>) {
        const res = upsertBaseRecordInTable(base, table, undefined, cells, true);
        onMutate();
        return table.records[res.recordId];
      },
      getRecords: () => table.recordOrder.map((rid) => table.records[rid]).filter(Boolean),
    });
    const baseFacade = {
      getId: () => base.id,
      getName: () => base.name,
      getActiveTable: () => {
        const tbl = resolveTargetBaseTable(base);
        return tbl ? wrapTable(tbl) : null;
      },
      getTableByName: (name: string) => {
        const tbl = resolveTargetBaseTable(base, name);
        return tbl ? wrapTable(tbl) : null;
      },
      getTables: () =>
        (base.tableOrder ?? Object.keys(base.tables ?? {}))
          .map((tid) => base.tables[tid])
          .filter(Boolean)
          .map((t) => wrapTable(t)),
      getSnapshot: () => deepCloneSnapshot(base),
    };
    return {
      console: consoleFacade,
      univerAPI: { getActiveBase: () => baseFacade },
      base: baseFacade,
    };
  }

  if (unitType === 'boards') {
    const board = workingSnapshot as IBoardUnitData;
    const boardFacade = {
      getId: () => board.id,
      getName: () => board.name,
      insertSticky(text: string, opts?: Record<string, unknown>) {
        const res = upsertBoardElementsInPlace(board, [{ ...(opts ?? {}), type: 'sticky', text }]);
        onMutate();
        return board.elements[res.elementIds[0]];
      },
      async insertMermaidAsync(mermaidCode: string, opts?: Record<string, unknown>) {
        const parsed = parseMermaidToBoardElements(mermaidCode, {
          originX: typeof opts?.originX === 'number' ? opts.originX : 100,
          originY: typeof opts?.originY === 'number' ? opts.originY : 100,
        });
        board.elements = board.elements ?? {};
        board.elementOrder = board.elementOrder ?? [];
        for (const el of parsed) {
          board.elements[el.id] = el;
          if (!board.elementOrder.includes(el.id)) board.elementOrder.push(el.id);
        }
        onMutate();
        return true;
      },
      getElements: () =>
        (board.elementOrder ?? Object.keys(board.elements ?? {}))
          .map((eid) => board.elements[eid])
          .filter(Boolean),
      getSnapshot: () => deepCloneSnapshot(board),
    };
    return {
      console: consoleFacade,
      univerAPI: { getActiveBoard: () => boardFacade },
      board: boardFacade,
    };
  }

  const pdf = ensurePdfStructure(workingSnapshot as IPdfUnitData);
  const pdfFacade = {
    getId: () => pdf.id,
    getName: () => pdf.name,
    fillFormValues(values: Record<string, string | boolean>) {
      applyPdfFormValuesToUnitInPlace(pdf, values);
      onMutate();
      return true;
    },
    getPages: () => pdf.document.pageOrder.map((pid) => pdf.document.pages[pid]),
    getSnapshot: () => deepCloneSnapshot(pdf),
  };
  return {
    console: consoleFacade,
    univerAPI: { getActivePdf: () => pdfFacade },
    pdf: pdfFacade,
  };
}

export interface IPrepareContentExecutionOptions {
  unitId: string;
  unitType: DesignerType;
  code: string;
}

export interface IPreparedContentExecutionProgram {
  readonly unitId: string;
  readonly unitType: DesignerType;
  readonly statementCount: number;
  run<TSnapshot = unknown>(
    snapshot: TSnapshot
  ): Promise<{
    result: unknown;
    snapshot: TSnapshot;
    mutated: boolean;
    logs: unknown[];
  }>;
}

function executeFacadeStatementsSyncInternal<TSnapshot = unknown>(
  unitId: string,
  unitType: DesignerType,
  statements: SafeStmtNode[],
  snapshot: TSnapshot
): {
  result: unknown;
  snapshot: TSnapshot;
  mutated: boolean;
  logs: unknown[];
} {
  const working = deepCloneSnapshot(snapshot);
  let mutated = false;
  const logs: unknown[] = [];
  const env = new Map<string, unknown>(
    Object.entries(
      buildUnitBoundFacadeBindings(
        unitId,
        unitType,
        working,
        () => {
          mutated = true;
        },
        logs
      )
    )
  );

  const evalSync = (node: SafeExprNode): { value: unknown; thisArg?: unknown } => {
    if (node.type === 'literal') {
      return { value: node.value };
    }
    if (node.type === 'identifier') {
      if (!env.has(node.name)) {
        throw new Error(`Unknown identifier "${node.name}" in Facade program.`);
      }
      return { value: env.get(node.name) };
    }
    if (node.type === 'array') {
      return { value: node.items.map((it) => evalSync(it).value) };
    }
    if (node.type === 'object') {
      const out: Record<string, unknown> = {};
      for (const entry of node.entries) {
        out[entry.key] = evalSync(entry.value).value;
      }
      return { value: out };
    }
    if (node.type === 'member') {
      const target = evalSync(node.object).value;
      if (target === null || target === undefined) {
        throw new Error(`Cannot read property "${node.property}" of ${String(target)}.`);
      }
      const propVal = (target as Record<string, unknown>)[node.property];
      return { value: propVal, thisArg: target };
    }
    const calleeRes = evalSync(node.callee);
    if (typeof calleeRes.value !== 'function') {
      throw new Error('Attempted to call a non-function value in Facade program.');
    }
    const args = node.args.map((a) => evalSync(a).value);
    const invoked = (calleeRes.value as (...a: unknown[]) => unknown).apply(calleeRes.thisArg, args);
    return { value: invoked };
  };

  let lastValue: unknown;
  for (const stmt of statements) {
    if (stmt.type === 'var') {
      const res = evalSync(stmt.expr);
      env.set(stmt.name, res.value);
      lastValue = res.value;
    } else if (stmt.type === 'return') {
      lastValue = stmt.expr ? evalSync(stmt.expr).value : undefined;
      break;
    } else {
      lastValue = evalSync(stmt.expr).value;
    }
  }

  return {
    result: lastValue,
    snapshot: working,
    mutated,
    logs,
  };
}

function executeFacadeProgramSync<TSnapshot = unknown>(
  unitId: string,
  unitType: DesignerType,
  code: string,
  snapshot: TSnapshot
) {
  const statements = parseFacadeStatements(code);
  return executeFacadeStatementsSyncInternal(unitId, unitType, statements, snapshot);
}

/**
 * Compiles a CSP-compliant unit-bound Facade execution program without `eval` or `new Function`.
 */
export function prepareSnapshotFacadeProgram(
  options: IPrepareContentExecutionOptions
): IPreparedContentExecutionProgram {
  const statements = parseFacadeStatements(options.code);

  return {
    unitId: options.unitId,
    unitType: options.unitType,
    statementCount: statements.length,

    async run<TSnapshot = unknown>(snapshot: TSnapshot) {
      const working = deepCloneSnapshot(snapshot);
      let mutated = false;
      const logs: unknown[] = [];
      const env = new Map<string, unknown>(
        Object.entries(
          buildUnitBoundFacadeBindings(
            options.unitId,
            options.unitType,
            working,
            () => {
              mutated = true;
            },
            logs
          )
        )
      );

      const evalNode = async (
        node: SafeExprNode
      ): Promise<{ value: unknown; thisArg?: unknown }> => {
        if (node.type === 'literal') {
          return { value: node.value };
        }
        if (node.type === 'identifier') {
          if (!env.has(node.name)) {
            throw new Error(`Unknown identifier "${node.name}" in Facade program.`);
          }
          return { value: env.get(node.name) };
        }
        if (node.type === 'array') {
          const vals: unknown[] = [];
          for (const item of node.items) {
            vals.push((await evalNode(item)).value);
          }
          return { value: vals };
        }
        if (node.type === 'object') {
          const out: Record<string, unknown> = {};
          for (const entry of node.entries) {
            out[entry.key] = (await evalNode(entry.value)).value;
          }
          return { value: out };
        }
        if (node.type === 'member') {
          const target = (await evalNode(node.object)).value;
          if (target === null || target === undefined) {
            throw new Error(`Cannot read property "${node.property}" of ${String(target)}.`);
          }
          if (!Object.prototype.hasOwnProperty.call(target, node.property) && !(node.property in Object(target))) {
            return { value: undefined, thisArg: target };
          }
          const propVal = (target as Record<string, unknown>)[node.property];
          return { value: propVal, thisArg: target };
        }
        // call
        const calleeRes = await evalNode(node.callee);
        if (typeof calleeRes.value !== 'function') {
          throw new Error('Attempted to call a non-function value in Facade program.');
        }
        const evaluatedArgs: unknown[] = [];
        for (const argNode of node.args) {
          evaluatedArgs.push((await evalNode(argNode)).value);
        }
        const invoked = await (calleeRes.value as (...a: unknown[]) => unknown).apply(
          calleeRes.thisArg,
          evaluatedArgs
        );
        return { value: invoked };
      };

      let lastValue: unknown;
      for (const stmt of statements) {
        if (stmt.type === 'var') {
          const res = await evalNode(stmt.expr);
          env.set(stmt.name, res.value);
          lastValue = res.value;
        } else if (stmt.type === 'return') {
          lastValue = stmt.expr ? (await evalNode(stmt.expr)).value : undefined;
          break;
        } else {
          lastValue = (await evalNode(stmt.expr)).value;
        }
      }

      return {
        result: lastValue,
        snapshot: working,
        mutated,
        logs,
      };
    },
  };
}

// ============================================================================
// Clean-Room Compilers: SVG-to-Slide & Typst-to-Doc
// ============================================================================

interface ISvgGroupTransform {
  tx: number;
  ty: number;
  sx: number;
  sy: number;
}

function parseSvgAttrMap(rawAttrs: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const attrRe = /([A-Za-z_:][A-Za-z0-9_.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m: RegExpExecArray | null;
  while ((m = attrRe.exec(rawAttrs)) !== null) {
    attrs[m[1]] = m[2] ?? m[3] ?? '';
  }
  return attrs;
}

function parseSvgTransformAttr(rawTransform: string | undefined, parent: ISvgGroupTransform): ISvgGroupTransform {
  let { tx, ty, sx, sy } = parent;
  if (!rawTransform) return { tx, ty, sx, sy };
  const trMatch = /translate\(\s*([+-]?\d*\.?\d+)(?:[\s,]+([+-]?\d*\.?\d+))?\s*\)/.exec(rawTransform);
  if (trMatch) {
    tx += Number(trMatch[1] ?? 0) * sx;
    ty += Number(trMatch[2] ?? 0) * sy;
  }
  const scMatch = /scale\(\s*([+-]?\d*\.?\d+)(?:[\s,]+([+-]?\d*\.?\d+))?\s*\)/.exec(rawTransform);
  if (scMatch) {
    const nsx = Number(scMatch[1] ?? 1);
    const nsy = Number(scMatch[2] ?? nsx);
    if (Number.isFinite(nsx) && Number.isFinite(nsy)) {
      sx *= nsx;
      sy *= nsy;
    }
  }
  return { tx, ty, sx, sy };
}

function decodeSvgEntities(str: string): string {
  return str
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function computeSvgPathBounds(d: string): { x: number; y: number; width: number; height: number } {
  const nums = (d.match(/[+-]?(?:\d+\.?\d*|\.\d+)/g) ?? []).map(Number).filter(Number.isFinite);
  if (nums.length < 2) {
    return { x: 40, y: 40, width: 120, height: 80 };
  }
  const xs: number[] = [];
  const ys: number[] = [];
  for (let i = 0; i + 1 < nums.length; i += 2) {
    xs.push(nums[i]);
    ys.push(nums[i + 1]);
  }
  const minX = Math.min(...xs);
  const maxX = Math.max(...xs);
  const minY = Math.min(...ys);
  const maxY = Math.max(...ys);
  return {
    x: minX,
    y: minY,
    width: Math.max(4, maxX - minX),
    height: Math.max(4, maxY - minY),
  };
}

/**
 * Clean-room SVG-to-Slide compiler (`Univer 1.6.3 svg-facade` parity):
 * compiles `<svg>` vector shapes (`<rect>`, `<circle>`, `<ellipse>`, `<line>`, `<polyline>`, `<polygon>`, `<path>`)
 * and `<text>` elements (with `<g transform="translate(...) scale(...)">`) into an editable `ISlideUnitData` presentation snapshot.
 */
export function compileSvgToSlideSnapshot(
  svgMarkup: string,
  options?: { id?: string; name?: string; slideId?: string; slideTitle?: string }
): ISlideUnitData {
  if (typeof svgMarkup !== 'string' || !svgMarkup.includes('<svg')) {
    throw new Error('compileSvgToSlideSnapshot requires valid <svg> markup.');
  }

  const rootMatch = /<svg\b([^>]*)>/i.exec(svgMarkup);
  const rootAttrs = parseSvgAttrMap(rootMatch?.[1] ?? '');

  let vbX = 0;
  let vbY = 0;
  let vbW = Number.parseFloat(rootAttrs.width ?? '960') || 960;
  let vbH = Number.parseFloat(rootAttrs.height ?? '540') || 540;
  if (rootAttrs.viewBox) {
    const parts = rootAttrs.viewBox
      .trim()
      .split(/[\s,]+/)
      .map(Number);
    if (parts.length === 4 && parts.every(Number.isFinite) && parts[2] > 0 && parts[3] > 0) {
      [vbX, vbY, vbW, vbH] = parts;
    }
  }

  const deck = createDefaultSlideUnitData({
    id: options?.id ?? `slides-svg-${generateRandomId(6)}`,
    name: options?.name ?? 'SVG Presentation',
  });
  deck.slideSize = {
    widthPt: vbW,
    heightPt: vbH,
    preset: vbW === 960 && vbH === 540 ? '16:9' : 'custom',
  };

  const firstSlideId = options?.slideId ?? deck.slideOrder[0] ?? 'slide-1';
  const slide: ISlidePage = {
    id: firstSlideId,
    title: options?.slideTitle ?? 'Imported SVG Slide',
    layoutId: 'blank',
    elements: {},
    elementOrder: [],
    animations: [],
  };
  deck.slides = { [firstSlideId]: slide };
  deck.slideOrder = [firstSlideId];
  deck.activeSlideId = firstSlideId;

  const groupStack: ISvgGroupTransform[] = [{ tx: -vbX, ty: -vbY, sx: 1, sy: 1 }];
  let elSeq = 1;

  const pushSlideEl = (el: ISlideElement) => {
    slide.elements[el.id] = el;
    slide.elementOrder.push(el.id);
  };

  const tokenRe =
    /<\/g\s*>|<g\b([^>]*?)(?:\/)?>|<text\b([^>]*)>([\s\S]*?)<\/text>|<(rect|circle|ellipse|line|polyline|polygon|path)\b([^>]*?)\/?>/gi;
  let match: RegExpExecArray | null;

  while ((match = tokenRe.exec(svgMarkup)) !== null) {
    const rawToken = match[0];
    if (/^<\/g/i.test(rawToken)) {
      if (groupStack.length > 1) groupStack.pop();
      continue;
    }
    const cur = groupStack[groupStack.length - 1];

    if (match[1] !== undefined && /^<g\b/i.test(rawToken)) {
      const gAttrs = parseSvgAttrMap(match[1]);
      if (!rawToken.endsWith('/>')) {
        groupStack.push(parseSvgTransformAttr(gAttrs.transform, cur));
      }
      continue;
    }

    if (match[2] !== undefined && match[3] !== undefined) {
      const tAttrs = parseSvgAttrMap(match[2]);
      const localTf = parseSvgTransformAttr(tAttrs.transform, cur);
      const rawInner = match[3].replace(/<[^>]+>/g, '');
      const textContent = decodeSvgEntities(rawInner).trim();
      if (!textContent) continue;

      const fontSize = Math.max(8, (Number.parseFloat(tAttrs['font-size'] ?? '18') || 18) * localTf.sy);
      const rawX = Number.parseFloat(tAttrs.x ?? '0') || 0;
      const rawY = Number.parseFloat(tAttrs.y ?? String(fontSize)) || fontSize;
      const estW = Math.max(48, textContent.length * fontSize * 0.65 + 16);
      const estH = Math.max(24, fontSize * 1.4);
      const anchor = tAttrs['text-anchor'];
      const worldX =
        localTf.tx +
        rawX * localTf.sx -
        (anchor === 'middle' ? estW / 2 : anchor === 'end' ? estW : 0);
      const worldY = Math.max(0, localTf.ty + rawY * localTf.sy - fontSize);

      const id = tAttrs.id || `svg-text-${elSeq++}`;
      const textEl = syncTextAndParagraphs({
        id,
        type: 'text',
        name: id,
        x: Math.round(worldX * 100) / 100,
        y: Math.round(worldY * 100) / 100,
        width: Math.round(estW * 100) / 100,
        height: Math.round(estH * 100) / 100,
        text: textContent,
        fontSize: Math.round(fontSize * 100) / 100,
        color: tAttrs.fill && tAttrs.fill !== 'none' ? tAttrs.fill : '#0f172a',
        align: anchor === 'middle' ? 'center' : anchor === 'end' ? 'right' : 'left',
        ...(tAttrs['font-weight'] === 'bold' || Number(tAttrs['font-weight']) >= 600
          ? { fontWeight: 'bold' as const }
          : {}),
      });
      pushSlideEl(textEl);
      continue;
    }

    const shapeTag = (match[4] ?? '').toLowerCase();
    const sAttrs = parseSvgAttrMap(match[5] ?? '');
    const localTf = parseSvgTransformAttr(sAttrs.transform, cur);
    const id = sAttrs.id || `svg-${shapeTag}-${elSeq++}`;
    const fillColor = sAttrs.fill && sAttrs.fill !== 'none' ? sAttrs.fill : 'transparent';
    const strokeColor = sAttrs.stroke && sAttrs.stroke !== 'none' ? sAttrs.stroke : '#334155';
    const strokeWidth = Number.parseFloat(sAttrs['stroke-width'] ?? '1') || 1;

    if (shapeTag === 'rect') {
      const x = localTf.tx + (Number.parseFloat(sAttrs.x ?? '0') || 0) * localTf.sx;
      const y = localTf.ty + (Number.parseFloat(sAttrs.y ?? '0') || 0) * localTf.sy;
      const width = Math.max(2, (Number.parseFloat(sAttrs.width ?? '100') || 100) * localTf.sx);
      const height = Math.max(2, (Number.parseFloat(sAttrs.height ?? '60') || 60) * localTf.sy);
      const rx = Number.parseFloat(sAttrs.rx ?? '0') || 0;
      pushSlideEl({
        id,
        type: 'shape',
        name: id,
        shapeType: rx > 0 ? 'roundRect' : 'rect',
        x,
        y,
        width,
        height,
        fillColor,
        strokeColor,
        strokeWidth,
        text: '',
      } as ISlideElement);
    } else if (shapeTag === 'circle' || shapeTag === 'ellipse') {
      const cx = Number.parseFloat(sAttrs.cx ?? '0') || 0;
      const cy = Number.parseFloat(sAttrs.cy ?? '0') || 0;
      const rx =
        shapeTag === 'circle'
          ? Number.parseFloat(sAttrs.r ?? '40') || 40
          : Number.parseFloat(sAttrs.rx ?? '50') || 50;
      const ry =
        shapeTag === 'circle'
          ? rx
          : Number.parseFloat(sAttrs.ry ?? '30') || 30;
      pushSlideEl({
        id,
        type: 'shape',
        name: id,
        shapeType: 'ellipse',
        x: localTf.tx + (cx - rx) * localTf.sx,
        y: localTf.ty + (cy - ry) * localTf.sy,
        width: Math.max(2, rx * 2 * localTf.sx),
        height: Math.max(2, ry * 2 * localTf.sy),
        fillColor,
        strokeColor,
        strokeWidth,
        text: '',
      } as ISlideElement);
    } else if (shapeTag === 'line') {
      const x1 = localTf.tx + (Number.parseFloat(sAttrs.x1 ?? '0') || 0) * localTf.sx;
      const y1 = localTf.ty + (Number.parseFloat(sAttrs.y1 ?? '0') || 0) * localTf.sy;
      const x2 = localTf.tx + (Number.parseFloat(sAttrs.x2 ?? '100') || 100) * localTf.sx;
      const y2 = localTf.ty + (Number.parseFloat(sAttrs.y2 ?? '0') || 0) * localTf.sy;
      pushSlideEl({
        id,
        type: 'shape',
        name: id,
        shapeType: 'line',
        x: Math.min(x1, x2),
        y: Math.min(y1, y2),
        width: Math.max(2, Math.abs(x2 - x1)),
        height: Math.max(2, Math.abs(y2 - y1)),
        fillColor: 'transparent',
        strokeColor,
        strokeWidth,
        text: '',
      } as unknown as ISlideElement);
    } else if (shapeTag === 'polygon' || shapeTag === 'polyline' || shapeTag === 'path') {
      const rawGeom = shapeTag === 'path' ? (sAttrs.d ?? '') : (sAttrs.points ?? '');
      const box = computeSvgPathBounds(rawGeom);
      pushSlideEl({
        id,
        type: 'shape',
        name: id,
        shapeType: shapeTag === 'polygon' ? 'triangle' : 'rect',
        x: localTf.tx + box.x * localTf.sx,
        y: localTf.ty + box.y * localTf.sy,
        width: Math.max(4, box.width * localTf.sx),
        height: Math.max(4, box.height * localTf.sy),
        fillColor,
        strokeColor,
        strokeWidth,
        text: '',
        ...(shapeTag === 'path' ? { svgPath: rawGeom } : { points: rawGeom }),
      } as unknown as ISlideElement);
    }
  }

  return deck;
}

function convertTypstInlineToMarkdown(line: string): string {
  // Preserve inline code spans and $math$ spans while converting Typst *bold* -> **bold** and _emph_ -> *emph*
  const saved: string[] = [];
  const masked = line.replace(/`[^`]+`|\$[^$]+\$/g, (tok) => {
    const idx = saved.length;
    saved.push(tok);
    return `\x01TYP_${idx}\x02`;
  });

  const withBold = masked.replace(/(?<!\*)\*([^*\n]+)\*(?!\*)/g, '**$1**');
  const withEmph = withBold.replace(/(?<![A-Za-z0-9_])_([^_\n]+)_(?![A-Za-z0-9_])/g, '*$1*');

  return withEmph.replace(/\x01TYP_(\d+)\x02/g, (_m, idxStr) => saved[Number(idxStr)] ?? '');
}

function convertTypstTablesToMarkdown(source: string): string {
  let result = '';
  let idx = 0;

  while (idx < source.length) {
    const tableStart = source.indexOf('#table(', idx);
    if (tableStart < 0) {
      result += source.slice(idx);
      break;
    }
    result += source.slice(idx, tableStart);
    let cursor = tableStart + '#table('.length;
    let depth = 1;
    while (cursor < source.length && depth > 0) {
      const ch = source[cursor];
      if (ch === '(') depth++;
      else if (ch === ')') depth--;
      cursor++;
    }
    const inner = source.slice(tableStart + '#table('.length, cursor - 1);

    let colCount = 2;
    const colTupleMatch = /columns\s*:\s*\(([^)]*)\)/.exec(inner);
    const colNumMatch = /columns\s*:\s*(\d+)/.exec(inner);
    if (colTupleMatch) {
      colCount = Math.max(
        1,
        colTupleMatch[1]
          .split(',')
          .map((s) => s.trim())
          .filter(Boolean).length
      );
    } else if (colNumMatch) {
      colCount = Math.max(1, Number(colNumMatch[1]));
    }

    const cells: string[] = [];
    const cellRe = /\[([^\]]*)\]/g;
    let cm: RegExpExecArray | null;
    while ((cm = cellRe.exec(inner)) !== null) {
      cells.push(convertTypstInlineToMarkdown(cm[1].trim()));
    }

    if (cells.length > 0) {
      const rows: string[][] = [];
      for (let c = 0; c < cells.length; c += colCount) {
        const slice = cells.slice(c, c + colCount);
        while (slice.length < colCount) slice.push('');
        rows.push(slice);
      }
      const header = `| ${rows[0].join(' | ')} |`;
      const divider = `| ${rows[0].map(() => '---').join(' | ')} |`;
      const bodyRows = rows.slice(1).map((r) => `| ${r.join(' | ')} |`);
      result += `\n${[header, divider, ...bodyRows].join('\n')}\n`;
    }

    idx = cursor;
  }

  return result;
}

/**
 * Clean-room Typst-to-Doc compiler (`Univer 1.6.3 doc-typst-facade` parity):
 * compiles Typst markup (`= Heading`, `*bold*`, `_emph_`, `` `code` ``, `$math$`, `- bullet`, `+ numbered`, `#table(...)`)
 * into a structured Univer `IDocumentData` snapshot.
 */
export function compileTypstToDocSnapshot(
  typstMarkup: string,
  options?: { id?: string; title?: string }
): IDocumentData {
  if (typeof typstMarkup !== 'string') {
    throw new Error('compileTypstToDocSnapshot requires a string Typst source.');
  }

  let inferredTitle = options?.title;
  const docTitleMatch = /#set\s+document\s*\([^)]*title\s*:\s*"([^"]*)"[^)]*\)/.exec(typstMarkup);
  if (!inferredTitle && docTitleMatch) {
    inferredTitle = docTitleMatch[1];
  }

  const withoutSetRules = typstMarkup.replace(/^\s*#set\s+[^\n]+$/gm, '');
  const withMdTables = convertTypstTablesToMarkdown(withoutSetRules);

  const mdLines: string[] = [];
  let inCodeFence = false;
  let numberedCounter = 1;

  for (const rawLine of withMdTables.split(/\r?\n/)) {
    const trimmed = rawLine.trim();
    if (trimmed.startsWith('```')) {
      inCodeFence = !inCodeFence;
      mdLines.push(rawLine);
      continue;
    }
    if (inCodeFence || trimmed.startsWith('|')) {
      mdLines.push(rawLine);
      continue;
    }

    const headingMatch = /^(=+)\s+(.+)$/.exec(trimmed);
    if (headingMatch) {
      numberedCounter = 1;
      const level = Math.min(6, headingMatch[1].length);
      const headingText = convertTypstInlineToMarkdown(headingMatch[2].trim());
      if (!inferredTitle && level === 1) {
        inferredTitle = headingText.replace(/[*_`]/g, '');
      }
      mdLines.push(`${'#'.repeat(level)} ${headingText}`);
      continue;
    }

    const numberedMatch = /^\+\s+(.+)$/.exec(trimmed);
    if (numberedMatch) {
      mdLines.push(`${numberedCounter++}. ${convertTypstInlineToMarkdown(numberedMatch[1])}`);
      continue;
    }

    const bulletMatch = /^-\s+(.+)$/.exec(trimmed);
    if (bulletMatch) {
      numberedCounter = 1;
      mdLines.push(`- ${convertTypstInlineToMarkdown(bulletMatch[1])}`);
      continue;
    }

    numberedCounter = 1;
    mdLines.push(convertTypstInlineToMarkdown(rawLine));
  }

  const doc = importMarkdownToDocData(mdLines.join('\n'), inferredTitle ?? 'Typst Document');
  doc.id = options?.id ?? `doc-typst-${generateRandomId(6)}`;
  if (inferredTitle) {
    doc.title = inferredTitle;
  }
  return doc;
}

const CJK_CHAR_REGEX = /[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF]/;

function collectAllPdfStringsForCjkCheck(pdf: IPdfUnitData): {
  hasCjkText: boolean;
  cjkElementIds: string[];
} {
  const cjkElementIds: string[] = [];
  let metaHasCjk = false;

  for (const pid of pdf.document?.pageOrder ?? Object.keys(pdf.editState?.elementsByPage ?? {})) {
    const pageEls = pdf.editState?.elementsByPage?.[pid] ?? {};
    for (const el of Object.values(pageEls)) {
      if (!el || el.hidden) continue;
      const chunks: string[] = [];
      const anyEl = el as unknown as Record<string, unknown>;
      if (typeof anyEl.content === 'string') chunks.push(anyEl.content);
      if (typeof anyEl.label === 'string') chunks.push(anyEl.label);
      if (typeof anyEl.primaryText === 'string') chunks.push(anyEl.primaryText);
      if (typeof anyEl.secondaryText === 'string') chunks.push(anyEl.secondaryText);
      if (typeof anyEl.value === 'string') chunks.push(anyEl.value);
      if (el.type === PdfElementType.TEXT) {
        for (const sp of (el as IPdfTextElement).richSpans ?? []) {
          chunks.push(sp.text);
        }
      } else if (el.type === PdfElementType.LIST) {
        chunks.push(...(el.items ?? []));
      } else if (el.type === PdfElementType.TABLE) {
        for (const col of el.columns ?? []) chunks.push(col.header);
        for (const row of el.rows ?? []) chunks.push(...row);
      }
      if (chunks.some((str) => CJK_CHAR_REGEX.test(str))) {
        cjkElementIds.push(el.id);
      }
    }
  }

  const wmText = pdf.metadata?.watermarkConfig?.text ?? pdf.metadata?.watermarkText ?? '';
  const hf = pdf.metadata?.headerFooterConfig;
  const metaChunks = [
    wmText,
    hf?.headerLeft ?? '',
    hf?.headerCenter ?? '',
    hf?.headerRight ?? '',
    hf?.footerLeft ?? '',
    hf?.footerCenter ?? '',
    hf?.footerRight ?? '',
    ...(pdf.metadata?.bookmarks ?? []).map((b) => b.title),
  ];
  if (metaChunks.some((s) => CJK_CHAR_REGEX.test(s))) {
    metaHasCjk = true;
  }

  return {
    hasCjkText: cjkElementIds.length > 0 || metaHasCjk,
    cjkElementIds,
  };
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
    description:
      'List all registered Excel, Word, PDF, Bases, Slides, and Boards units available to the agent.',
    inputSchema: {
      type: 'object',
      properties: {
        unitType: {
          type: 'string',
          enum: ['excel', 'word', 'pdf', 'bases', 'slides', 'boards'],
          description: 'Optional product type filter.',
        },
      },
    },
  },
  {
    name: 'unit_inspect_health',
    description:
      'Inspect visual layout, relational integrity, and formula health across all 6 engines (Excel, Word, PDF, Bases, Slides, Boards).',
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
      'Compare two unit snapshots (or two registered units) across Excel, Word, PDF, Bases, Slides, and Boards with optional scope and cursor pagination.',
    inputSchema: {
      type: 'object',
      properties: {
        baseUnitId: { type: 'string' },
        targetUnitId: { type: 'string' },
        unitType: { type: 'string', enum: ['excel', 'word', 'pdf', 'bases', 'slides', 'boards'] },
        baseSnapshot: { type: 'object' },
        targetSnapshot: { type: 'object' },
        scope: { type: 'string' },
        detail: { type: 'string', enum: ['summary', 'full'] },
        changeTypes: { type: 'array' },
        cursor: { type: 'number' },
        limit: { type: 'number' },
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
    name: 'pdfs_inspect_and_validate',
    description:
      'Validate PDF unit structure, rotation-aware geometry bounds, required fields, CJK font requirements, and duplicate field keys.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        data: {
          type: 'object',
          description: 'Optional dataset/variable record validated against requiredVariables.',
        },
      },
    },
  },
  {
    name: 'pdfs_manipulate_pages',
    description:
      'Reorder, rotate, crop, remove, or add pages in a registered PDF unit snapshot.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'action'],
      properties: {
        unitId: { type: 'string' },
        action: {
          type: 'string',
          enum: ['reorder', 'rotate', 'crop', 'remove', 'add'],
        },
        pageId: { type: 'string' },
        pageIndex: { type: 'number' },
        pageIds: { type: 'array' },
        pageOrder: { type: 'array' },
        rotation: { type: 'number', enum: [0, 90, 180, 270] },
        cropBox: { type: 'object' },
        page: { type: 'object' },
      },
    },
  },
  {
    name: 'pdfs_replace_native_text',
    description:
      'Suppress an imported native PDF text span via suppressedSourceIds and insert/update an editable TEXT overlay element at its bounding box.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'newText'],
      properties: {
        unitId: { type: 'string' },
        spanId: { type: 'string' },
        pageId: { type: 'string' },
        searchText: { type: 'string' },
        newText: { type: 'string' },
        createOverlayElement: { type: 'boolean' },
        style: { type: 'object' },
      },
    },
  },
  {
    name: 'bases_list_tables',
    description:
      'List tables, fields, views, record counts, dashboards, and automation rules in a multi-dimensional Base unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
      },
    },
  },
  {
    name: 'bases_add_field',
    description:
      'Add a new typed field (text, number, currency, singleSelect, link, lookup, rollup, formula, etc.) to a Base table.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'name', 'type'],
      properties: {
        unitId: { type: 'string' },
        tableId: { type: 'string' },
        fieldId: { type: 'string' },
        name: { type: 'string' },
        type: { type: 'string' },
        required: { type: 'boolean' },
        config: { type: 'object' },
      },
    },
  },
  {
    name: 'bases_query_records',
    description:
      'Query evaluated, filtered, sorted, and grouped records plus summary aggregations from a Base table/view.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        tableId: { type: 'string' },
        viewId: { type: 'string' },
        searchQuery: { type: 'string' },
        filters: { type: 'array' },
        sorts: { type: 'array' },
        limit: { type: 'number' },
      },
    },
  },
  {
    name: 'bases_upsert_record',
    description:
      'Insert a new record or update an existing record in a Base table (keyed by fieldId or field name) and run matching automations.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'cells'],
      properties: {
        unitId: { type: 'string' },
        tableId: { type: 'string' },
        recordId: { type: 'string' },
        cells: { type: 'object' },
        runAutomations: { type: 'boolean' },
      },
    },
  },
  {
    name: 'bases_delete_records',
    description: 'Delete one or more records by recordIds from a Base table.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'recordIds'],
      properties: {
        unitId: { type: 'string' },
        tableId: { type: 'string' },
        recordIds: { type: 'array' },
      },
    },
  },
  {
    name: 'bases_run_automation',
    description:
      'Trigger a multi-step automation rule or event on a Base unit and return execution logs and queued webhooks.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        ruleId: { type: 'string' },
        tableId: { type: 'string' },
        recordId: { type: 'string' },
        trigger: { type: 'string' },
        webhookPayload: { type: 'object' },
      },
    },
  },
  {
    name: 'slides_list_pages',
    description:
      'List slides, dimensions, theme, masters/layouts, transitions, speaker notes, and element counts in a Slides deck unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
      },
    },
  },
  {
    name: 'slides_add_page',
    description:
      'Add a new slide page instantiated from a master layout to a Slides presentation unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        slideId: { type: 'string' },
        title: { type: 'string' },
        layoutId: { type: 'string' },
        speakerNotes: { type: 'string' },
        transition: { type: 'object' },
        insertIndex: { type: 'number' },
      },
    },
  },
  {
    name: 'slides_upsert_element',
    description:
      'Add or update a slide element (text, shape, table, chart, smartArt, codeBlock, video, audio, action, morphName) on a Slides page.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'element'],
      properties: {
        unitId: { type: 'string' },
        slideId: { type: 'string' },
        slideIndex: { type: 'number' },
        element: { type: 'object' },
      },
    },
  },
  {
    name: 'slides_set_notes',
    description: 'Update speaker notes and optional slide transition on a Slides page.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'speakerNotes'],
      properties: {
        unitId: { type: 'string' },
        slideId: { type: 'string' },
        slideIndex: { type: 'number' },
        speakerNotes: { type: 'string' },
        transition: { type: 'object' },
      },
    },
  },
  {
    name: 'slides_compile_dataset',
    description:
      'Compile ${...} scalar tokens, dynamic charts, and #{...} auto-paginated tables on a Slides deck unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'datasets'],
      properties: {
        unitId: { type: 'string' },
        datasets: { type: 'object' },
        maxRowsPerSlide: { type: 'number' },
        inPlace: { type: 'boolean' },
      },
    },
  },
  {
    name: 'boards_list_elements',
    description:
      'List infinite-canvas elements, frames, connectors, mindmap nodes, brainstorm status, and voting leaderboard on a Boards unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        type: { type: 'string' },
      },
    },
  },
  {
    name: 'boards_import_mermaid',
    description:
      'Parse Mermaid diagram syntax (flowchart, sequenceDiagram, classDiagram, stateDiagram-v2, mindmap) into editable elements on a Boards unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'mermaid'],
      properties: {
        unitId: { type: 'string' },
        mermaid: { type: 'string' },
        replaceExisting: { type: 'boolean' },
        originX: { type: 'number' },
        originY: { type: 'number' },
      },
    },
  },
  {
    name: 'boards_export_mermaid',
    description: 'Export a Boards unit (or selected elements) into clean Mermaid diagram syntax.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        direction: { type: 'string', enum: ['TD', 'TB', 'LR', 'RL', 'BT'] },
        elementIds: { type: 'array' },
      },
    },
  },
  {
    name: 'boards_upsert_elements',
    description:
      'Add or update one or more whiteboard elements (sticky, shape, text, frame, connector, mindmap, table, entityCard, swimlane, chart) on a Boards unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'elements'],
      properties: {
        unitId: { type: 'string' },
        elements: { type: 'array' },
      },
    },
  },
  {
    name: 'boards_layout_mindmap',
    description:
      'Auto-layout mindmap trees on a Boards unit using clean non-overlapping hierarchical spacing.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        rootId: { type: 'string' },
        direction: { type: 'string', enum: ['right', 'left', 'both'] },
      },
    },
  },
  {
    name: 'univer_find_api',
    description:
      'Search the offline catalog of @yudaocode/univer-sheets, docs, pdfs, bases, slides, boards, and runtime-bundle Facade & SDK APIs.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string' },
        package: {
          type: 'string',
          enum: [
            '@yudaocode/univer-sheets',
            '@yudaocode/univer-docs',
            '@yudaocode/univer-pdfs',
            '@yudaocode/univer-bases',
            '@yudaocode/univer-slides',
            '@yudaocode/univer-boards',
            '@yudaocode/univer-runtime-bundle',
          ],
        },
        limit: { type: 'number' },
      },
    },
  },
  {
    name: 'worktree_create_and_commit',
    description:
      'Create an isolated draft worktree from a trunk unit (or commit onto an existing worktree) across all 6 engines without modifying trunk.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        worktreeId: { type: 'string' },
        sheetId: { type: 'string' },
        author: { type: 'string' },
        summary: { type: 'string' },
        snapshot: { type: 'object' },
        cellWrites: { type: 'object' },
        sdtValues: { type: 'object' },
        pdfElementWrites: {
          type: 'array',
          description:
            'Array of { pageIndex?, pageId?, elementId?, fieldKey?, patch } element updates applied to PDF worktree draft.',
        },
        pdfFormValues: {
          type: 'object',
          description: 'Map of PDF form fieldKey/elementId to string or boolean value.',
        },
        baseRecordWrites: {
          type: 'array',
          description:
            'Array of { tableId?, recordId?, cells } record inserts/updates applied to a Bases worktree draft.',
        },
        slideElementWrites: {
          type: 'array',
          description:
            'Array of { slideId?, slideIndex?, elementId?, patch } element updates applied to a Slides worktree draft.',
        },
        boardElementWrites: {
          type: 'array',
          description: 'Array of whiteboard element payloads upserted onto a Boards worktree draft.',
        },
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
  {
    name: 'univer_capture_unit_screenshot',
    description:
      'Deterministically render a vector SVG screenshot for any registered Excel, Word, PDF, Bases, Slides (single or contact-sheet grid), or Boards (optional focusBounds) unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        sheetId: { type: 'string' },
        rangeA1: { type: 'string' },
        pageNumbers: { type: 'array' },
        slideId: { type: 'string' },
        slideIndex: { type: 'number' },
        contactSheetColumns: { type: 'number' },
        includeHiddenSlides: { type: 'boolean' },
        tableId: { type: 'string' },
        viewId: { type: 'string' },
        mode: { type: 'string', enum: ['auto', 'grid', 'pivot', 'dashboard'] },
        frameId: { type: 'string' },
        elementIds: { type: 'array' },
        focusBounds: { type: 'object' },
      },
    },
  },
  {
    name: 'univer_lint_slide_glyph_layout',
    description:
      'Run tight glyph-ink layout lint on a Slides presentation to detect text-off-page, text-escapes-container, and text-overlaps-text defects.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        slideId: { type: 'string' },
        tolerancePt: { type: 'number' },
      },
    },
  },
  {
    name: 'univer_lint_board_connector_routes',
    description:
      'Run rendered polyline connector route lint on a Boards whiteboard to detect connector-crosses-element, connector-intersection, colliding-arrowheads, and conflicting-labels with focusBounds.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        focusPadding: { type: 'number' },
      },
    },
  },
  {
    name: 'univer_convert_pdf',
    description:
      'Convert a registered PDF unit into standard docx, xlsx, pptx, or csv output.',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'format'],
      properties: {
        unitId: { type: 'string' },
        format: { type: 'string', enum: ['docx', 'xlsx', 'pptx', 'csv'] },
      },
    },
  },
  {
    name: 'univer_query_base_pivot',
    description:
      'Compute a multi-dimensional Base Pivot View matrix, totals, and vector chart SVG on a registered Bases unit.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        tableId: { type: 'string' },
        viewId: { type: 'string' },
        pivotConfig: { type: 'object' },
      },
    },
  },
  {
    name: 'univer_show_api',
    description:
      'Show exact Univer Facade API symbol signatures and descriptions for an array of symbol names (e.g. ["FRange.setValues", "FCollaboration"]).',
    inputSchema: {
      type: 'object',
      required: ['symbols'],
      properties: {
        symbols: {
          type: 'array',
          description: 'List of Facade symbols such as "FWorksheet.getRange" or "FRange.setValues".',
        },
      },
    },
  },
  {
    name: 'univer_inspect_content',
    description:
      'Unified selector-based content inspection across Workbook, Worksheet, Range, Document, Paragraph, Presentation, Slide, Base, Board, and PDF units.',
    inputSchema: {
      type: 'object',
      required: ['unitId'],
      properties: {
        unitId: { type: 'string' },
        selector: {
          type: 'object',
          description: 'Optional selector object or kind filter.',
        },
      },
    },
  },
  {
    name: 'univer_execute_facade_code',
    description:
      'Execute sandboxed, CSP-compliant Univer Facade statements against a registered unit handle (workbook, doc, presentation, base, board, or pdf).',
    inputSchema: {
      type: 'object',
      required: ['unitId', 'code'],
      properties: {
        unitId: { type: 'string' },
        code: { type: 'string', description: 'Facade method chain / statement script.' },
        dryRun: { type: 'boolean' },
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
            if (
              args.scope !== undefined ||
              args.detail !== undefined ||
              args.changeTypes !== undefined ||
              args.cursor !== undefined ||
              args.limit !== undefined
            ) {
              const session = prepareUnitComparison(unitType, baseSnap, targetSnap);
              const page = session.query({
                scope: args.scope ? String(args.scope) : undefined,
                detail: args.detail === 'summary' ? 'summary' : 'full',
                changeTypes: Array.isArray(args.changeTypes)
                  ? (args.changeTypes as UnitDiffChangeType[])
                  : undefined,
                cursor: typeof args.cursor === 'number' ? args.cursor : undefined,
                limit: typeof args.limit === 'number' ? args.limit : undefined,
              });
              return okResult({
                unitType,
                ...page,
                summary: session.getSummary(args.scope ? String(args.scope) : undefined),
              });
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

          case 'pdfs_inspect_and_validate': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'pdf') {
              return errResult(`PDF unit "${unitId}" not found.`);
            }
            const pdf = unit.snapshot as IPdfUnitData;
            const issues: Array<{
              code: string;
              severity: 'error' | 'warning';
              message: string;
              pageId?: string;
              elementId?: string;
              fieldKey?: string;
            }> = [];

            const pageOrder = pdf.document?.pageOrder ?? [];
            const pagesMap = pdf.document?.pages ?? {};
            if (!pdf.document || pageOrder.length === 0) {
              issues.push({
                code: 'INVALID_STRUCTURE',
                severity: 'error',
                message: 'PDF document is missing pageOrder or has 0 pages.',
              });
            }
            const docSize = pdf.document?.pageSize;
            if (!docSize || docSize.width <= 0 || docSize.height <= 0) {
              issues.push({
                code: 'INVALID_PAGE_SIZE',
                severity: 'error',
                message: 'PDF document pageSize must have positive width and height.',
              });
            }

            let elementCount = 0;
            const fieldKeyOwners = new Map<string, string[]>();

            for (const pid of pageOrder) {
              const pDef = pagesMap[pid];
              if (!pDef) {
                issues.push({
                  code: 'ORPHAN_PAGE_ID',
                  severity: 'error',
                  pageId: pid,
                  message: `Page "${pid}" in pageOrder is missing from document.pages.`,
                });
              } else if (
                pDef.pageSize &&
                (pDef.pageSize.width <= 0 || pDef.pageSize.height <= 0)
              ) {
                issues.push({
                  code: 'INVALID_PAGE_SIZE',
                  severity: 'error',
                  pageId: pid,
                  message: `Page "${pid}" has non-positive pageSize dimensions.`,
                });
              }

              const pageEls = pdf.editState?.elementsByPage?.[pid] ?? {};
              for (const el of Object.values(pageEls)) {
                if (!el || el.hidden) continue;
                elementCount += 1;
                if (el.transform.width <= 0 || el.transform.height <= 0) {
                  issues.push({
                    code: 'INVALID_ELEMENT_BOUNDS',
                    severity: 'error',
                    pageId: pid,
                    elementId: el.id,
                    message: `Element "${el.id}" has non-positive width or height.`,
                  });
                }
                const fKey = el.fieldKey || el.formFieldName;
                if (fKey && el.type !== PdfElementType.RADIO_GROUP) {
                  const list = fieldKeyOwners.get(fKey) ?? [];
                  list.push(el.id);
                  fieldKeyOwners.set(fKey, list);
                }
              }
            }

            const duplicateFieldKeys: string[] = [];
            for (const [fKey, owners] of fieldKeyOwners.entries()) {
              if (owners.length > 1) {
                duplicateFieldKeys.push(fKey);
                issues.push({
                  code: 'DUPLICATE_FIELD_KEY',
                  severity: 'warning',
                  fieldKey: fKey,
                  elementId: owners[0],
                  message: `Duplicate form field key "${fKey}" shared by elements: ${owners.join(', ')}.`,
                });
              }
            }

            const visualHealth = inspectUnitVisualHealth('pdf', pdf);
            for (const vIssue of visualHealth.issues) {
              issues.push({
                code: vIssue.code,
                severity: vIssue.severity,
                message: vIssue.message,
                pageId: vIssue.location.pageId,
                elementId: vIssue.location.elementId,
              });
            }

            const formValidation = validatePdfFormFields(pdf);
            for (const fIssue of formValidation.issues) {
              const alreadyReportedEmpty = issues.some(
                (i) => i.code === 'EMPTY_REQUIRED_FIELD' && i.elementId === fIssue.elementId
              );
              if (!alreadyReportedEmpty) {
                issues.push({
                  code: fIssue.reason === 'required' ? 'EMPTY_REQUIRED_FIELD' : 'FORM_VALIDATION_ERROR',
                  severity: 'error',
                  pageId: fIssue.pageId,
                  elementId: fIssue.elementId,
                  fieldKey: fIssue.fieldName,
                  message: fIssue.message,
                });
              }
            }

            const varValidation = validatePdfTemplateVariables(
              pdf,
              args.data as Record<string, unknown> | undefined
            );
            if (!varValidation.valid && args.data !== undefined) {
              for (const missingVar of varValidation.missingVariables) {
                issues.push({
                  code: 'MISSING_REQUIRED_VARIABLE',
                  severity: 'error',
                  fieldKey: missingVar,
                  message: `Required template variable "${missingVar}" is missing from supplied data.`,
                });
              }
            }

            const cjkCheck = collectAllPdfStringsForCjkCheck(pdf);
            const hasEmbeddedFontResource = Object.values(pdf.resourceBindings ?? {}).some(
              (r) => r?.type === 'font'
            );

            const errorCount = issues.filter((i) => i.severity === 'error').length;
            const warningCount = issues.filter((i) => i.severity === 'warning').length;

            return okResult({
              unitId,
              valid: errorCount === 0,
              errorCount,
              warningCount,
              pageCount: pageOrder.length,
              elementCount,
              hasCjkText: cjkCheck.hasCjkText,
              cjkElementIds: cjkCheck.cjkElementIds,
              requiresCjkFont: cjkCheck.hasCjkText && !hasEmbeddedFontResource,
              hasEmbeddedFontResource,
              duplicateFieldKeys,
              missingVariables: varValidation.missingVariables,
              formValues: extractPdfFormValues(pdf),
              issues,
            });
          }

          case 'pdfs_manipulate_pages': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'pdf') {
              return errResult(`PDF unit "${unitId}" not found.`);
            }
            const action = String(args.action ?? '');
            const pdf = ensurePdfStructure(deepCloneSnapshot(unit.snapshot as IPdfUnitData));

            const resolveTargetPageIds = (): string[] => {
              if (Array.isArray(args.pageIds) && args.pageIds.length > 0) {
                return args.pageIds.map((p) =>
                  typeof p === 'number' ? pdf.document.pageOrder[p] : String(p)
                ).filter(Boolean);
              }
              if (args.pageId !== undefined) {
                return [String(args.pageId)];
              }
              if (typeof args.pageIndex === 'number') {
                const resolved = pdf.document.pageOrder[args.pageIndex];
                return resolved ? [resolved] : [];
              }
              return pdf.document.pageOrder[0] ? [pdf.document.pageOrder[0]] : [];
            };

            if (action === 'reorder') {
              if (!Array.isArray(args.pageOrder) || args.pageOrder.length === 0) {
                return errResult('pdfs_manipulate_pages action="reorder" requires a non-empty pageOrder array.');
              }
              const mappedOrder: string[] = [];
              for (const item of args.pageOrder) {
                const pid =
                  typeof item === 'number' ? pdf.document.pageOrder[item] : String(item);
                if (!pid || !pdf.document.pages[pid]) {
                  return errResult(`Unknown page identifier "${String(item)}" in pageOrder.`);
                }
                if (!mappedOrder.includes(pid)) {
                  mappedOrder.push(pid);
                }
              }
              for (const existingPid of pdf.document.pageOrder) {
                if (!mappedOrder.includes(existingPid)) {
                  mappedOrder.push(existingPid);
                }
              }
              pdf.document.pageOrder = mappedOrder;
            } else if (action === 'rotate') {
              const rot = Number(args.rotation ?? 0);
              if (![0, 90, 180, 270].includes(rot)) {
                return errResult(`Invalid PDF page rotation "${String(args.rotation)}". Expected 0, 90, 180, or 270.`);
              }
              const targets = resolveTargetPageIds();
              if (targets.length === 0) {
                return errResult('Target page not found for rotate action.');
              }
              for (const pid of targets) {
                if (!pdf.document.pages[pid]) {
                  return errResult(`Page "${pid}" does not exist.`);
                }
                pdf.document.pages[pid].rotation = rot as PdfPageRotation;
              }
            } else if (action === 'crop') {
              const targets = resolveTargetPageIds();
              if (targets.length === 0) {
                return errResult('Target page not found for crop action.');
              }
              const rawCrop = args.cropBox as IPdfCropBox | null | undefined;
              if (rawCrop !== null && rawCrop !== undefined) {
                if (
                  typeof rawCrop.width !== 'number' ||
                  typeof rawCrop.height !== 'number' ||
                  rawCrop.width <= 0 ||
                  rawCrop.height <= 0
                ) {
                  return errResult('cropBox requires positive numeric width and height.');
                }
              }
              for (const pid of targets) {
                if (!pdf.document.pages[pid]) {
                  return errResult(`Page "${pid}" does not exist.`);
                }
                if (!rawCrop) {
                  delete pdf.document.pages[pid].cropBox;
                } else {
                  pdf.document.pages[pid].cropBox = {
                    left: Number(rawCrop.left ?? 0),
                    top: Number(rawCrop.top ?? 0),
                    width: Number(rawCrop.width),
                    height: Number(rawCrop.height),
                  };
                }
              }
            } else if (action === 'remove') {
              const targets = new Set(resolveTargetPageIds());
              if (targets.size === 0) {
                return errResult('Target page not found for remove action.');
              }
              if (targets.size >= pdf.document.pageOrder.length) {
                return errResult('Cannot remove all pages from a PDF document; at least 1 page must remain.');
              }
              for (const pid of targets) {
                delete pdf.document.pages[pid];
                delete pdf.editState.elementsByPage[pid];
                delete pdf.editState.elementOrderByPage[pid];
              }
              pdf.document.pageOrder = pdf.document.pageOrder.filter((pid) => !targets.has(pid));
            } else if (action === 'add') {
              const rawPage = (args.page ?? {}) as Partial<IPdfPage>;
              const newPageId =
                rawPage.id || `page-${pdf.document.pageOrder.length + 1}-${Date.now().toString(36)}`;
              pdf.document.pages[newPageId] = {
                id: newPageId,
                title: rawPage.title ?? `Page ${pdf.document.pageOrder.length + 1}`,
                backgroundColor: rawPage.backgroundColor ?? '#FFFFFF',
                ...(rawPage.pageSize ? { pageSize: deepCloneSnapshot(rawPage.pageSize) } : {}),
                ...(rawPage.rotation !== undefined ? { rotation: rawPage.rotation } : {}),
                ...(rawPage.cropBox ? { cropBox: deepCloneSnapshot(rawPage.cropBox) } : {}),
              };
              pdf.document.pageOrder.push(newPageId);
              pdf.editState.elementsByPage[newPageId] =
                pdf.editState.elementsByPage[newPageId] ?? {};
              pdf.editState.elementOrderByPage[newPageId] =
                pdf.editState.elementOrderByPage[newPageId] ?? [];
            } else {
              return errResult(`Unsupported pdfs_manipulate_pages action: "${action}".`);
            }

            unit.snapshot = pdf;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              action,
              pageCount: pdf.document.pageOrder.length,
              pageOrder: [...pdf.document.pageOrder],
              pages: deepCloneSnapshot(pdf.document.pages),
            });
          }

          case 'pdfs_replace_native_text': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'pdf') {
              return errResult(`PDF unit "${unitId}" not found.`);
            }
            if (args.newText === undefined) {
              return errResult('pdfs_replace_native_text requires newText.');
            }
            const newText = String(args.newText);
            const spanId = args.spanId ? String(args.spanId) : undefined;
            const searchText = args.searchText ? String(args.searchText) : undefined;
            if (!spanId && !searchText) {
              return errResult('pdfs_replace_native_text requires either spanId or searchText.');
            }

            const pdf = ensurePdfStructure(deepCloneSnapshot(unit.snapshot as IPdfUnitData));
            const rawSpansByPage =
              pdf.editState.nativeTextSpansByPage ?? pdf.metadata?.nativeTextSpansByPage ?? {};
            const nextSpansByPage = deepCloneSnapshot(rawSpansByPage) as Record<
              string,
              IPdfNativeTextSpan[]
            >;
            const suppressedSet = new Set(pdf.editState.suppressedSourceIds ?? []);
            const targetPageFilter = args.pageId ? String(args.pageId) : undefined;

            const matchedSpans: Array<{ pageId: string; span: IPdfNativeTextSpan }> = [];
            for (const [pid, spans] of Object.entries(nextSpansByPage)) {
              if (targetPageFilter && pid !== targetPageFilter) continue;
              for (const sp of spans ?? []) {
                if (spanId && sp.id === spanId) {
                  matchedSpans.push({ pageId: sp.pageId || pid, span: sp });
                } else if (!spanId && searchText && sp.text.includes(searchText)) {
                  matchedSpans.push({ pageId: sp.pageId || pid, span: sp });
                }
              }
            }

            if (matchedSpans.length === 0) {
              return errResult(
                `No matching native PDF text span found for ${spanId ? `spanId="${spanId}"` : `searchText="${searchText}"`}.`
              );
            }

            const createOverlay = args.createOverlayElement !== false;
            const customStyle = (args.style ?? {}) as Partial<IPdfTextStyle>;
            const createdOrUpdatedElementIds: string[] = [];

            for (const { pageId: pid, span } of matchedSpans) {
              const replacedContent =
                !spanId && searchText ? span.text.split(searchText).join(newText) : newText;
              span.suppressed = true;
              suppressedSet.add(span.id);

              if (!pdf.document.pages[pid]) {
                pdf.document.pages[pid] = { id: pid, title: pid };
                if (!pdf.document.pageOrder.includes(pid)) {
                  pdf.document.pageOrder.push(pid);
                }
              }

              if (createOverlay) {
                pdf.editState.elementsByPage[pid] = pdf.editState.elementsByPage[pid] ?? {};
                pdf.editState.elementOrderByPage[pid] =
                  pdf.editState.elementOrderByPage[pid] ?? [];

                const existingPromoted = Object.values(pdf.editState.elementsByPage[pid]).find(
                  (el) =>
                    (el.metadata as Record<string, unknown> | undefined)
                      ?.promotedFromNativeSpanId === span.id
                ) as IPdfTextElement | undefined;

                if (existingPromoted) {
                  existingPromoted.content = replacedContent;
                  existingPromoted.style = {
                    ...(existingPromoted.style ?? {}),
                    ...customStyle,
                  };
                  createdOrUpdatedElementIds.push(existingPromoted.id);
                } else {
                  const overlayId = `el-native-${span.id}`;
                  const promoted: IPdfTextElement = {
                    id: overlayId,
                    type: PdfElementType.TEXT,
                    name: 'Promoted Native Text',
                    content: replacedContent,
                    metadata: {
                      promotedFromNativeSpanId: span.id,
                    },
                    transform: {
                      left: span.left,
                      top: span.top,
                      width: span.width,
                      height: span.height,
                      angle: 0,
                    },
                    style: {
                      fontFamily: 'Inter, PingFang SC, Microsoft YaHei, sans-serif',
                      fontSize: span.fontSize || 11,
                      fontWeight: 'normal',
                      color: '#1B1C1F',
                      backgroundColor: '#FFFFFF',
                      textAlign: 'left',
                      verticalAlign: 'middle',
                      lineHeight: 1.2,
                      padding: 1,
                      ...customStyle,
                    },
                  };
                  pdf.editState.elementsByPage[pid][overlayId] = promoted;
                  if (!pdf.editState.elementOrderByPage[pid].includes(overlayId)) {
                    pdf.editState.elementOrderByPage[pid].push(overlayId);
                  }
                  createdOrUpdatedElementIds.push(overlayId);
                }
              } else {
                span.text = replacedContent;
              }
            }

            pdf.editState.suppressedSourceIds = Array.from(suppressedSet);
            pdf.editState.nativeTextSpansByPage = nextSpansByPage;
            if (pdf.metadata?.nativeTextSpansByPage !== undefined) {
              pdf.metadata.nativeTextSpansByPage = deepCloneSnapshot(nextSpansByPage);
            }

            unit.snapshot = pdf;
            syncUpdatedUnit(unit);

            return okResult({
              unitId,
              replacedSpanIds: matchedSpans.map((m) => m.span.id),
              suppressedSourceIds: [...pdf.editState.suppressedSourceIds],
              elementIds: createdOrUpdatedElementIds,
            });
          }

          case 'bases_list_tables': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'bases') {
              return errResult(`Bases unit "${unitId}" not found.`);
            }
            const base = unit.snapshot as IBaseUnitData;
            const tableOrder = base.tableOrder ?? Object.keys(base.tables ?? {});
            const tables = tableOrder
              .map((tid) => base.tables?.[tid])
              .filter((t): t is IBaseTable => Boolean(t))
              .map((t) => ({
                id: t.id,
                name: t.name,
                primaryFieldId: t.primaryFieldId,
                recordCount: t.recordOrder?.length ?? Object.keys(t.records ?? {}).length,
                fields: (t.fieldOrder ?? Object.keys(t.fields ?? {}))
                  .map((fid) => t.fields?.[fid])
                  .filter((f): f is IBaseField => Boolean(f))
                  .map((f) => ({
                    id: f.id,
                    name: f.name,
                    type: f.type,
                    isPrimary: Boolean(f.isPrimary),
                    required: Boolean(f.required),
                    config: f.config ? deepCloneSnapshot(f.config) : undefined,
                  })),
                views: (t.viewOrder ?? Object.keys(t.views ?? {}))
                  .map((vid) => t.views?.[vid])
                  .filter(Boolean)
                  .map((v) => ({ id: v.id, name: v.name, type: v.type })),
              }));
            return okResult({
              unitId,
              name: base.name,
              activeTableId: base.activeTableId,
              tableCount: tables.length,
              tables,
              dashboardCount: base.dashboards?.length ?? 0,
              automationCount: base.automations?.length ?? 0,
            });
          }

          case 'bases_add_field': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'bases') {
              return errResult(`Bases unit "${unitId}" not found.`);
            }
            const fieldName = String(args.name ?? '').trim();
            const fieldType = String(args.type ?? 'text') as BaseFieldType;
            if (!fieldName) {
              return errResult('bases_add_field requires a non-empty field name.');
            }
            const base = deepCloneSnapshot(unit.snapshot as IBaseUnitData);
            const table = resolveTargetBaseTable(
              base,
              args.tableId ? String(args.tableId) : undefined
            );
            if (!table) {
              return errResult(`Target table not found in Bases unit "${unitId}".`);
            }
            const fieldId =
              (typeof args.fieldId === 'string' && args.fieldId.trim()) ||
              `fld_${generateRandomId(6)}`;
            const newField: IBaseField = {
              id: fieldId,
              name: fieldName,
              type: fieldType,
              required: Boolean(args.required),
              ...(args.config && typeof args.config === 'object'
                ? { config: deepCloneSnapshot(args.config as IBaseFieldConfig) }
                : {}),
            };
            table.fields[fieldId] = newField;
            if (!table.fieldOrder.includes(fieldId)) {
              table.fieldOrder.push(fieldId);
            }
            base.rev = (base.rev ?? 1) + 1;
            unit.snapshot = base;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              tableId: table.id,
              field: deepCloneSnapshot(newField),
            });
          }

          case 'bases_query_records': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'bases') {
              return errResult(`Bases unit "${unitId}" not found.`);
            }
            const base = unit.snapshot as IBaseUnitData;
            const table = resolveTargetBaseTable(
              base,
              args.tableId ? String(args.tableId) : undefined
            );
            if (!table) {
              return errResult(`Target table not found in Bases unit "${unitId}".`);
            }
            const q = queryBaseTableView(
              base,
              table.id,
              args.viewId ? String(args.viewId) : undefined,
              {
                ...(args.searchQuery !== undefined ? { searchQuery: String(args.searchQuery) } : {}),
                ...(Array.isArray(args.filters) ? { filters: args.filters as IBaseFilterRule[] } : {}),
                ...(Array.isArray(args.sorts) ? { sorts: args.sorts as IBaseSortRule[] } : {}),
              }
            );
            const limit =
              typeof args.limit === 'number' && args.limit > 0
                ? Math.floor(args.limit)
                : q.rows.length;
            const rows = q.rows.slice(0, limit).map((r) => ({
              recordId: r.recordId,
              values: deepCloneSnapshot(r.values),
              displayValues: deepCloneSnapshot(r.displayValues),
              rowColor: r.rowColor,
            }));
            return okResult({
              unitId,
              tableId: q.table.id,
              viewId: q.view.id,
              viewType: q.view.type,
              totalRecordCount: q.totalRecordCount,
              filteredRecordCount: q.filteredRecordCount,
              fields: q.visibleFields.map((f) => ({ id: f.id, name: f.name, type: f.type })),
              rows,
              summaryByField: deepCloneSnapshot(q.summaryByField),
            });
          }

          case 'bases_upsert_record': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'bases') {
              return errResult(`Bases unit "${unitId}" not found.`);
            }
            const cells = args.cells as Record<string, unknown> | undefined;
            if (!cells || typeof cells !== 'object') {
              return errResult('bases_upsert_record requires a cells object.');
            }
            const base = deepCloneSnapshot(unit.snapshot as IBaseUnitData);
            const table = resolveTargetBaseTable(
              base,
              args.tableId ? String(args.tableId) : undefined
            );
            if (!table) {
              return errResult(`Target table not found in Bases unit "${unitId}".`);
            }
            const upsertRes = upsertBaseRecordInTable(
              base,
              table,
              args.recordId ? String(args.recordId) : undefined,
              cells,
              args.runAutomations !== false
            );
            unit.snapshot = base;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              tableId: table.id,
              ...upsertRes,
              record: deepCloneSnapshot(table.records[upsertRes.recordId]),
            });
          }

          case 'bases_delete_records': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'bases') {
              return errResult(`Bases unit "${unitId}" not found.`);
            }
            const recordIds = Array.isArray(args.recordIds) ? args.recordIds.map(String) : [];
            if (recordIds.length === 0) {
              return errResult('bases_delete_records requires a non-empty recordIds array.');
            }
            const base = deepCloneSnapshot(unit.snapshot as IBaseUnitData);
            const table = resolveTargetBaseTable(
              base,
              args.tableId ? String(args.tableId) : undefined
            );
            if (!table) {
              return errResult(`Target table not found in Bases unit "${unitId}".`);
            }
            const idSet = new Set(recordIds);
            let deletedCount = 0;
            for (const rid of idSet) {
              if (table.records[rid]) {
                delete table.records[rid];
                deletedCount += 1;
              }
            }
            table.recordOrder = table.recordOrder.filter((rid) => !idSet.has(rid));
            base.rev = (base.rev ?? 1) + 1;
            unit.snapshot = base;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              tableId: table.id,
              deletedCount,
              remainingCount: table.recordOrder.length,
            });
          }

          case 'bases_run_automation': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'bases') {
              return errResult(`Bases unit "${unitId}" not found.`);
            }
            const base = deepCloneSnapshot(unit.snapshot as IBaseUnitData);
            const ruleId = args.ruleId ? String(args.ruleId) : undefined;
            const matchedRule = ruleId
              ? base.automations?.find((r) => r.id === ruleId)
              : base.automations?.[0];
            const table = resolveTargetBaseTable(
              base,
              args.tableId ? String(args.tableId) : matchedRule?.tableId
            );
            if (!table) {
              return errResult(`Target table not found for automation in "${unitId}".`);
            }
            const recordId = args.recordId
              ? String(args.recordId)
              : table.recordOrder?.[0];
            const trigger = (args.trigger ??
              (ruleId ? 'manual' : matchedRule?.trigger ?? 'manual')) as
              | BaseAutomationTriggerType
              | 'manual';
            const execRes = runBaseAutomationsInPlaceSync(base, {
              trigger,
              tableId: table.id,
              recordId,
              ruleId,
              webhookPayload: args.webhookPayload,
            });
            base.rev = (base.rev ?? 1) + 1;
            unit.snapshot = base;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              executedRuleIds: execRes.executedRuleIds,
              logs: deepCloneSnapshot(execRes.logs),
              queuedWebhooks: deepCloneSnapshot(execRes.queuedWebhooks),
            });
          }

          case 'slides_list_pages': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'slides') {
              return errResult(`Slides unit "${unitId}" not found.`);
            }
            const deck = unit.snapshot as ISlideUnitData;
            const slideOrder = deck.slideOrder ?? Object.keys(deck.slides ?? {});
            const slides = slideOrder
              .map((sid, idx) => {
                const s = deck.slides?.[sid];
                if (!s) return null;
                return {
                  index: idx,
                  id: s.id,
                  title: s.title,
                  layoutId: s.layoutId,
                  hidden: Boolean(s.hidden),
                  transition: s.transition ? deepCloneSnapshot(s.transition) : undefined,
                  speakerNotes: s.speakerNotes ?? '',
                  elementCount: s.elementOrder?.length ?? Object.keys(s.elements ?? {}).length,
                };
              })
              .filter(Boolean);
            return okResult({
              unitId,
              name: deck.name,
              slideSize: deepCloneSnapshot(deck.slideSize),
              themeName: deck.theme?.name,
              masterCount: deck.masters?.length ?? 0,
              layoutCount: deck.layouts?.length ?? 0,
              slideCount: slides.length,
              slides,
            });
          }

          case 'slides_add_page': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'slides') {
              return errResult(`Slides unit "${unitId}" not found.`);
            }
            const deck = deepCloneSnapshot(unit.snapshot as ISlideUnitData);
            const layouts = deck.layouts?.length ? deck.layouts : createDefaultSlideLayouts();
            const layout = findLayoutByTypeOrId(
              layouts,
              args.layoutId ? String(args.layoutId) : undefined
            );
            const theme = deck.theme ?? SLIDE_THEME_PRESETS[0];
            const slideSize = deck.slideSize ?? SLIDE_SIZE_PRESETS['16:9'];
            const built = createElementsFromLayout(layout, theme, slideSize);
            const slideId =
              (typeof args.slideId === 'string' && args.slideId.trim()) ||
              `slide-${generateRandomId(6)}`;
            const title =
              typeof args.title === 'string' && args.title.trim()
                ? args.title.trim()
                : `幻灯片 ${(deck.slideOrder?.length ?? 0) + 1}`;
            for (const el of Object.values(built.elements)) {
              if (el.type === 'text' && el.placeholderRole === 'title' && args.title) {
                el.text = title;
                delete el.paragraphs;
                built.elements[el.id] = syncTextAndParagraphs(el);
              }
            }
            const newSlide: ISlidePage = {
              id: slideId,
              title,
              layoutId: layout.id,
              speakerNotes: typeof args.speakerNotes === 'string' ? args.speakerNotes : '',
              ...(args.transition && typeof args.transition === 'object'
                ? { transition: deepCloneSnapshot(args.transition as ISlideTransition) }
                : {}),
              animations: [],
              elementOrder: built.elementOrder,
              elements: built.elements,
            };
            deck.slides = deck.slides ?? {};
            deck.slideOrder = deck.slideOrder ?? [];
            deck.slides[slideId] = newSlide;
            if (
              typeof args.insertIndex === 'number' &&
              args.insertIndex >= 0 &&
              args.insertIndex <= deck.slideOrder.length
            ) {
              deck.slideOrder.splice(args.insertIndex, 0, slideId);
            } else {
              deck.slideOrder.push(slideId);
            }
            deck.activeSlideId = slideId;
            deck.rev = (deck.rev ?? 1) + 1;
            unit.snapshot = deck;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              slideId,
              slideCount: deck.slideOrder.length,
              slide: deepCloneSnapshot(newSlide),
            });
          }

          case 'slides_upsert_element': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'slides') {
              return errResult(`Slides unit "${unitId}" not found.`);
            }
            const rawEl = args.element as Record<string, unknown> | undefined;
            if (!rawEl || typeof rawEl !== 'object') {
              return errResult('slides_upsert_element requires an element object.');
            }
            const deck = deepCloneSnapshot(unit.snapshot as ISlideUnitData);
            const slideSelector =
              args.slideId !== undefined
                ? String(args.slideId)
                : typeof args.slideIndex === 'number'
                  ? args.slideIndex
                  : undefined;
            const res = upsertSlideElementOnPage(deck, slideSelector, rawEl);
            unit.snapshot = deck;
            syncUpdatedUnit(unit);
            return okResult({ unitId, ...res });
          }

          case 'slides_set_notes': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'slides') {
              return errResult(`Slides unit "${unitId}" not found.`);
            }
            const deck = deepCloneSnapshot(unit.snapshot as ISlideUnitData);
            const slideOrder = deck.slideOrder ?? Object.keys(deck.slides ?? {});
            const targetSlideId =
              args.slideId !== undefined
                ? String(args.slideId)
                : typeof args.slideIndex === 'number'
                  ? slideOrder[args.slideIndex]
                  : deck.activeSlideId || slideOrder[0];
            const slide = targetSlideId ? deck.slides?.[targetSlideId] : undefined;
            if (!slide || !targetSlideId) {
              return errResult('Target slide not found in Slides unit.');
            }
            slide.speakerNotes = String(args.speakerNotes ?? '');
            if (args.transition && typeof args.transition === 'object') {
              slide.transition = deepCloneSnapshot(args.transition as ISlideTransition);
            }
            deck.rev = (deck.rev ?? 1) + 1;
            unit.snapshot = deck;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              slideId: targetSlideId,
              speakerNotes: slide.speakerNotes,
              transition: slide.transition ? deepCloneSnapshot(slide.transition) : undefined,
            });
          }

          case 'slides_compile_dataset': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'slides') {
              return errResult(`Slides unit "${unitId}" not found.`);
            }
            const datasets = (args.datasets ?? {}) as Record<string, unknown>;
            const compiled = compileSlidesWithDataset(unit.snapshot as ISlideUnitData, datasets, {
              ...(typeof args.maxRowsPerSlide === 'number'
                ? { maxRowsPerSlide: args.maxRowsPerSlide }
                : {}),
            });
            if (args.inPlace !== false) {
              unit.snapshot = compiled;
              syncUpdatedUnit(unit);
            }
            return okResult({
              unitId,
              slideCount: compiled.slideOrder.length,
              slideOrder: [...compiled.slideOrder],
              inPlace: args.inPlace !== false,
            });
          }

          case 'boards_list_elements': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'boards') {
              return errResult(`Boards unit "${unitId}" not found.`);
            }
            const board = unit.snapshot as IBoardUnitData;
            const typeFilter = args.type ? String(args.type) : undefined;
            const order = board.elementOrder ?? Object.keys(board.elements ?? {});
            const elements = order
              .map((eid) => board.elements?.[eid])
              .filter((el): el is IBoardElement => Boolean(el) && (!typeFilter || el.type === typeFilter))
              .map((el) => deepCloneSnapshot(el));
            return okResult({
              unitId,
              name: board.name,
              elementCount: elements.length,
              elements,
              brainstorm: board.brainstorm ? deepCloneSnapshot(board.brainstorm) : undefined,
              votingLeaderboard: board.votingSession
                ? computeBoardVotingLeaderboard(board)
                : [],
            });
          }

          case 'boards_import_mermaid': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'boards') {
              return errResult(`Boards unit "${unitId}" not found.`);
            }
            const code = String(args.mermaid ?? '').trim();
            if (!code) {
              return errResult('boards_import_mermaid requires non-empty mermaid diagram text.');
            }
            const parsedElements = parseMermaidToBoardElements(code, {
              originX: typeof args.originX === 'number' ? args.originX : 100,
              originY: typeof args.originY === 'number' ? args.originY : 100,
            });
            const diagramKind = detectMermaidDiagramType(code);
            const board = deepCloneSnapshot(unit.snapshot as IBoardUnitData);
            if (args.replaceExisting === true) {
              board.elements = {};
              board.elementOrder = [];
            } else {
              board.elements = board.elements ?? {};
              board.elementOrder = board.elementOrder ?? [];
            }
            for (const el of parsedElements) {
              board.elements[el.id] = el;
              if (!board.elementOrder.includes(el.id)) {
                board.elementOrder.push(el.id);
              }
            }
            board.rev = (board.rev ?? 1) + 1;
            unit.snapshot = board;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              diagramKind,
              importedCount: parsedElements.length,
              elementIds: parsedElements.map((e) => e.id),
            });
          }

          case 'boards_export_mermaid': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'boards') {
              return errResult(`Boards unit "${unitId}" not found.`);
            }
            const board = unit.snapshot as IBoardUnitData;
            const mermaid = exportBoardToMermaid(board, {
              ...(args.direction ? { direction: String(args.direction) as FlowchartDirection } : {}),
              ...(Array.isArray(args.elementIds)
                ? { elementIds: args.elementIds.map(String) }
                : {}),
            });
            return okResult({ unitId, mermaid });
          }

          case 'boards_upsert_elements': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'boards') {
              return errResult(`Boards unit "${unitId}" not found.`);
            }
            if (!Array.isArray(args.elements) || args.elements.length === 0) {
              return errResult('boards_upsert_elements requires a non-empty elements array.');
            }
            const board = deepCloneSnapshot(unit.snapshot as IBoardUnitData);
            const { elementIds } = upsertBoardElementsInPlace(
              board,
              args.elements as Array<Record<string, unknown>>
            );
            unit.snapshot = board;
            syncUpdatedUnit(unit);
            return okResult({
              unitId,
              updatedCount: elementIds.length,
              elementIds,
            });
          }

          case 'boards_layout_mindmap': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'boards') {
              return errResult(`Boards unit "${unitId}" not found.`);
            }
            const board = deepCloneSnapshot(unit.snapshot as IBoardUnitData);
            const targetRootId = args.rootId ? String(args.rootId) : undefined;
            if (args.direction) {
              const dir = String(args.direction) as BoardMindmapDirection;
              for (const el of Object.values(board.elements ?? {})) {
                if (
                  el?.type === 'mindmap' &&
                  !el.parentId &&
                  (!targetRootId || el.id === targetRootId)
                ) {
                  el.direction = dir;
                }
              }
            }
            board.elements = layoutBoardMindmap(board.elements ?? {}, targetRootId);
            board.rev = (board.rev ?? 1) + 1;
            unit.snapshot = board;
            syncUpdatedUnit(unit);
            const mindmapCount = Object.values(board.elements).filter(
              (el) => el?.type === 'mindmap'
            ).length;
            return okResult({
              unitId,
              mindmapNodeCount: mindmapCount,
            });
          }

          case 'univer_find_api': {
            const results = searchUniverApiCatalog({
              query: args.query ? String(args.query) : undefined,
              package: args.package as UniverApiPackageName | undefined,
              limit: typeof args.limit === 'number' ? args.limit : undefined,
            });
            return okResult({
              query: args.query ?? '',
              package: args.package ?? null,
              count: results.length,
              apis: results,
            });
          }

          case 'univer_show_api': {
            const symbols = Array.isArray(args.symbols) ? args.symbols.map(String) : [];
            if (symbols.length === 0) {
              return errResult('univer_show_api requires a non-empty symbols array.');
            }
            return okResult(showUniverApiSymbols(symbols));
          }

          case 'univer_inspect_content': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit) {
              return errResult(`Unit "${unitId}" not found.`);
            }
            const selector = args.selector as IContentInspectionSelector | string | undefined;
            return okResult(inspectContent(unit, selector));
          }

          case 'univer_execute_facade_code': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit) {
              return errResult(`Unit "${unitId}" not found.`);
            }
            const code = String(args.code ?? '').trim();
            if (!code) {
              return errResult('univer_execute_facade_code requires non-empty code.');
            }
            const execRes = executeFacadeProgramSync(unit.unitId, unit.unitType, code, unit.snapshot);
            if (execRes.mutated && args.dryRun !== true) {
              unit.snapshot = deepCloneSnapshot(execRes.snapshot);
              syncUpdatedUnit(unit);
            }
            return okResult({
              unitId: unit.unitId,
              unitType: unit.unitType,
              mutated: execRes.mutated,
              dryRun: args.dryRun === true,
              result: execRes.result,
              logs: execRes.logs,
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
            if (Array.isArray(args.pdfElementWrites) && unit.unitType === 'pdf') {
              applyPdfElementWritesToUnit(
                nextDraft as IPdfUnitData,
                args.pdfElementWrites as IPdfWorktreeElementWrite[]
              );
            }
            if (
              args.pdfFormValues &&
              typeof args.pdfFormValues === 'object' &&
              unit.unitType === 'pdf'
            ) {
              nextDraft = applyPdfFormValuesToUnitInPlace(
                nextDraft as IPdfUnitData,
                args.pdfFormValues as Record<string, string | boolean>
              );
            }
            if (Array.isArray(args.baseRecordWrites) && unit.unitType === 'bases') {
              const baseDraft = nextDraft as IBaseUnitData;
              for (const w of args.baseRecordWrites as IBaseWorktreeRecordWrite[]) {
                if (!w || typeof w !== 'object' || !w.cells) continue;
                const tbl = resolveTargetBaseTable(baseDraft, w.tableId);
                if (tbl) {
                  upsertBaseRecordInTable(baseDraft, tbl, w.recordId, w.cells, true);
                }
              }
            }
            if (Array.isArray(args.slideElementWrites) && unit.unitType === 'slides') {
              const slideDraft = nextDraft as ISlideUnitData;
              for (const w of args.slideElementWrites as ISlideWorktreeElementWrite[]) {
                if (!w || typeof w !== 'object' || !w.patch) continue;
                const selector = w.slideId ?? w.slideIndex;
                const patch = w.elementId ? { ...w.patch, id: w.elementId } : w.patch;
                upsertSlideElementOnPage(slideDraft, selector, patch);
              }
            }
            if (Array.isArray(args.boardElementWrites) && unit.unitType === 'boards') {
              upsertBoardElementsInPlace(
                nextDraft as IBoardUnitData,
                args.boardElementWrites as Array<Record<string, unknown>>
              );
            }

            if (
              args.snapshot ||
              args.cellWrites ||
              args.sdtValues ||
              args.pdfElementWrites ||
              args.pdfFormValues ||
              args.baseRecordWrites ||
              args.slideElementWrites ||
              args.boardElementWrites
            ) {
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

          case 'univer_capture_unit_screenshot': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit) {
              return errResult(`Unit "${unitId}" not found.`);
            }
            const screenshot = renderUnitScreenshotSvg(unit.unitType, unit.snapshot, {
              ...(typeof args.sheetId === 'string' ? { sheetId: args.sheetId } : {}),
              ...(typeof args.rangeA1 === 'string' ? { rangeA1: args.rangeA1 } : {}),
              ...(Array.isArray(args.pageNumbers)
                ? { pageNumbers: args.pageNumbers.map(Number).filter(Number.isFinite) }
                : {}),
              ...(typeof args.slideId === 'string' ? { slideId: args.slideId } : {}),
              ...(typeof args.slideIndex === 'number' ? { slideIndex: args.slideIndex } : {}),
              ...(typeof args.contactSheetColumns === 'number'
                ? { contactSheetColumns: args.contactSheetColumns }
                : {}),
              ...(typeof args.includeHiddenSlides === 'boolean'
                ? { includeHiddenSlides: args.includeHiddenSlides }
                : {}),
              ...(typeof args.tableId === 'string' ? { tableId: args.tableId } : {}),
              ...(typeof args.viewId === 'string' ? { viewId: args.viewId } : {}),
              ...(typeof args.mode === 'string'
                ? { mode: args.mode as 'auto' | 'grid' | 'pivot' | 'dashboard' }
                : {}),
              ...(typeof args.frameId === 'string' ? { frameId: args.frameId } : {}),
              ...(Array.isArray(args.elementIds)
                ? { elementIds: args.elementIds.map(String) }
                : {}),
              ...(args.focusBounds && typeof args.focusBounds === 'object'
                ? { focusBounds: args.focusBounds as IScreenshotBounds }
                : {}),
            });
            return okResult({
              unitId,
              ...screenshot,
            });
          }

          case 'univer_lint_slide_glyph_layout': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'slides') {
              return errResult(`Slides unit "${unitId}" not found.`);
            }
            const report = inspectSlideGlyphInkLint(unit.snapshot as ISlideUnitData, {
              ...(typeof args.slideId === 'string' ? { slideId: args.slideId } : {}),
              ...(typeof args.tolerancePt === 'number' ? { tolerancePt: args.tolerancePt } : {}),
            });
            return okResult({
              unitId,
              ...report,
            });
          }

          case 'univer_lint_board_connector_routes': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'boards') {
              return errResult(`Boards unit "${unitId}" not found.`);
            }
            const report = inspectBoardConnectorRouteLint(unit.snapshot as IBoardUnitData, {
              ...(typeof args.focusPadding === 'number' ? { focusPadding: args.focusPadding } : {}),
            });
            return okResult({
              unitId,
              ...report,
            });
          }

          case 'univer_convert_pdf': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'pdf') {
              return errResult(`PDF unit "${unitId}" not found.`);
            }
            const format = String(args.format ?? '').toLowerCase();
            const pdfSnap = unit.snapshot as IPdfUnitData;

            const toBase64 = (bytes: Uint8Array): string => {
              let bin = '';
              for (let i = 0; i < bytes.length; i += 0x8000) {
                bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
              }
              return btoa(bin);
            };

            if (format === 'csv') {
              const csv = convertPdfUnitToCsv(pdfSnap);
              return okResult({
                unitId,
                format: 'csv',
                mimeType: 'text/csv',
                csv,
                length: csv.length,
              });
            }
            if (format === 'docx') {
              const bytes = convertPdfUnitToDocxBytes(pdfSnap);
              return okResult({
                unitId,
                format: 'docx',
                mimeType:
                  'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                byteLength: bytes.byteLength,
                base64: toBase64(bytes),
              });
            }
            if (format === 'xlsx') {
              const bytes = convertPdfUnitToXlsxBytes(pdfSnap);
              return okResult({
                unitId,
                format: 'xlsx',
                mimeType:
                  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                byteLength: bytes.byteLength,
                base64: toBase64(bytes),
              });
            }
            if (format === 'pptx') {
              const bytes = convertPdfUnitToPptxBytes(pdfSnap);
              return okResult({
                unitId,
                format: 'pptx',
                mimeType:
                  'application/vnd.openxmlformats-officedocument.presentationml.presentation',
                byteLength: bytes.byteLength,
                base64: toBase64(bytes),
              });
            }
            return errResult(
              `Unsupported univer_convert_pdf format "${format}"; expected "docx", "xlsx", "pptx", or "csv".`
            );
          }

          case 'univer_query_base_pivot': {
            const unitId = String(args.unitId ?? '');
            const unit = units.get(unitId);
            if (!unit || unit.unitType !== 'bases') {
              return errResult(`Bases unit "${unitId}" not found.`);
            }
            const base = unit.snapshot as IBaseUnitData;
            const table = resolveTargetBaseTable(
              base,
              typeof args.tableId === 'string' ? args.tableId : undefined
            );
            if (!table) {
              return errResult(`Target table not found in Bases unit "${unitId}".`);
            }
            const pivotRes = computeBasePivotView(
              base,
              table.id,
              typeof args.viewId === 'string' ? args.viewId : undefined,
              args.pivotConfig && typeof args.pivotConfig === 'object'
                ? { pivotConfig: args.pivotConfig as Partial<IBasePivotViewConfig> }
                : undefined
            );
            return okResult({
              unitId,
              tableId: pivotRes.tableId,
              viewId: pivotRes.viewId,
              rowHeaders: deepCloneSnapshot(pivotRes.rowHeaders),
              columnHeaders: deepCloneSnapshot(pivotRes.columnHeaders),
              matrix: deepCloneSnapshot(pivotRes.matrix),
              rowTotals: deepCloneSnapshot(pivotRes.rowTotals),
              columnTotals: deepCloneSnapshot(pivotRes.columnTotals),
              grandTotal: deepCloneSnapshot(pivotRes.grandTotal),
              totalRecordCount: pivotRes.totalRecordCount,
              chartSvg: pivotRes.chartSvg,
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
