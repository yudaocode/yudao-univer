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
} from '@yudaocode/univer-docs';
import {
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
import { createEmbedRegistry, type IEmbedRegistry } from './embed-manager';
import {
  compareUnitSnapshots,
  deepCloneSnapshot,
  extractDocParagraphs,
  prepareUnitComparison,
  type UnitDiffChangeType,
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

export type UniverApiPackageName =
  | '@yudaocode/univer-sheets'
  | '@yudaocode/univer-docs'
  | '@yudaocode/univer-pdfs'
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
      'Compare two unit snapshots (or two registered units) with optional scope and cursor pagination.',
    inputSchema: {
      type: 'object',
      properties: {
        baseUnitId: { type: 'string' },
        targetUnitId: { type: 'string' },
        unitType: { type: 'string', enum: ['excel', 'word', 'pdf'] },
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
    name: 'univer_find_api',
    description:
      'Search the offline catalog of @yudaocode/univer-sheets, @yudaocode/univer-docs, @yudaocode/univer-pdfs, and @yudaocode/univer-runtime-bundle Facade & SDK APIs.',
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
      'Create an isolated draft worktree from a trunk unit (or commit onto an existing worktree) without modifying trunk.',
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
                summary: session.getSummary(args.scope ? String(args.scope) : undefined),
                ...page,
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

            if (
              args.snapshot ||
              args.cellWrites ||
              args.sdtValues ||
              args.pdfElementWrites ||
              args.pdfFormValues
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
