import {
  CommandType,
  createIdentifier,
  Disposable,
  generateRandomId,
  type IAccessor,
  type ICellData,
  type ICommand,
  type ICommandInfo,
  ICommandService,
  type IMutation,
  type IMutationInfo,
  Inject,
  Injector,
  type IRange,
  IResourceManagerService,
  type IStyleData,
  IUndoRedoService,
  IUniverInstanceService,
  type IWorkbookData,
  type Nullable,
  Optional,
  sequenceExecute,
  Tools,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  SetRangeValuesCommand,
  SetRangeValuesMutation,
  SheetsSelectionsService,
} from '@univerjs/sheets';
import { BehaviorSubject, type Observable } from 'rxjs';
import { ISheetTemplateService } from '../services/sheet-template.service';
import {
  type ISheetMacroStep,
  type ISheetRecordedMacro,
  YUDAO_SHEETS_MACROS,
} from '../types/sheet-report';
import { cellCoordsToA1 } from './sheet-dataset-engine';

export { type ISheetMacroStep, type ISheetRecordedMacro, YUDAO_SHEETS_MACROS };

export interface ISheetMacroRecordingState {
  recording: boolean;
  unitId?: string;
  name?: string;
  description?: string;
  stepCount: number;
  steps: ISheetMacroStep[];
}

export interface ISheetMacroService {
  readonly recordingState$: Observable<ISheetMacroRecordingState>;
  readonly macrosChange$: Observable<string>;
  isRecording(unitId?: string): boolean;
  getRecordingState(): ISheetMacroRecordingState;
  startRecording(options?: { unitId?: string; name?: string; description?: string }): boolean;
  stopRecording(options?: {
    unitId?: string;
    name?: string;
    description?: string;
    discard?: boolean;
  }): ISheetRecordedMacro | null;
  getMacros(unitId?: string): ISheetRecordedMacro[];
  setMacros(unitId: string, macros: ISheetRecordedMacro[]): void;
  deleteMacro(unitId: string, macroId: string): boolean;
  replayMacro(options: {
    unitId?: string;
    macroId: string;
    sheetId?: string;
    subUnitId?: string;
    preserveRecordedSheet?: boolean;
  }): boolean;
}

export const ISheetMacroService = createIdentifier<ISheetMacroService>(
  'yudao.univer-sheets.macro.service'
);

const MACRO_INTERNAL_COMMAND_IDS = new Set<string>([
  'yudao-sheets.command.start-macro-record',
  'yudao-sheets.command.stop-macro-record',
  'yudao-sheets.command.replay-macro',
  'yudao-sheets.command.delete-macro',
  'yudao-sheets.mutation.sync-macros',
  'univer.command.undo',
  'univer.command.redo',
  'nil',
]);

const IGNORED_COMMAND_ID_PATTERNS: RegExp[] = [
  /\.operation\./i,
  /set-selections/i,
  /set-scroll/i,
  /set-zoom/i,
  /cell-edit-visible/i,
  /set-activate-cell/i,
  /hover/i,
  /context-menu/i,
  /open-modal/i,
  /toggle-sidebar/i,
  /toggle-inspector/i,
  /^doc\./i,
  /^formula-ui\./i,
];

export function isRecordableSheetCommand(commandInfo: ICommandInfo): boolean {
  const id = String(commandInfo?.id ?? '').trim();
  if (!id || MACRO_INTERNAL_COMMAND_IDS.has(id)) return false;
  if (commandInfo.type === CommandType.OPERATION) return false;
  for (const re of IGNORED_COMMAND_ID_PATTERNS) {
    if (re.test(id)) return false;
  }
  return true;
}

function formatRangeToA1(range?: Partial<IRange> | null): string | null {
  if (
    !range ||
    typeof range.startRow !== 'number' ||
    typeof range.startColumn !== 'number' ||
    typeof range.endRow !== 'number' ||
    typeof range.endColumn !== 'number'
  ) {
    return null;
  }
  const s = cellCoordsToA1(range.startRow, range.startColumn);
  const e = cellCoordsToA1(range.endRow, range.endColumn);
  return s === e ? s : `${s}:${e}`;
}

function sanitizeRecordedParams(rawParams: unknown): Record<string, unknown> {
  if (!rawParams || typeof rawParams !== 'object') return {};
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(rawParams as Record<string, unknown>)) {
    if (typeof v === 'function' || k === 'trigger') continue;
    try {
      out[k] = Tools.deepClone(v);
    } catch {
      // Skip non-serializable fields
    }
  }
  return out;
}

export function describeMacroStep(commandId: string, params: Record<string, unknown>): string {
  if (
    commandId === SetRangeValuesCommand.id ||
    commandId === SetRangeValuesMutation.id
  ) {
    const rStr = formatRangeToA1(params.range as Partial<IRange> | undefined) ?? '选区';
    const val = params.value as Record<string, any> | undefined;
    if (val && typeof val === 'object') {
      if (typeof val.f === 'string' && val.f) {
        return `写入公式 ${rStr} = ${val.f}`;
      }
      if ('v' in val && val.v !== undefined) {
        return `设置单元格值 ${rStr} = ${JSON.stringify(val.v)}`;
      }
      if (val.s && typeof val.s === 'object') {
        return `设置单元格样式 ${rStr}`;
      }
    }
    return `更新单元格区域 ${rStr}`;
  }
  if (commandId.includes('deduplicate')) return '数据去重清洗';
  if (commandId.includes('trim-range-whitespace')) return '清除单元格首尾空格';
  if (commandId.includes('split-text-to-columns')) return '文本智能分列';
  if (commandId.includes('sort-range-by-color')) return '按颜色排序';
  if (commandId.includes('filter-rows-by-color')) return '按颜色筛选';
  if (commandId.includes('outline')) return '行列分级大纲分组操作';
  if (commandId.includes('chart')) return '更新或插入图表';
  if (commandId.includes('pivot')) return '生成或刷新数据透视表';
  if (commandId.includes('scenario')) return '切换或保存模拟分析方案';
  return `执行操作 ${commandId}`;
}

function buildStyleFacadeCalls(rangeExpr: string, style: Partial<IStyleData>): string[] {
  const lines: string[] = [];
  if (style.bl !== undefined) {
    lines.push(
      `  ${rangeExpr}.setFontWeight(${style.bl === 1 ? "'bold'" : "'normal'"});`
    );
  }
  if (style.it !== undefined) {
    lines.push(
      `  ${rangeExpr}.setFontStyle(${style.it === 1 ? "'italic'" : "'normal'"});`
    );
  }
  if (style.bg?.rgb) {
    lines.push(`  ${rangeExpr}.setBackgroundColor(${JSON.stringify(style.bg.rgb)});`);
  }
  if (style.cl?.rgb) {
    lines.push(`  ${rangeExpr}.setFontColor(${JSON.stringify(style.cl.rgb)});`);
  }
  if (typeof style.fs === 'number') {
    lines.push(`  ${rangeExpr}.setFontSize(${style.fs});`);
  }
  if (style.ht === 1 || style.ht === 2 || style.ht === 3) {
    const align = style.ht === 2 ? 'center' : style.ht === 3 ? 'right' : 'left';
    lines.push(`  ${rangeExpr}.setHorizontalAlignment('${align}');`);
  }
  return lines;
}

function compileSetRangeStepToLines(params: Record<string, unknown>): string[] | null {
  const rng = params.range as IRange | undefined;
  const val = params.value as Record<string, any> | undefined;

  // Case 1: Single range + value object (`SetRangeValuesCommand` pattern)
  if (rng && typeof rng.startRow === 'number' && val && typeof val === 'object') {
    const a1 = formatRangeToA1(rng);
    if (!a1) return null;
    const rangeExpr = `sheet.getRange(${JSON.stringify(a1)})`;
    const lines: string[] = [];

    const isCellLeaf =
      'v' in val || 'f' in val || 's' in val || 't' in val || 'p' in val || 'custom' in val;

    if (isCellLeaf) {
      if (typeof val.f === 'string' && val.f.trim() !== '') {
        lines.push(`  ${rangeExpr}.setFormula(${JSON.stringify(val.f)});`);
      } else if ('v' in val && val.v !== undefined) {
        if (rng.startRow === rng.endRow && rng.startColumn === rng.endColumn) {
          lines.push(`  ${rangeExpr}.setValue(${JSON.stringify(val.v)});`);
        } else {
          const rows: unknown[][] = [];
          for (let r = rng.startRow; r <= rng.endRow; r++) {
            const rowArr: unknown[] = [];
            for (let c = rng.startColumn; c <= rng.endColumn; c++) {
              rowArr.push(val.v);
            }
            rows.push(rowArr);
          }
          lines.push(`  ${rangeExpr}.setValues(${JSON.stringify(rows)});`);
        }
      }
      if (val.s && typeof val.s === 'object') {
        lines.push(...buildStyleFacadeCalls(rangeExpr, val.s as Partial<IStyleData>));
      }
      if (lines.length > 0) return lines;
    } else {
      // Object matrix `{ [row]: { [col]: ICellData } }` inside `range`
      const matrixValues: unknown[][] = [];
      let hasFormula = false;
      for (let r = rng.startRow; r <= rng.endRow; r++) {
        const rowArr: unknown[] = [];
        for (let c = rng.startColumn; c <= rng.endColumn; c++) {
          const cObj = val[r]?.[c] as ICellData | undefined;
          if (cObj?.f) hasFormula = true;
          rowArr.push(cObj?.f ?? cObj?.v ?? null);
        }
        matrixValues.push(rowArr);
      }
      if (!hasFormula) {
        lines.push(`  ${rangeExpr}.setValues(${JSON.stringify(matrixValues)});`);
        return lines;
      }
    }
  }

  // Case 2: `cellValue` object matrix (`SetRangeValuesMutation` pattern)
  const cellMatrix = (params.cellValue ?? (!rng ? params.value : undefined)) as
    | Record<string, Record<string, Nullable<ICellData>>>
    | undefined;
  if (cellMatrix && typeof cellMatrix === 'object') {
    const rowIndices = Object.keys(cellMatrix)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
      .sort((a, b) => a - b);
    if (rowIndices.length > 0) {
      let minR = rowIndices[0];
      let maxR = rowIndices[rowIndices.length - 1];
      let minC = Number.POSITIVE_INFINITY;
      let maxC = -1;
      let hasFormula = false;
      const singleCells: Array<{ r: number; c: number; cell: ICellData }> = [];

      for (const r of rowIndices) {
        const cObjMap = cellMatrix[r] ?? {};
        for (const [ck, cell] of Object.entries(cObjMap)) {
          const c = Number(ck);
          if (Number.isNaN(c) || !cell) continue;
          if (c < minC) minC = c;
          if (c > maxC) maxC = c;
          if (cell.f) hasFormula = true;
          singleCells.push({ r, c, cell });
        }
      }

      if (singleCells.length === 1) {
        const { r, c, cell } = singleCells[0];
        const a1 = cellCoordsToA1(r, c);
        const rangeExpr = `sheet.getRange(${JSON.stringify(a1)})`;
        const out: string[] = [];
        if (cell.f) {
          out.push(`  ${rangeExpr}.setFormula(${JSON.stringify(cell.f)});`);
        } else if (cell.v !== undefined) {
          out.push(`  ${rangeExpr}.setValue(${JSON.stringify(cell.v)});`);
        }
        if (cell.s && typeof cell.s === 'object') {
          out.push(...buildStyleFacadeCalls(rangeExpr, cell.s));
        }
        if (out.length > 0) return out;
      } else if (minC <= maxC && !hasFormula) {
        const a1 = `${cellCoordsToA1(minR, minC)}:${cellCoordsToA1(maxR, maxC)}`;
        const values2D: unknown[][] = [];
        for (let r = minR; r <= maxR; r++) {
          const rowArr: unknown[] = [];
          for (let c = minC; c <= maxC; c++) {
            rowArr.push(cellMatrix[r]?.[c]?.v ?? null);
          }
          values2D.push(rowArr);
        }
        return [`  sheet.getRange(${JSON.stringify(a1)}).setValues(${JSON.stringify(values2D)});`];
      }
    }
  }

  return null;
}

/**
 * Compiles a recorded macro (`ISheetRecordedMacro` or `ISheetMacroStep[]`) into clean,
 * human-readable JavaScript/TypeScript Univer Facade automation code.
 */
export function compileMacroToFacadeScript(
  macroInput: Pick<ISheetRecordedMacro, 'name' | 'description' | 'steps'> | ISheetMacroStep[]
): string {
  const isArray = Array.isArray(macroInput);
  const macroName = isArray ? '自动化操作宏' : macroInput.name || '自动化操作宏';
  const macroDesc = isArray ? undefined : macroInput.description;
  const steps = isArray ? macroInput : (macroInput.steps ?? []);

  const headerLines: string[] = [`// Macro: ${macroName}`];
  if (macroDesc) {
    headerLines.push(`// Description: ${macroDesc}`);
  }
  headerLines.push(`// Steps: ${steps.length}`);
  headerLines.push('export async function runMacro(univerAPI) {');
  headerLines.push('  const workbook = univerAPI.getActiveWorkbook();');
  headerLines.push('  const sheet = workbook.getActiveSheet();');

  const bodyLines: string[] = [];

  steps.forEach((step, idx) => {
    const p = step.params ?? {};
    const stepComment = step.description || describeMacroStep(step.commandId, p);
    bodyLines.push(`  // Step ${idx + 1}: ${stepComment}`);

    if (
      step.commandId === SetRangeValuesCommand.id ||
      step.commandId === SetRangeValuesMutation.id
    ) {
      const rangeLines = compileSetRangeStepToLines(p);
      if (rangeLines && rangeLines.length > 0) {
        bodyLines.push(...rangeLines);
        return;
      }
    }

    const rangeArg =
      typeof p.rangeA1 === 'string'
        ? p.rangeA1
        : typeof p.range === 'string'
          ? p.range
          : undefined;
    if (step.commandId === 'yudao-sheets.command.trim-range-whitespace' && rangeArg) {
      bodyLines.push(`  workbook.trimRangeWhitespace(${JSON.stringify(rangeArg)});`);
      return;
    }
    if (step.commandId === 'yudao-sheets.command.deduplicate-rows' && rangeArg) {
      bodyLines.push(`  workbook.deduplicateRows(${JSON.stringify(rangeArg)});`);
      return;
    }
    if (step.commandId === 'yudao-sheets.command.split-text-to-columns' && rangeArg) {
      bodyLines.push(
        `  workbook.splitTextToColumns(${JSON.stringify(rangeArg)}, ${JSON.stringify(p.delimiter ?? ',')});`
      );
      return;
    }
    if (step.commandId === 'yudao-sheets.command.group-outline') {
      bodyLines.push(
        `  workbook.groupOutline(${JSON.stringify(p.dimension ?? 'row')}, ${Number(p.startIndex ?? 0)}, ${Number(p.endIndex ?? 0)});`
      );
      return;
    }

    const portableParams = { ...p };
    delete portableParams.unitId;
    delete portableParams.subUnitId;
    delete portableParams.sheetId;
    bodyLines.push(
      `  await univerAPI.executeCommand(${JSON.stringify(step.commandId)}, ${JSON.stringify(portableParams)});`
    );
  });

  return [...headerLines, ...bodyLines, '}'].join('\n');
}

// ============================================================================
// Workbook Snapshot Helpers for `YUDAO_SHEETS_MACROS`
// ============================================================================

export function getWorkbookMacros(
  workbookOrSnapshot: IWorkbookData | Partial<IWorkbookData> | Workbook
): ISheetRecordedMacro[] {
  const snap =
    workbookOrSnapshot && typeof (workbookOrSnapshot as Workbook).save === 'function'
      ? (workbookOrSnapshot as Workbook).save()
      : (workbookOrSnapshot as Partial<IWorkbookData>);

  const resEntry = snap?.resources?.find((r) => r.name === YUDAO_SHEETS_MACROS);
  if (resEntry?.data) {
    try {
      const parsed = JSON.parse(resEntry.data);
      if (Array.isArray(parsed)) {
        return Tools.deepClone(parsed as ISheetRecordedMacro[]);
      }
    } catch {
      // Ignore malformed JSON
    }
  }
  const metaMacros = (snap as Record<string, any> | undefined)?.__templateMetadata?.macros;
  if (Array.isArray(metaMacros)) {
    return Tools.deepClone(metaMacros as ISheetRecordedMacro[]);
  }
  return [];
}

export function setWorkbookMacros(
  workbookOrSnapshot: IWorkbookData | Partial<IWorkbookData> | Workbook,
  macros: ISheetRecordedMacro[]
): ISheetRecordedMacro[] {
  const cloned = Tools.deepClone(macros);
  const serialized = JSON.stringify(cloned);

  const applyToSnap = (snap: Partial<IWorkbookData>) => {
    const others = (snap.resources ?? []).filter((r) => r.name !== YUDAO_SHEETS_MACROS);
    snap.resources = [
      ...others,
      {
        name: YUDAO_SHEETS_MACROS,
        data: serialized,
      },
    ];
  };

  if (workbookOrSnapshot && typeof (workbookOrSnapshot as Workbook).save === 'function') {
    const internalSnap = (workbookOrSnapshot as unknown as { _snapshot?: IWorkbookData })._snapshot;
    if (internalSnap) applyToSnap(internalSnap);
  } else if (workbookOrSnapshot && typeof workbookOrSnapshot === 'object') {
    applyToSnap(workbookOrSnapshot as Partial<IWorkbookData>);
  }
  return cloned;
}

// ============================================================================
// `SheetMacroService` + Reversible Macro Commands
// ============================================================================

export class SheetMacroService extends Disposable implements ISheetMacroService {
  private readonly _recordingState$ = new BehaviorSubject<ISheetMacroRecordingState>({
    recording: false,
    stepCount: 0,
    steps: [],
  });
  private readonly _macrosChange$ = new BehaviorSubject<string>('');
  private readonly _macrosByUnit = new Map<string, ISheetRecordedMacro[]>();

  private _isRecording = false;
  private _isReplaying = false;
  private _recordingUnitId?: string;
  private _recordingName?: string;
  private _recordingDesc?: string;
  private _recordedSteps: ISheetMacroStep[] = [];

  readonly recordingState$ = this._recordingState$.asObservable();
  readonly macrosChange$ = this._macrosChange$.asObservable();

  constructor(
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService,
    @IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService,
    @Optional(ISheetTemplateService) private readonly _templateService?: ISheetTemplateService,
    @Optional(IResourceManagerService) private readonly _resourceManagerService?: IResourceManagerService
  ) {
    super();

    this.disposeWithMe({
      dispose: () => {
        this._recordingState$.complete();
        this._macrosChange$.complete();
      },
    });

    if (this._resourceManagerService) {
      try {
        this.disposeWithMe(
          this._resourceManagerService.registerPluginResource({
            pluginName: YUDAO_SHEETS_MACROS as any,
            businesses: [UniverInstanceType.UNIVER_SHEET],
            toJson: (unitId: string) => JSON.stringify(this.getMacros(unitId)),
            parseJson: (json: string) => {
              try {
                const parsed = JSON.parse(json);
                return Array.isArray(parsed) ? parsed : [];
              } catch {
                return [];
              }
            },
            onLoad: (unitId: string, model: ISheetRecordedMacro[]) => {
              if (Array.isArray(model)) {
                this._macrosByUnit.set(unitId, Tools.deepClone(model));
                this._macrosChange$.next(`${unitId}:${Date.now()}`);
              }
            },
            onUnLoad: (unitId: string) => {
              this._macrosByUnit.delete(unitId);
            },
          })
        );
      } catch {
        // Ignore duplicate hook registration in isolated test rigs
      }
    }

    this.disposeWithMe(
      this._commandService.onCommandExecuted((commandInfo) => {
        this._handleCommandExecuted(commandInfo);
      })
    );
  }

  private _resolveWorkbook(unitId?: string): Workbook | null {
    if (unitId) {
      return (
        this._univerInstanceService.getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ??
        null
      );
    }
    return (
      this._univerInstanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET) ??
      null
    );
  }

  private _handleCommandExecuted(commandInfo: ICommandInfo): void {
    if (!this._isRecording || this._isReplaying) return;
    if (!isRecordableSheetCommand(commandInfo)) return;

    const rawParams = (commandInfo.params ?? {}) as Record<string, any>;

    // Skip inner mutations/sub-commands dispatched inside a parent COMMAND so replay never double-executes
    if (typeof rawParams.trigger === 'string' && rawParams.trigger !== commandInfo.id) {
      const triggerId = rawParams.trigger;
      if (!MACRO_INTERNAL_COMMAND_IDS.has(triggerId) && !/\.operation\./i.test(triggerId)) {
        return;
      }
    }
    const execStack = (this._commandService as unknown as { _commandExecutionStack?: ICommandInfo[] })
      ._commandExecutionStack;
    if (Array.isArray(execStack) && execStack.length > 1) {
      const hasParentRecordableCommand = execStack
        .slice(0, -1)
        .some(
          (ancestor) =>
            ancestor.type === CommandType.COMMAND && isRecordableSheetCommand(ancestor)
        );
      if (hasParentRecordableCommand) {
        return;
      }
    }

    if (this._recordingUnitId && rawParams.unitId && rawParams.unitId !== this._recordingUnitId) {
      return;
    }

    const cleanParams = sanitizeRecordedParams(rawParams);

    // Enrich toolbar/selection-implicit SetRangeValuesCommand with concrete selection `range`
    if (commandInfo.id === SetRangeValuesCommand.id && !cleanParams.range) {
      try {
        const selSvc = this._injector.get(SheetsSelectionsService);
        const lastSel = selSvc.getCurrentLastSelection();
        if (lastSel?.range) {
          cleanParams.range = Tools.deepClone(lastSel.range);
        }
      } catch {
        // Headless fallback
      }
    }

    const step: ISheetMacroStep = {
      commandId: commandInfo.id,
      params: cleanParams,
      timestamp: Date.now(),
      description: describeMacroStep(commandInfo.id, cleanParams),
    };

    this._recordedSteps.push(step);
    this._emitRecordingState();
  }

  private _emitRecordingState(): void {
    this._recordingState$.next({
      recording: this._isRecording,
      unitId: this._recordingUnitId,
      name: this._recordingName,
      description: this._recordingDesc,
      stepCount: this._recordedSteps.length,
      steps: Tools.deepClone(this._recordedSteps),
    });
  }

  isRecording(unitId?: string): boolean {
    if (!this._isRecording) return false;
    if (unitId && this._recordingUnitId && unitId !== this._recordingUnitId) return false;
    return true;
  }

  getRecordingState(): ISheetMacroRecordingState {
    return this._recordingState$.getValue();
  }

  startRecording(options?: { unitId?: string; name?: string; description?: string }): boolean {
    const wb = this._resolveWorkbook(options?.unitId);
    const targetUnitId = options?.unitId ?? wb?.getUnitId();
    this._isRecording = true;
    this._recordingUnitId = targetUnitId;
    this._recordingName = options?.name?.trim() || undefined;
    this._recordingDesc = options?.description?.trim() || undefined;
    this._recordedSteps = [];
    this._emitRecordingState();
    return true;
  }

  stopRecording(options?: {
    unitId?: string;
    name?: string;
    description?: string;
    discard?: boolean;
  }): ISheetRecordedMacro | null {
    if (!this._isRecording) return null;

    const unitId =
      options?.unitId ??
      this._recordingUnitId ??
      this._resolveWorkbook()?.getUnitId() ??
      'workbook';
    const steps = Tools.deepClone(this._recordedSteps);
    const existingList = this.getMacros(unitId);
    const finalName =
      options?.name?.trim() ||
      this._recordingName ||
      `操作宏 ${existingList.length + 1}`;
    const finalDesc = options?.description?.trim() ?? this._recordingDesc;

    this._isRecording = false;
    this._recordingUnitId = undefined;
    this._recordingName = undefined;
    this._recordingDesc = undefined;
    this._recordedSteps = [];
    this._emitRecordingState();

    if (options?.discard) {
      return null;
    }

    const generatedScript = compileMacroToFacadeScript({
      name: finalName,
      description: finalDesc,
      steps,
    });

    const recorded: ISheetRecordedMacro = {
      id: `macro-${generateRandomId(6)}`,
      name: finalName,
      ...(finalDesc ? { description: finalDesc } : {}),
      createdAt: new Date().toISOString(),
      steps,
      generatedScript,
    };

    this.setMacros(unitId, [...existingList, recorded]);
    return recorded;
  }

  getMacros(unitId?: string): ISheetRecordedMacro[] {
    const wb = this._resolveWorkbook(unitId);
    const effectiveUnitId = unitId ?? wb?.getUnitId();
    if (!effectiveUnitId) return [];

    const cached = this._macrosByUnit.get(effectiveUnitId);
    if (cached) {
      return Tools.deepClone(cached);
    }

    if (wb) {
      const fromSnap = getWorkbookMacros(wb);
      if (fromSnap.length > 0) {
        this._macrosByUnit.set(effectiveUnitId, Tools.deepClone(fromSnap));
        return fromSnap;
      }
    }

    if (this._templateService) {
      const metaMacros = this._templateService.getTemplateMetadata(effectiveUnitId).macros;
      if (Array.isArray(metaMacros) && metaMacros.length > 0) {
        this._macrosByUnit.set(effectiveUnitId, Tools.deepClone(metaMacros));
        return Tools.deepClone(metaMacros);
      }
    }

    return [];
  }

  setMacros(unitId: string, macros: ISheetRecordedMacro[]): void {
    const cloned = Tools.deepClone(macros);
    this._macrosByUnit.set(unitId, cloned);
    const wb = this._resolveWorkbook(unitId);
    if (wb) {
      setWorkbookMacros(wb, cloned);
    }
    if (this._templateService) {
      const prevMeta = this._templateService.getTemplateMetadata(unitId);
      this._templateService.setTemplateMetadata(unitId, {
        ...prevMeta,
        macros: Tools.deepClone(cloned),
      });
    }
    this._macrosChange$.next(`${unitId}:${Date.now()}`);
  }

  deleteMacro(unitId: string, macroId: string): boolean {
    const cur = this.getMacros(unitId);
    const next = cur.filter((m) => m.id !== macroId && m.name !== macroId);
    if (next.length === cur.length) return false;
    this.setMacros(unitId, next);
    return true;
  }

  replayMacro(options: {
    unitId?: string;
    macroId: string;
    sheetId?: string;
    subUnitId?: string;
    preserveRecordedSheet?: boolean;
  }): boolean {
    const wb = this._resolveWorkbook(options.unitId);
    if (!wb) return false;
    const unitId = wb.getUnitId();
    const macros = this.getMacros(unitId);
    const macro = macros.find(
      (m) => m.id === options.macroId || m.name === options.macroId
    );
    if (!macro) return false;

    const targetSheetId =
      options.sheetId ??
      options.subUnitId ??
      wb.getActiveSheet()?.getSheetId() ??
      wb.save().sheetOrder?.[0];

    this._isReplaying = true;
    try {
      for (const step of macro.steps) {
        if (!this._commandService.hasCommand(step.commandId)) {
          continue;
        }
        const replayParams: Record<string, unknown> = Tools.deepClone(step.params ?? {});
        replayParams.unitId = unitId;

        if (!options.preserveRecordedSheet && targetSheetId) {
          if ('subUnitId' in replayParams || step.commandId.startsWith('sheet.')) {
            replayParams.subUnitId = targetSheetId;
          }
          if ('sheetId' in replayParams) {
            replayParams.sheetId = targetSheetId;
          }
        }

        this._commandService.syncExecuteCommand(step.commandId, replayParams);
      }
      this._templateService?.notifyCanvasRefresh(unitId);
      return true;
    } finally {
      this._isReplaying = false;
    }
  }
}

export interface ISyncSheetMacrosMutationParams {
  unitId: string;
  macros: ISheetRecordedMacro[];
}

export const SyncSheetMacrosMutation: IMutation<ISyncSheetMacrosMutationParams> = {
  id: 'yudao-sheets.mutation.sync-macros',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params?.unitId) return false;
    accessor.get(ISheetMacroService).setMacros(params.unitId, params.macros ?? []);
    return true;
  },
};

export interface IStartSheetMacroRecordCommandParams {
  unitId?: string;
  name?: string;
  description?: string;
}

export const StartSheetMacroRecordCommand: ICommand<IStartSheetMacroRecordCommandParams> = {
  id: 'yudao-sheets.command.start-macro-record',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    return accessor.get(ISheetMacroService).startRecording(params);
  },
};

export interface IStopSheetMacroRecordCommandParams {
  unitId?: string;
  name?: string;
  description?: string;
  discard?: boolean;
  onSaved?: (macro: ISheetRecordedMacro) => void;
}

export const StopSheetMacroRecordCommand: ICommand<IStopSheetMacroRecordCommandParams> = {
  id: 'yudao-sheets.command.stop-macro-record',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const macroSvc = accessor.get(ISheetMacroService);
    const saved = macroSvc.stopRecording(params);
    if (!saved) return Boolean(params?.discard);
    params?.onSaved?.(saved);
    return true;
  },
};

export interface IReplaySheetMacroCommandParams {
  unitId?: string;
  macroId: string;
  sheetId?: string;
  subUnitId?: string;
  preserveRecordedSheet?: boolean;
}

export const ReplaySheetMacroCommand: ICommand<IReplaySheetMacroCommandParams> = {
  id: 'yudao-sheets.command.replay-macro',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.macroId) return false;
    return accessor.get(ISheetMacroService).replayMacro(params);
  },
};

export interface IDeleteSheetMacroCommandParams {
  unitId?: string;
  macroId: string;
}

export const DeleteSheetMacroCommand: ICommand<IDeleteSheetMacroCommandParams> = {
  id: 'yudao-sheets.command.delete-macro',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.macroId) return false;
    const instanceSvc = accessor.get(IUniverInstanceService);
    const wb = params.unitId
      ? instanceSvc.getUnit<Workbook>(params.unitId, UniverInstanceType.UNIVER_SHEET)
      : instanceSvc.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET);
    if (!wb) return false;

    const unitId = wb.getUnitId();
    const macroSvc = accessor.get(ISheetMacroService);
    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);

    const prevMacros = macroSvc.getMacros(unitId);
    const nextMacros = prevMacros.filter(
      (m) => m.id !== params.macroId && m.name !== params.macroId
    );
    if (nextMacros.length === prevMacros.length) return false;

    if (commandService.hasCommand(SyncSheetMacrosMutation.id)) {
      const redoMutations: IMutationInfo[] = [
        { id: SyncSheetMacrosMutation.id, params: { unitId, macros: nextMacros } },
      ];
      const undoMutations: IMutationInfo[] = [
        { id: SyncSheetMacrosMutation.id, params: { unitId, macros: prevMacros } },
      ];
      const ok = sequenceExecute(redoMutations, commandService).result;
      if (ok) {
        undoRedoService.pushUndoRedo({
          unitID: unitId,
          undoMutations,
          redoMutations,
        });
      }
      return ok;
    }

    return macroSvc.deleteMacro(unitId, params.macroId);
  },
};
