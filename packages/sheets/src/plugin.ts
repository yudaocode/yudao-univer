import {
  CanceledError,
  type Dependency,
  DependentOn,
  type ICellDataForSheetInterceptor,
  type ICommandInfo,
  ICommandService,
  Inject,
  Injector,
  type IRange,
  IResourceManagerService,
  IUniverInstanceService,
  LocaleService,
  LocaleType,
  type Nullable,
  Optional,
  Plugin,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  BaseFunction,
  type BaseValueObject,
  BooleanValueObject,
  IFunctionService,
  NumberValueObject,
  StringValueObject,
  UniverFormulaEnginePlugin,
} from '@univerjs/engine-formula';
import {
  INTERCEPTOR_POINT,
  SetRangeValuesCommand,
  SetRangeValuesMutation,
  SheetInterceptorService,
  SheetsSelectionsService,
} from '@univerjs/sheets';
import {
  AddOrUpdateSheetShapeCommand,
  AddOrUpdateSheetSlicerCommand,
  AddOrUpdateSheetTimelineCommand,
  ApplyImportedSheetDataCommand,
  ApplyImportedWorkbookDataCommand,
  ApplySheetConditionPropertiesCommand,
  ApplySheetFilterViewCommand,
  ApplySheetQueryParamsAndFillCommand,
  ApplySheetScenarioCommand,
  ApplySheetSlicerSelectionCommand,
  ApplySheetTimelineFilterCommand,
  BindSheetCellDatasetCommand,
  DeduplicateSheetRowsCommand,
  DeleteSheetFillRowCommand,
  DrillDownSheetPivotCellCommand,
  ExpandSheetOutlineToLevelCommand,
  FillSheetDatasetCommand,
  FilterSheetRowsByColorCommand,
  GenerateSheetPivotCommand,
  GoalSeekSheetCommand,
  GroupSheetOutlineCommand,
  InsertChartSheetCommand,
  InsertSheetFillRowCommand,
  RefreshSheetPivotCommand,
  RemoveSheetChartCommand,
  RemoveSheetFilterViewCommand,
  RemoveSheetShapeCommand,
  RemoveSheetSlicerCommand,
  RemoveSheetTimelineCommand,
  ReplaceWorkbookExtraConfigMutation,
  RestoreSheetVersionCommand,
  SaveSheetFilterViewCommand,
  SaveSheetVersionCommand,
  SetSheetCellMetaCommand,
  SetSheetCellNoteCommand,
  SetSheetConditionPropertiesCommand,
  SetSheetQueryParamFieldsCommand,
  SetWorkbookStructureLockCommand,
  SortSheetRangeByColorCommand,
  SplitSheetTextToColumnsCommand,
  ToggleSheetGroupCollapseCommand,
  ToggleSheetOutlineCommand,
  ToggleSheetTreeNodeCommand,
  TrimSheetRangeWhitespaceCommand,
  UngroupSheetOutlineCommand,
  UpdateSheetChartCommand,
  UpdateSheetFillTrackingMutation,
  UpdateSheetRowColHiddenMutation,
  UpdateSheetSparklineGroupCommand,
  UpdateSheetTemplateMetadataMutation,
} from './commands/sheet-template.command';
import { QueryFormulaFunction } from './formulas/query-function';
import {
  type ISheetIoAdapter,
  ISheetIoService,
  SheetIoService,
  type SheetIoTarget,
} from './services/sheet-io.service';
import {
  ISheetTemplateService,
  type SheetCellMetaLayout,
  type SheetImplicitExpand,
  type SheetPlaceholderSyntax,
  SheetTemplateService,
} from './services/sheet-template.service';
import type {
  ISheetAiCopilotAdapter,
  ISheetFilterView,
  ISheetNamedFunction,
  ISheetScenario,
  ISheetSlicerConfig,
  ISheetTimelineConfig,
} from './types/sheet-report';
import {
  YUDAO_SHEETS_DRAWING_COMMENTS,
  YUDAO_SHEETS_FILTER_VIEWS,
  YUDAO_SHEETS_NAMED_FUNCTIONS,
  YUDAO_SHEETS_SCENARIOS,
  YUDAO_SHEETS_SLICERS,
  YUDAO_SHEETS_TIMELINES,
} from './types/sheet-report';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  computeDatasetAggregation,
  hasCellPlaceholder,
  resolveSelectionMasterCell,
} from './utils/sheet-dataset-engine';
import { ensureSheetFillBaseline } from './utils/sheet-fill-engine';
import {
  buildDateString,
  charFromCode,
  createReportList,
  evaluateJsonPath,
  evaluateStringReplace,
  evaluateWeekExpression,
  extractDateDay,
  extractDateMonth,
  extractDateYear,
  formatChineseNumeral,
  formatChineseWeekday,
  formatDateStr,
  formatNowStr,
  formatReportDate,
  formatReportNumber,
  getReportListElement,
  isReportDate,
  isReportNumber,
  isReportParamEmpty,
  isReportTime,
  mathCeil,
  mathCos,
  mathExp,
  mathFloor,
  mathLog,
  mathLog10,
  mathPow,
  mathRandom,
  mathSin,
  mathSqrt,
  mathTan,
  orderReportList,
  resolveReportParam,
  roundSignificantDigits,
  stringIndexOf,
  stringLength,
  stringLower,
  stringSubstring,
  stringTrim,
  stringUpper,
  truncNumber,
} from './utils/sheet-page-and-conditions';
import {
  canMutateWorkbookStructure,
  formatCnMoney,
  getCellYudaoMeta,
} from './utils/sheet-pro-analytics';
import {
  computeMomGrowth,
  computeShareRatio,
  computeYoyGrowth,
  evaluateIntVal,
  evaluateNvl,
  evaluateStrVal,
} from './utils/sheet-query-and-analytics';
import {
  DeleteSheetMacroCommand,
  ISheetMacroService,
  ReplaySheetMacroCommand,
  SheetMacroService,
  StartSheetMacroRecordCommand,
  StopSheetMacroRecordCommand,
  SyncSheetMacrosMutation,
} from './utils/sheet-macro-recorder';
import {
  DeleteSheetScenarioCommand,
  GenerateScenarioSummaryCommand,
  getWorkbookScenarios,
  normalizeSheetScenario,
  RunSheetDataTableCommand,
  SaveSheetScenarioCommand,
  setWorkbookScenarios,
  SyncSheetScenariosMutation,
} from './utils/sheet-what-if';
import {
  type DateSystem,
  ISheetsOutlineErrorService,
  SheetsOutlineErrorService,
} from './utils/sheet-pro-enums-and-helpers';

export interface IUniverSheetsExtConfig {
  /** Optional pluggable frontend/backend XLSX, CSV, HTML, PDF, DrillDown & Fill IO adapter */
  io?: ISheetIoAdapter;
  /** Default IO execution target (`'auto'` | `'browser'` | `'server'`). Defaults to `'auto'` */
  defaultIoTarget?: SheetIoTarget;
  /** Optional pluggable AI Copilot formula & report template generator */
  aiCopilot?: ISheetAiCopilotAdapter;
  /**
   * Cell custom metadata storage layout:
   * - `'nested'` (default): stores structured metadata under `cell.custom.yudaoMeta`
   * - `'flat'`: stores top-level `cell.custom` keys `expand`, `group`, `hideIf`, `auto` without writing `yudaoMeta`
   */
  cellMetaLayout?: SheetCellMetaLayout;
  /**
   * Default placeholder syntax when binding dataset fields (`'dollar'` = `${...}`, `'hash'` = `#{...}`).
   * Default: `'dollar'`. Orthogonal to `cellMetaLayout` and `implicitExpand`.
   */
  placeholderSyntax?: SheetPlaceholderSyntax;
  /**
   * Default expansion direction for placeholders without explicit `expand`:
   * - `'none'` (default): plain placeholders without `#`/`[]` stay scalar unless `expand` is set
   * - `'v'`: placeholders without explicit `expand` default to vertical list expansion
   */
  implicitExpand?: SheetImplicitExpand;
  /** Enable cell corner markers directly on core plugin startup (helpful when mounting without `@yudaocode/univer-sheets-ui`) */
  datasetMarkers?: boolean;
  /** Whether to forcibly focus every newly switched workbook. Defaults to `false` for multi-instance safety */
  autoFocus?: boolean;
}

export const UNIVER_SHEETS_EXT_PLUGIN_NAME = 'YUDAO_UNIVER_SHEETS_EXT_PLUGIN';

const PROTECTED_EDIT_COMMAND_IDS = new Set<string>([
  'sheet.command.set-range-values',
  'sheet.command.clear-selection-content',
  'sheet.command.clear-selection-all',
  'sheet.command.clear-selection-format',
  'sheet.command.delete-range-move-left',
  'sheet.command.delete-range-move-up',
  'sheet.command.move-range',
  'sheet.command.paste',
  'sheet.command.cut',
  BindSheetCellDatasetCommand.id,
]);

const WORKBOOK_STRUCTURE_COMMAND_IDS = new Set<string>([
  'sheet.command.insert-sheet',
  'sheet.command.remove-sheet',
  'sheet.command.set-worksheet-name',
  'sheet.command.set-worksheet-order',
  'sheet.command.copy-sheet',
  InsertChartSheetCommand.id,
  GenerateSheetPivotCommand.id,
]);

function unwrapFirstCell(variant?: BaseValueObject): BaseValueObject | undefined {
  if (!variant) return undefined;
  return variant.isArray?.() ? (variant as any).getFirstCell?.() : variant;
}

class CnMoneyFormulaFunction extends BaseFunction {
  override minParams = 1;
  override maxParams = 2;

  override calculate(variant: BaseValueObject, unitVariant?: BaseValueObject): BaseValueObject {
    const first = unwrapFirstCell(variant);
    const raw = first?.getValue?.() ?? 0;
    const unitCode = unitVariant ? unwrapFirstCell(unitVariant)?.getValue?.() : undefined;
    return StringValueObject.create(formatCnMoney(raw as number | string, unitCode));
  }
}

class SeqFormulaExecutor extends BaseFunction {
  override minParams = 0;
  override maxParams = 1;

  constructor(
    name: string,
    private readonly _instanceService: IUniverInstanceService
  ) {
    super(name);
  }

  override calculate(resetKeyVariant?: BaseValueObject): BaseValueObject {
    const wb = this.unitId
      ? this._instanceService.getUnit<Workbook>(this.unitId, UniverInstanceType.UNIVER_SHEET)
      : this._instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET);
    const sh = this.subUnitId ? wb?.getSheetBySheetId(this.subUnitId) : wb?.getActiveSheet();
    const cfg = sh?.getConfig();
    const curCell = cfg?.cellData?.[this.row]?.[this.column];
    const stamped = (curCell?.custom as Record<string, unknown> | undefined)?._yudaoSeqValue;
    if (typeof stamped === 'number' && Number.isFinite(stamped)) {
      return NumberValueObject.create(stamped);
    }

    if (!cfg?.cellData) {
      return NumberValueObject.create(this.row + 1);
    }

    const merges = cfg.mergeData ?? [];
    const resolveCellVal = (r: number, c: number): string => {
      const direct = cfg.cellData?.[r]?.[c]?.v;
      if (direct !== undefined && direct !== null && direct !== '') return String(direct);
      const hit = merges.find(
        (m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn
      );
      if (hit) {
        return String(cfg.cellData?.[hit.startRow]?.[hit.startColumn]?.v ?? '');
      }
      return '';
    };

    const hasResetArg = resetKeyVariant !== undefined;
    const targetResetVal = hasResetArg
      ? String(unwrapFirstCell(resetKeyVariant)?.getValue?.() ?? '')
      : null;

    let count = 0;
    for (let r = 0; r <= this.row; r++) {
      const cell = cfg.cellData?.[r]?.[this.column];
      const f = cell?.f;
      if (!f || !/^=\s*SEQ\(/i.test(f)) continue;
      if (hasResetArg) {
        const argMatch = f.trim().match(/^=\s*SEQ\(\s*([^)]*)\s*\)$/i);
        const argStr = argMatch?.[1]?.trim() ?? '';
        const coords = a1ToCellCoords(argStr);
        const rowResetVal = coords ? resolveCellVal(coords.row, coords.col) : argStr.replace(/^['"]|['"]$/g, '');
        if (r === this.row) {
          count += 1;
        } else if (rowResetVal === targetResetVal || (targetResetVal === '' && coords && resolveCellVal(this.row, coords.col) === rowResetVal)) {
          count += 1;
        } else {
          count = 0;
        }
      } else {
        count += 1;
      }
    }

    return NumberValueObject.create(Math.max(1, count));
  }
}

class CaseFormulaExecutor extends BaseFunction {
  override minParams = 2;
  override maxParams = 255;

  override calculate(...variants: BaseValueObject[]): BaseValueObject {
    const pairCount = Math.floor(variants.length / 2);
    for (let i = 0; i < pairCount; i++) {
      const condObj = unwrapFirstCell(variants[i * 2]);
      const rawCond = condObj?.getValue?.();
      const isTruthy =
        rawCond === true ||
        (typeof rawCond === 'number' && rawCond !== 0 && !Number.isNaN(rawCond)) ||
        (typeof rawCond === 'string' &&
          rawCond.trim() !== '' &&
          rawCond.trim() !== '0' &&
          rawCond.trim().toLowerCase() !== 'false');
      if (isTruthy) {
        return unwrapFirstCell(variants[i * 2 + 1]) ?? StringValueObject.create('');
      }
    }
    if (variants.length % 2 === 1) {
      return unwrapFirstCell(variants[variants.length - 1]) ?? StringValueObject.create('');
    }
    return StringValueObject.create('');
  }
}

class DbAggFormulaExecutor extends BaseFunction {
  constructor(
    private readonly _aggFn: 'DBSUM' | 'DBAVG' | 'DBMAX' | 'DBMIN' | 'DBCOUNT',
    private readonly _resolveDataset: (unitId?: Nullable<string>) => Record<string, unknown> | undefined
  ) {
    super(_aggFn);
    this.minParams = _aggFn === 'DBCOUNT' ? 1 : 2;
    this.maxParams = 2;
  }

  override calculate(listKeyVariant: BaseValueObject, fieldKeyVariant?: BaseValueObject): BaseValueObject {
    const listKey = String(unwrapFirstCell(listKeyVariant)?.getValue?.() ?? '');
    const fieldKey = fieldKeyVariant
      ? String(unwrapFirstCell(fieldKeyVariant)?.getValue?.() ?? '')
      : undefined;
    const dataset = this._resolveDataset(this.unitId) ?? {};
    const val = computeDatasetAggregation(this._aggFn, listKey, fieldKey, dataset);
    return NumberValueObject.create(val ?? 0);
  }
}

function extractVariantValues(variant?: BaseValueObject): unknown[] {
  if (!variant) return [];
  if (variant.isArray?.()) {
    const out: unknown[] = [];
    (variant as any).iterator?.((cellVal: Nullable<BaseValueObject>) => {
      if (cellVal && !cellVal.isNull?.()) {
        out.push(cellVal.getValue?.());
      }
    });
    return out;
  }
  return [variant.getValue?.()];
}

function toValueObject(raw: unknown): BaseValueObject {
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    return NumberValueObject.create(raw);
  }
  if (typeof raw === 'boolean') {
    return BooleanValueObject.create(raw);
  }
  if (Array.isArray(raw)) {
    return StringValueObject.create(raw.map((v) => (v == null ? '' : String(v))).join(','));
  }
  return StringValueObject.create(raw == null ? '' : String(raw));
}

class GenericEnterpriseFormulaExecutor extends BaseFunction {
  constructor(
    name: string,
    minP: number,
    maxP: number,
    private readonly _fn: (args: BaseValueObject[], unitId?: Nullable<string>) => unknown
  ) {
    super(name);
    this.minParams = minP;
    this.maxParams = maxP;
  }

  override calculate(...variants: BaseValueObject[]): BaseValueObject {
    return toValueObject(this._fn(variants, this.unitId));
  }
}

export class UniverSheetsExtPlugin extends Plugin {
  static override pluginName = UNIVER_SHEETS_EXT_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-sheets';

  constructor(
    private readonly _config: Partial<IUniverSheetsExtConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector,
    @IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService,
    @ICommandService private readonly _commandService: ICommandService,
    @Optional(SheetInterceptorService) private readonly _sheetInterceptorService?: SheetInterceptorService,
    @Optional(IFunctionService) private readonly _functionService?: IFunctionService
  ) {
    super();
  }

  private _selectionHookInitializer?: () => void;
  private _sheetInterceptorInitializer?: () => void;

  override onReady(): void {
    this._selectionHookInitializer?.();
    this._sheetInterceptorInitializer?.();
  }

  private _checkCommandAllowedByProtection(
    commandInfo: ICommandInfo,
    templateService: ISheetTemplateService
  ): boolean {
    if (WORKBOOK_STRUCTURE_COMMAND_IDS.has(commandInfo.id)) {
      const p = (commandInfo.params ?? {}) as Record<string, any>;
      const wb = p.unitId
        ? this._univerInstanceService.getUnit<Workbook>(p.unitId, UniverInstanceType.UNIVER_SHEET)
        : this._univerInstanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET);
      if (wb) {
        const uId = wb.getUnitId();
        if (!canMutateWorkbookStructure(templateService.getTemplateMetadata(uId))) {
          templateService.notifyProtectionBlocked(
            uId,
            '当前工作簿已开启结构锁定保护，禁止增删、重命名或移动工作表'
          );
          return false;
        }
      }
    }

    if (!PROTECTED_EDIT_COMMAND_IDS.has(commandInfo.id)) {
      return true;
    }

    const params = (commandInfo.params ?? {}) as Record<string, any>;
    const workbook = params.unitId
      ? this._univerInstanceService.getUnit<Workbook>(params.unitId, UniverInstanceType.UNIVER_SHEET)
      : this._univerInstanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET);
    if (!workbook) return true;

    const unitId = workbook.getUnitId();
    const prot = templateService.getSheetProtection(unitId);
    if (!prot?.enabled) return true;

    const targetSid = params.subUnitId ?? params.sheetId;
    const sheet = targetSid ? workbook.getSheetBySheetId(targetSid) : workbook.getActiveSheet();
    const subUnitId = sheet?.getSheetId();
    const sheetName = sheet?.getName();

    const targetRanges: IRange[] = [];

    if (commandInfo.id === BindSheetCellDatasetCommand.id) {
      let row = typeof params.row === 'number' ? params.row : undefined;
      let col = typeof params.col === 'number' ? params.col : undefined;
      if (row === undefined || col === undefined) {
        try {
          const primary = this._injector
            .get(SheetsSelectionsService)
            .getCurrentLastSelectionPrimaryCell();
          row = row ?? primary?.actualRow ?? 0;
          col = col ?? primary?.actualColumn ?? 0;
        } catch {
          row = row ?? 0;
          col = col ?? 0;
        }
      }
      targetRanges.push({ startRow: row, endRow: row, startColumn: col, endColumn: col });
    } else if (params.range && typeof params.range.startRow === 'number') {
      targetRanges.push(params.range as IRange);
    } else if (Array.isArray(params.ranges) && params.ranges.length > 0) {
      targetRanges.push(...(params.ranges as IRange[]));
    } else if (params.toRange || params.fromRange) {
      if (params.fromRange) targetRanges.push(params.fromRange as IRange);
      if (params.toRange) targetRanges.push(params.toRange as IRange);
    } else if (
      params.value &&
      typeof params.value === 'object' &&
      !Array.isArray(params.value) &&
      !('v' in params.value || 'f' in params.value || 's' in params.value || 'p' in params.value || 'custom' in params.value)
    ) {
      for (const [rk, rowObj] of Object.entries(params.value as Record<string, any>)) {
        const r = Number(rk);
        if (Number.isNaN(r) || !rowObj || typeof rowObj !== 'object') continue;
        for (const ck of Object.keys(rowObj)) {
          const c = Number(ck);
          if (!Number.isNaN(c)) {
            targetRanges.push({ startRow: r, endRow: r, startColumn: c, endColumn: c });
          }
        }
      }
    } else {
      try {
        const sels = this._injector.get(SheetsSelectionsService).getCurrentSelections();
        for (const s of sels) {
          if (s?.range) targetRanges.push(s.range);
        }
      } catch {
        // Headless fallback
      }
    }

    if (targetRanges.length === 0) {
      targetRanges.push({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 });
    }

    const sheetMerges = sheet?.getMergeData() ?? [];
    for (const rng of targetRanges) {
      for (let r = rng.startRow; r <= rng.endRow; r++) {
        for (let c = rng.startColumn; c <= rng.endColumn; c++) {
          const master = resolveSelectionMasterCell({ row: r, col: c }, sheetMerges);
          if (!templateService.isCellEditable(unitId, master.row, master.col, subUnitId, sheetName)) {
            templateService.notifyProtectionBlocked(unitId, prot.message);
            return false;
          }
        }
      }
    }

    return true;
  }

  override onStarting(): void {
    try {
      const localeSvc = this._injector.get(LocaleService);
      localeSvc.t('__probe__');
    } catch {
      try {
        this._injector.get(LocaleService).load({
          [LocaleType.ZH_CN]: {},
          [LocaleType.EN_US]: {},
        });
      } catch {
        // Optional LocaleService
      }
    }

    const dependencies: Dependency[] = [
      [ISheetIoService, { useClass: SheetIoService }],
      [ISheetTemplateService, { useClass: SheetTemplateService }],
      [ISheetMacroService, { useClass: SheetMacroService }],
      [ISheetsOutlineErrorService, { useClass: SheetsOutlineErrorService }],
    ];
    dependencies.forEach((dep) => {
      if (!this._injector.has(dep[0] as any)) {
        this._injector.add(dep);
      }
    });

    // Eagerly instantiate SheetMacroService & SheetTemplateService before registering resource hooks
    this._injector.get(ISheetMacroService);
    const templateService = this._injector.get(ISheetTemplateService);

    try {
      const resourceManager = this._injector.get(IResourceManagerService);
      this.disposeWithMe(
        resourceManager.registerPluginResource({
          pluginName: YUDAO_SHEETS_SCENARIOS as any,
          businesses: [UniverInstanceType.UNIVER_SHEET],
          toJson: (unitId: string) => {
            const wb = this._univerInstanceService.getUnit<Workbook>(
              unitId,
              UniverInstanceType.UNIVER_SHEET
            );
            const list = wb
              ? getWorkbookScenarios(wb)
              : (templateService.getTemplateMetadata(unitId).scenarioList ?? []);
            return JSON.stringify(list);
          },
          parseJson: (json: string) => {
            try {
              const parsed = JSON.parse(json);
              return Array.isArray(parsed) ? parsed : [];
            } catch {
              return [];
            }
          },
          onLoad: (unitId: string, model: ISheetScenario[]) => {
            if (!Array.isArray(model)) return;
            const normalized = model.map((s) => normalizeSheetScenario(s));
            const wb = this._univerInstanceService.getUnit<Workbook>(
              unitId,
              UniverInstanceType.UNIVER_SHEET
            );
            if (wb) setWorkbookScenarios(wb, normalized);
            const prevMeta = templateService.getTemplateMetadata(unitId);
            templateService.setTemplateMetadata(unitId, {
              ...prevMeta,
              scenarioList: normalized,
            });
          },
          onUnLoad: () => {},
        })
      );

      this.disposeWithMe(
        resourceManager.registerPluginResource({
          pluginName: YUDAO_SHEETS_SLICERS as any,
          businesses: [UniverInstanceType.UNIVER_SHEET],
          toJson: (unitId: string) =>
            JSON.stringify(templateService.getSlicers(unitId) ?? []),
          parseJson: (json: string) => {
            try {
              const parsed = JSON.parse(json);
              return Array.isArray(parsed) ? parsed : [];
            } catch {
              return [];
            }
          },
          onLoad: (unitId: string, model: ISheetSlicerConfig[]) => {
            if (!Array.isArray(model) || model.length === 0) return;
            const prevMeta = templateService.getTemplateMetadata(unitId);
            templateService.setTemplateMetadata(unitId, {
              ...prevMeta,
              slicers: model,
            });
          },
          onUnLoad: () => {},
        })
      );

      this.disposeWithMe(
        resourceManager.registerPluginResource({
          pluginName: YUDAO_SHEETS_TIMELINES as any,
          businesses: [UniverInstanceType.UNIVER_SHEET],
          toJson: (unitId: string) =>
            JSON.stringify(templateService.getTimelines(unitId) ?? []),
          parseJson: (json: string) => {
            try {
              const parsed = JSON.parse(json);
              return Array.isArray(parsed) ? parsed : [];
            } catch {
              return [];
            }
          },
          onLoad: (unitId: string, model: ISheetTimelineConfig[]) => {
            if (!Array.isArray(model) || model.length === 0) return;
            const prevMeta = templateService.getTemplateMetadata(unitId);
            templateService.setTemplateMetadata(unitId, {
              ...prevMeta,
              timelines: model,
            });
          },
          onUnLoad: () => {},
        })
      );

      this.disposeWithMe(
        resourceManager.registerPluginResource({
          pluginName: YUDAO_SHEETS_NAMED_FUNCTIONS as any,
          businesses: [UniverInstanceType.UNIVER_SHEET],
          toJson: (unitId: string) =>
            JSON.stringify(templateService.getTemplateMetadata(unitId).namedFunctions ?? []),
          parseJson: (json: string) => {
            try {
              const parsed = JSON.parse(json);
              return Array.isArray(parsed) ? parsed : [];
            } catch {
              return [];
            }
          },
          onLoad: (unitId: string, model: ISheetNamedFunction[]) => {
            if (!Array.isArray(model) || model.length === 0) return;
            const prevMeta = templateService.getTemplateMetadata(unitId);
            templateService.setTemplateMetadata(unitId, {
              ...prevMeta,
              namedFunctions: model,
            });
          },
          onUnLoad: () => {},
        })
      );

      this.disposeWithMe(
        resourceManager.registerPluginResource({
          pluginName: YUDAO_SHEETS_FILTER_VIEWS as any,
          businesses: [UniverInstanceType.UNIVER_SHEET],
          toJson: (unitId: string) => {
            const meta = templateService.getTemplateMetadata(unitId);
            const activeMap = meta.activeFilterViewBySheet ?? {};
            const views = (meta.filterViews ?? []).map((fv) => ({
              ...fv,
              ...(activeMap[fv.sheetId] !== undefined
                ? { isActive: activeMap[fv.sheetId] === fv.id }
                : fv.isActive !== undefined
                  ? { isActive: Boolean(fv.isActive) }
                  : {}),
            }));
            return JSON.stringify(views);
          },
          parseJson: (json: string) => {
            try {
              const parsed = JSON.parse(json);
              if (Array.isArray(parsed)) return parsed;
              if (parsed && Array.isArray(parsed.filterViews)) return parsed.filterViews;
              return [];
            } catch {
              return [];
            }
          },
          onLoad: (unitId: string, model: ISheetFilterView[]) => {
            if (!Array.isArray(model) || model.length === 0) return;
            const prevMeta = templateService.getTemplateMetadata(unitId);
            const activeMap: Record<string, string | null> = {
              ...(prevMeta.activeFilterViewBySheet ?? {}),
            };
            for (const fv of model) {
              if (fv?.isActive && fv.sheetId) {
                activeMap[fv.sheetId] = fv.id;
              }
            }
            templateService.setTemplateMetadata(unitId, {
              ...prevMeta,
              filterViews: model,
              activeFilterViewBySheet: activeMap,
            });
          },
          onUnLoad: () => {},
        })
      );

      this.disposeWithMe(
        resourceManager.registerPluginResource({
          pluginName: YUDAO_SHEETS_DRAWING_COMMENTS as any,
          businesses: [UniverInstanceType.UNIVER_SHEET],
          toJson: (unitId: string) =>
            JSON.stringify(templateService.getTemplateMetadata(unitId).drawingComments ?? {}),
          parseJson: (json: string) => {
            try {
              const parsed = JSON.parse(json);
              return parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {};
            } catch {
              return {};
            }
          },
          onLoad: (unitId: string, model: Record<string, Array<Record<string, any>>>) => {
            if (!model || typeof model !== 'object' || Object.keys(model).length === 0) return;
            const prevMeta = templateService.getTemplateMetadata(unitId);
            templateService.setTemplateMetadata(unitId, {
              ...prevMeta,
              drawingComments: {
                ...(prevMeta.drawingComments ?? {}),
                ...model,
              },
            });
          },
          onUnLoad: () => {},
        })
      );
    } catch {
      // Optional IResourceManagerService in bare test harnesses
    }

    const ioService = this._injector.get(ISheetIoService);
    if (this._config.io) {
      ioService.setAdapter(this._config.io);
    }
    if (this._config.defaultIoTarget) {
      ioService.setDefaultIoTarget(this._config.defaultIoTarget);
    }

    if (this._config.aiCopilot) {
      templateService.setAiCopilotAdapter(this._config.aiCopilot);
    }
    if (this._config.cellMetaLayout) {
      templateService.setCellMetaLayout(this._config.cellMetaLayout);
    }
    if (this._config.placeholderSyntax) {
      templateService.setPlaceholderSyntax(this._config.placeholderSyntax);
    }
    if (this._config.implicitExpand) {
      templateService.setImplicitExpand(this._config.implicitExpand);
    }
    if (typeof this._config.datasetMarkers === 'boolean') {
      templateService.setDatasetMarkersEnabled(this._config.datasetMarkers);
    }

    const focusSub = this._univerInstanceService
      .getCurrentTypeOfUnit$<Workbook>(UniverInstanceType.UNIVER_SHEET)
      .subscribe((unit) => {
        if (!unit) return;
        this._selectionHookInitializer?.();
        this._sheetInterceptorInitializer?.();
        const currentFocused = this._univerInstanceService.getFocusedUnit();
        if (this._config.autoFocus === true || currentFocused == null) {
          if (currentFocused?.getUnitId() !== unit.getUnitId()) {
            this._univerInstanceService.focusUnit(unit.getUnitId());
          }
        }
      });
    this.disposeWithMe({ dispose: () => focusSub.unsubscribe() });

    const commands = [
      BindSheetCellDatasetCommand,
      SetSheetCellMetaCommand,
      FillSheetDatasetCommand,
      GenerateSheetPivotCommand,
      DrillDownSheetPivotCellCommand,
      ToggleSheetGroupCollapseCommand,
      ToggleSheetTreeNodeCommand,
      UpdateSheetFillTrackingMutation,
      UpdateSheetTemplateMetadataMutation,
      UpdateSheetRowColHiddenMutation,
      ReplaceWorkbookExtraConfigMutation,
      InsertSheetFillRowCommand,
      DeleteSheetFillRowCommand,
      ApplyImportedSheetDataCommand,
      ApplyImportedWorkbookDataCommand,
      SaveSheetVersionCommand,
      RestoreSheetVersionCommand,
      AddOrUpdateSheetSlicerCommand,
      RemoveSheetSlicerCommand,
      ApplySheetSlicerSelectionCommand,
      AddOrUpdateSheetTimelineCommand,
      RemoveSheetTimelineCommand,
      ApplySheetTimelineFilterCommand,
      GroupSheetOutlineCommand,
      UngroupSheetOutlineCommand,
      ToggleSheetOutlineCommand,
      ExpandSheetOutlineToLevelCommand,
      AddOrUpdateSheetShapeCommand,
      RemoveSheetShapeCommand,
      UpdateSheetSparklineGroupCommand,
      UpdateSheetChartCommand,
      RemoveSheetChartCommand,
      RefreshSheetPivotCommand,
      DeduplicateSheetRowsCommand,
      SplitSheetTextToColumnsCommand,
      TrimSheetRangeWhitespaceCommand,
      InsertChartSheetCommand,
      SaveSheetFilterViewCommand,
      ApplySheetFilterViewCommand,
      RemoveSheetFilterViewCommand,
      SortSheetRangeByColorCommand,
      FilterSheetRowsByColorCommand,
      GoalSeekSheetCommand,
      ApplySheetScenarioCommand,
      SaveSheetScenarioCommand,
      DeleteSheetScenarioCommand,
      RunSheetDataTableCommand,
      GenerateScenarioSummaryCommand,
      SyncSheetScenariosMutation,
      StartSheetMacroRecordCommand,
      StopSheetMacroRecordCommand,
      ReplaySheetMacroCommand,
      DeleteSheetMacroCommand,
      SyncSheetMacrosMutation,
      SetSheetCellNoteCommand,
      SetWorkbookStructureLockCommand,
      SetSheetQueryParamFieldsCommand,
      ApplySheetQueryParamsAndFillCommand,
      SetSheetConditionPropertiesCommand,
      ApplySheetConditionPropertiesCommand,
    ];
    for (const cmd of commands) {
      this.disposeWithMe(this._commandService.registerCommand(cmd));
    }

    // 1. Sheet & Range Edit Protection + Automatic Fill Row Baseline Capture before edits
    this.disposeWithMe(
      this._commandService.beforeCommandExecuted((commandInfo) => {
        if (!this._checkCommandAllowedByProtection(commandInfo, templateService)) {
          throw new CanceledError();
        }

        // Capture initial baseline values on existing fill detail rows before first edit
        if (
          commandInfo.id === SetRangeValuesCommand.id ||
          commandInfo.id === SetRangeValuesMutation.id
        ) {
          const p = (commandInfo.params ?? {}) as Record<string, any>;
          const wb = p.unitId
            ? this._univerInstanceService.getUnit<Workbook>(p.unitId, UniverInstanceType.UNIVER_SHEET)
            : this._univerInstanceService.getCurrentUnitOfType<Workbook>(
                UniverInstanceType.UNIVER_SHEET
              );
          const sh = p.subUnitId ? wb?.getSheetBySheetId(p.subUnitId) : wb?.getActiveSheet();
          if (sh) {
            ensureSheetFillBaseline(sh.getConfig());
          }
        }
      })
    );

    // CSP-safe `onCellClick` lifecycle hook dispatch on cell selection (command & selection service)
    let dispatchingSelectionHook = false;
    const fireCellClickHook = (
      selections: Nullable<any[]>,
      explicitUnitId?: string,
      explicitSubUnitId?: string
    ) => {
      if (dispatchingSelectionHook || !Array.isArray(selections) || selections.length === 0) return;
      const wb = explicitUnitId
        ? this._univerInstanceService.getUnit<Workbook>(explicitUnitId, UniverInstanceType.UNIVER_SHEET)
        : this._univerInstanceService.getCurrentUnitOfType<Workbook>(
            UniverInstanceType.UNIVER_SHEET
          );
      if (!wb) return;
      const unitId = wb.getUnitId();
      const metaCfg = templateService.getTemplateMetadata(unitId);
      const ioAdapter = this._injector.get(ISheetIoService).getAdapter();
      const hook = metaCfg.onCellClick ?? ioAdapter.onCellClick;
      if (!hook) return;
      const sh = explicitSubUnitId ? wb.getSheetBySheetId(explicitSubUnitId) : wb.getActiveSheet();
      if (!sh) return;
      const firstSel = selections[selections.length - 1] ?? selections[0];
      const rawR = firstSel?.primary?.actualRow ?? firstSel?.range?.startRow;
      const rawC = firstSel?.primary?.actualColumn ?? firstSel?.range?.startColumn;
      if (typeof rawR !== 'number' || typeof rawC !== 'number') return;
      const master = resolveSelectionMasterCell({ row: rawR, col: rawC }, sh.getMergeData());
      const cell = sh.getCellRaw(master.row, master.col);
      dispatchingSelectionHook = true;
      try {
        hook({
          unitId,
          sheetId: sh.getSheetId(),
          row: master.row,
          col: master.col,
          cellRef: cellCoordsToA1(master.row, master.col),
          value: cell?.v,
          meta: getCellYudaoMeta(cell) ?? undefined,
        });
      } finally {
        dispatchingSelectionHook = false;
      }
    };

    let hasSelectionServiceSub = false;
    const bindSelectionServiceHook = () => {
      if (hasSelectionServiceSub) return;
      try {
        const selSvc = this._injector.get(SheetsSelectionsService);
        if (selSvc?.selectionChanged$) {
          const sub = selSvc.selectionChanged$.subscribe((sels) => {
            fireCellClickHook(sels);
          });
          hasSelectionServiceSub = true;
          this.disposeWithMe({ dispose: () => sub.unsubscribe() });
        }
      } catch {
        // Defer to onReady or fallback to command listener
      }
    };
    bindSelectionServiceHook();
    this._selectionHookInitializer = bindSelectionServiceHook;

    this.disposeWithMe(
      this._commandService.onCommandExecuted((commandInfo) => {
        if (commandInfo.id !== 'sheet.operation.set-selections') return;
        bindSelectionServiceHook();
        if (hasSelectionServiceSub) return;
        const p = (commandInfo.params ?? {}) as Record<string, any>;
        fireCellClickHook(p.selections, p.unitId, p.subUnitId);
      })
    );

    let hasBeforeCommandInterceptor = false;
    let hasCellContentInterceptor = false;
    const resolveSheetInterceptorService = (): SheetInterceptorService | undefined => {
      if (this._sheetInterceptorService) return this._sheetInterceptorService;
      try {
        return this._injector.get(SheetInterceptorService);
      } catch {
        return undefined;
      }
    };

    const bindBeforeCommandInterceptor = () => {
      if (hasBeforeCommandInterceptor) return;
      const svc = resolveSheetInterceptorService();
      if (!svc) return;
      hasBeforeCommandInterceptor = true;
      this.disposeWithMe(
        svc.interceptBeforeCommand({
          priority: 100,
          performCheck: async (info) =>
            this._checkCommandAllowedByProtection(info, templateService),
        })
      );
    };
    bindBeforeCommandInterceptor();

    // Register native enterprise report formula executors (all 54+ functions)
    if (this._functionService) {
      const resolveDatasetForUnit = (uId?: Nullable<string>) => {
        const targetId =
          uId ||
          this._univerInstanceService
            .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
            ?.getUnitId();
        return targetId ? templateService.getActiveDataset(targetId) : undefined;
      };

      const scalar = (args: BaseValueObject[], idx: number) => unwrapFirstCell(args[idx])?.getValue?.();

      const customExecutors: Array<{ name: string; instance: BaseFunction }> = [
        { name: 'QUERY', instance: new QueryFormulaFunction('QUERY') },
        { name: 'CNMONEY', instance: new CnMoneyFormulaFunction('CNMONEY') },
        { name: 'RMB', instance: new CnMoneyFormulaFunction('RMB') },
        { name: 'SEQ', instance: new SeqFormulaExecutor('SEQ', this._univerInstanceService) },
        { name: 'CASE', instance: new CaseFormulaExecutor('CASE') },
        { name: 'DBSUM', instance: new DbAggFormulaExecutor('DBSUM', resolveDatasetForUnit) },
        { name: 'DBAVG', instance: new DbAggFormulaExecutor('DBAVG', resolveDatasetForUnit) },
        { name: 'DBMAX', instance: new DbAggFormulaExecutor('DBMAX', resolveDatasetForUnit) },
        { name: 'DBMIN', instance: new DbAggFormulaExecutor('DBMIN', resolveDatasetForUnit) },
        { name: 'DBCOUNT', instance: new DbAggFormulaExecutor('DBCOUNT', resolveDatasetForUnit) },
        {
          name: 'MOM',
          instance: new GenericEnterpriseFormulaExecutor('MOM', 2, 2, (args) =>
            computeMomGrowth(scalar(args, 0), scalar(args, 1))
          ),
        },
        {
          name: 'YOY',
          instance: new GenericEnterpriseFormulaExecutor('YOY', 2, 2, (args) =>
            computeYoyGrowth(scalar(args, 0), scalar(args, 1))
          ),
        },
        {
          name: 'RATIO',
          instance: new GenericEnterpriseFormulaExecutor('RATIO', 2, 2, (args) => {
            const vals = extractVariantValues(args[1]);
            return computeShareRatio(scalar(args, 0), vals.length > 1 ? vals : vals[0]);
          }),
        },
        {
          name: 'NVL',
          instance: new GenericEnterpriseFormulaExecutor('NVL', 2, 2, (args) =>
            evaluateNvl(scalar(args, 0), scalar(args, 1))
          ),
        },
        {
          name: 'INTVAL',
          instance: new GenericEnterpriseFormulaExecutor('INTVAL', 1, 1, (args) =>
            evaluateIntVal(scalar(args, 0))
          ),
        },
        {
          name: 'STRVAL',
          instance: new GenericEnterpriseFormulaExecutor('STRVAL', 1, 1, (args) =>
            evaluateStrVal(scalar(args, 0))
          ),
        },
        {
          name: 'JSON',
          instance: new GenericEnterpriseFormulaExecutor('JSON', 2, 2, (args) =>
            evaluateJsonPath(scalar(args, 0), String(scalar(args, 1) ?? ''))
          ),
        },
        {
          name: 'FORMATDATE',
          instance: new GenericEnterpriseFormulaExecutor('FORMATDATE', 1, 2, (args) =>
            formatReportDate(scalar(args, 0), args[1] ? String(scalar(args, 1) ?? 'yyyy-MM-dd') : 'yyyy-MM-dd')
          ),
        },
        {
          name: 'FORMATNUMBER',
          instance: new GenericEnterpriseFormulaExecutor('FORMATNUMBER', 1, 2, (args) =>
            formatReportNumber(scalar(args, 0), args[1] ? String(scalar(args, 1) ?? '#,##0.00') : '#,##0.00')
          ),
        },
        {
          name: 'CHN',
          instance: new GenericEnterpriseFormulaExecutor('CHN', 1, 2, (args) =>
            formatChineseNumeral(scalar(args, 0), args[1] ? scalar(args, 1) : undefined)
          ),
        },
        {
          name: 'LIST',
          instance: new GenericEnterpriseFormulaExecutor('LIST', 0, 255, (args) =>
            createReportList(...args.map((_, idx) => scalar(args, idx)))
          ),
        },
        {
          name: 'ORDER',
          instance: new GenericEnterpriseFormulaExecutor('ORDER', 1, 2, (args) => {
            const vals = extractVariantValues(args[0]);
            return orderReportList(
              vals.length > 1 ? vals : vals[0],
              args[1] ? scalar(args, 1) : 'asc'
            );
          }),
        },
        {
          name: 'GET',
          instance: new GenericEnterpriseFormulaExecutor('GET', 1, 3, (args) => {
            const vals = extractVariantValues(args[0]);
            return getReportListElement(
              vals.length > 1 ? vals : vals[0],
              args[1] ? scalar(args, 1) : undefined,
              args[2] ? scalar(args, 2) : undefined
            );
          }),
        },
        {
          name: 'PARAM',
          instance: new GenericEnterpriseFormulaExecutor('PARAM', 1, 1, (args, uId) =>
            resolveReportParam(resolveDatasetForUnit(uId), String(scalar(args, 0) ?? ''))
          ),
        },
        {
          name: 'PARAMEMPTY',
          instance: new GenericEnterpriseFormulaExecutor('PARAMEMPTY', 1, 1, (args, uId) =>
            isReportParamEmpty(resolveDatasetForUnit(uId), String(scalar(args, 0) ?? ''))
          ),
        },
        {
          name: 'EMPTYPARAM',
          instance: new GenericEnterpriseFormulaExecutor('EMPTYPARAM', 1, 1, (args, uId) =>
            isReportParamEmpty(resolveDatasetForUnit(uId), String(scalar(args, 0) ?? ''))
          ),
        },
        {
          name: 'WEEK',
          instance: new GenericEnterpriseFormulaExecutor('WEEK', 0, 2, (args) =>
            evaluateWeekExpression(
              args.length > 0 ? scalar(args, 0) : undefined,
              args.length > 1 ? scalar(args, 1) : undefined
            )
          ),
        },
        {
          name: 'WEEKDAY_CN',
          instance: new GenericEnterpriseFormulaExecutor('WEEKDAY_CN', 0, 1, (args) =>
            formatChineseWeekday(args.length > 0 ? scalar(args, 0) : undefined)
          ),
        },
        {
          name: 'COLOR',
          instance: new GenericEnterpriseFormulaExecutor('COLOR', 2, 3, (args) => scalar(args, 0) ?? ''),
        },
        {
          name: 'ROWCOLOR',
          instance: new GenericEnterpriseFormulaExecutor('ROWCOLOR', 2, 3, (args) => scalar(args, 0) ?? ''),
        },
        {
          name: 'FONTBOLD',
          instance: new GenericEnterpriseFormulaExecutor('FONTBOLD', 1, 1, (args) => scalar(args, 0) ?? ''),
        },
        {
          name: 'ROWFONTBOLD',
          instance: new GenericEnterpriseFormulaExecutor('ROWFONTBOLD', 1, 1, (args) => scalar(args, 0) ?? ''),
        },
        {
          name: 'NOWSTR',
          instance: new GenericEnterpriseFormulaExecutor('NOWSTR', 0, 1, (args) =>
            formatNowStr(args[0] ? String(scalar(args, 0) ?? 'yyyy-MM-dd HH:mm:ss') : 'yyyy-MM-dd HH:mm:ss')
          ),
        },
        {
          name: 'DATESTR',
          instance: new GenericEnterpriseFormulaExecutor('DATESTR', 0, 3, (args) =>
            formatDateStr(
              args.length > 0 ? scalar(args, 0) : undefined,
              args.length > 1 ? String(scalar(args, 1) ?? 'yyyy-MM-dd') : 'yyyy-MM-dd',
              args.length > 2 ? scalar(args, 2) : undefined
            )
          ),
        },
        {
          name: 'DATE2STR',
          instance: new GenericEnterpriseFormulaExecutor('DATE2STR', 0, 3, (args) =>
            formatDateStr(
              args.length > 0 ? scalar(args, 0) : undefined,
              args.length > 1 ? String(scalar(args, 1) ?? 'yyyy-MM-dd') : 'yyyy-MM-dd',
              args.length > 2 ? scalar(args, 2) : undefined
            )
          ),
        },
        {
          name: 'ISDATE',
          instance: new GenericEnterpriseFormulaExecutor('ISDATE', 1, 1, (args) => isReportDate(scalar(args, 0))),
        },
        {
          name: 'ISTIME',
          instance: new GenericEnterpriseFormulaExecutor('ISTIME', 1, 1, (args) => isReportTime(scalar(args, 0))),
        },
        {
          name: 'ISNUMBER',
          instance: new GenericEnterpriseFormulaExecutor('ISNUMBER', 1, 1, (args) => isReportNumber(scalar(args, 0))),
        },
        {
          name: 'VALID',
          instance: new GenericEnterpriseFormulaExecutor('VALID', 1, 2, (args) =>
            roundSignificantDigits(scalar(args, 0), args[1] ? scalar(args, 1) : 2)
          ),
        },
        {
          name: 'TRUNC',
          instance: new GenericEnterpriseFormulaExecutor('TRUNC', 1, 2, (args) =>
            truncNumber(scalar(args, 0), args[1] ? scalar(args, 1) : 0)
          ),
        },
        {
          name: 'CHAR',
          instance: new GenericEnterpriseFormulaExecutor('CHAR', 1, 1, (args) => charFromCode(scalar(args, 0))),
        },
        {
          name: 'DATE',
          instance: new GenericEnterpriseFormulaExecutor('DATE', 3, 3, (args) =>
            buildDateString(scalar(args, 0), scalar(args, 1), scalar(args, 2))
          ),
        },
        {
          name: 'YEAR',
          instance: new GenericEnterpriseFormulaExecutor('YEAR', 0, 1, (args) =>
            extractDateYear(args.length > 0 ? scalar(args, 0) : undefined)
          ),
        },
        {
          name: 'MONTH',
          instance: new GenericEnterpriseFormulaExecutor('MONTH', 0, 1, (args) =>
            extractDateMonth(args.length > 0 ? scalar(args, 0) : undefined)
          ),
        },
        {
          name: 'DAY',
          instance: new GenericEnterpriseFormulaExecutor('DAY', 0, 1, (args) =>
            extractDateDay(args.length > 0 ? scalar(args, 0) : undefined)
          ),
        },
        {
          name: 'LENGTH',
          instance: new GenericEnterpriseFormulaExecutor('LENGTH', 1, 1, (args) => {
            const vals = extractVariantValues(args[0]);
            return stringLength(vals.length > 1 ? vals : vals[0]);
          }),
        },
        {
          name: 'INDEXOF',
          instance: new GenericEnterpriseFormulaExecutor('INDEXOF', 2, 3, (args) =>
            stringIndexOf(scalar(args, 0), scalar(args, 1), args[2] ? scalar(args, 2) : 0)
          ),
        },
        {
          name: 'SUBSTRING',
          instance: new GenericEnterpriseFormulaExecutor('SUBSTRING', 2, 3, (args) =>
            stringSubstring(scalar(args, 0), scalar(args, 1), args[2] ? scalar(args, 2) : undefined)
          ),
        },
        {
          name: 'REPLACE',
          instance: new GenericEnterpriseFormulaExecutor('REPLACE', 3, 4, (args) =>
            evaluateStringReplace(args.map((_, idx) => scalar(args, idx)))
          ),
        },
        {
          name: 'TRIM',
          instance: new GenericEnterpriseFormulaExecutor('TRIM', 1, 1, (args) => stringTrim(scalar(args, 0))),
        },
        {
          name: 'UPPER',
          instance: new GenericEnterpriseFormulaExecutor('UPPER', 1, 1, (args) => stringUpper(scalar(args, 0))),
        },
        {
          name: 'LOWER',
          instance: new GenericEnterpriseFormulaExecutor('LOWER', 1, 1, (args) => stringLower(scalar(args, 0))),
        },
        {
          name: 'CEIL',
          instance: new GenericEnterpriseFormulaExecutor('CEIL', 1, 2, (args) =>
            mathCeil(scalar(args, 0), args[1] ? scalar(args, 1) : undefined)
          ),
        },
        {
          name: 'FLOOR',
          instance: new GenericEnterpriseFormulaExecutor('FLOOR', 1, 2, (args) =>
            mathFloor(scalar(args, 0), args[1] ? scalar(args, 1) : undefined)
          ),
        },
        {
          name: 'POW',
          instance: new GenericEnterpriseFormulaExecutor('POW', 2, 2, (args) =>
            mathPow(scalar(args, 0), scalar(args, 1))
          ),
        },
        {
          name: 'RANDOM',
          instance: new GenericEnterpriseFormulaExecutor('RANDOM', 0, 2, (args) =>
            mathRandom(args[0] ? scalar(args, 0) : undefined, args[1] ? scalar(args, 1) : undefined)
          ),
        },
        {
          name: 'LOG',
          instance: new GenericEnterpriseFormulaExecutor('LOG', 1, 2, (args) =>
            mathLog(scalar(args, 0), args[1] ? scalar(args, 1) : undefined)
          ),
        },
        {
          name: 'LOG10',
          instance: new GenericEnterpriseFormulaExecutor('LOG10', 1, 1, (args) => mathLog10(scalar(args, 0))),
        },
        {
          name: 'SIN',
          instance: new GenericEnterpriseFormulaExecutor('SIN', 1, 1, (args) => mathSin(scalar(args, 0))),
        },
        {
          name: 'COS',
          instance: new GenericEnterpriseFormulaExecutor('COS', 1, 1, (args) => mathCos(scalar(args, 0))),
        },
        {
          name: 'TAN',
          instance: new GenericEnterpriseFormulaExecutor('TAN', 1, 1, (args) => mathTan(scalar(args, 0))),
        },
        {
          name: 'SQRT',
          instance: new GenericEnterpriseFormulaExecutor('SQRT', 1, 1, (args) => mathSqrt(scalar(args, 0))),
        },
        {
          name: 'EXP',
          instance: new GenericEnterpriseFormulaExecutor('EXP', 1, 1, (args) => mathExp(scalar(args, 0))),
        },
      ];

      const registeredNames: string[] = [];
      const toRegister: BaseFunction[] = [];
      for (const item of customExecutors) {
        if (!this._functionService.hasExecutor(item.name)) {
          toRegister.push(item.instance);
          registeredNames.push(item.name);
        }
      }
      if (toRegister.length > 0) {
        this._functionService.registerExecutors(...toRegister);
        this.disposeWithMe({
          dispose: () => this._functionService?.unregisterExecutors(...registeredNames),
        });
      }
    }

    // Draw rich cell corner indicators & format CNMONEY / diagonal suppressed text / formatCellDisplay
    const bindCellContentInterceptor = () => {
      if (hasCellContentInterceptor) return;
      const svc = resolveSheetInterceptorService();
      if (!svc) return;
      hasCellContentInterceptor = true;
      this.disposeWithMe(
        svc.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
          priority: 20,
          handler: (cell, context, next) => {
            const rawCell = context.rawData;
            const rawVal = cell?.v ?? rawCell?.v;
            const custom = ((rawCell ?? cell)?.custom ?? {}) as Record<string, unknown>;
            const meta = getCellYudaoMeta(rawCell ?? cell);
            const tplMeta = templateService.getTemplateMetadata(context.unitId);
            const fmtHook =
              tplMeta.formatCellDisplay ??
              this._injector.get(ISheetIoService).getAdapter().formatCellDisplay;

            if (!templateService.getDatasetMarkersEnabled() && !fmtHook) {
              return next(cell);
            }

            const implicitExpand = templateService.getImplicitExpand(context.unitId);
            const markers: ICellDataForSheetInterceptor['markers'] = {
              ...(cell?.markers ?? {}),
            };
            let mutated = false;
            let overrideVal = cell?.v;

            if (templateService.getDatasetMarkersEnabled()) {
              if (typeof rawVal === 'string' && hasCellPlaceholder(rawVal)) {
                const isHorizontal = meta?.expand === 'h';
                const isGrouped = meta?.group === true;
                const isParamOnly =
                  !/(\$|#)\{(?!\$?params?\.)/.test(rawVal) &&
                  (rawVal.includes('$param.') || /(\$|#)\{\$?params?\./.test(rawVal));
                const isList =
                  isHorizontal ||
                  isGrouped ||
                  (meta?.expand !== 'none' &&
                    (rawVal.includes('${#') ||
                      rawVal.includes('#{#') ||
                      rawVal.includes('[].') ||
                      meta?.expand === 'v' ||
                      (implicitExpand === 'v' && meta?.expand === undefined && !isParamOnly)));

                markers.tl = {
                  color: isHorizontal
                    ? '#2C53F1'
                    : isGrouped
                      ? '#4E5565'
                      : isList
                        ? '#2C53F1'
                        : '#31363F',
                  size: 6,
                };
                mutated = true;
              } else if (custom.auto === '1' || custom.auto === 1 || custom.auto === true) {
                markers.tl = {
                  color: '#4E5565',
                  size: 5,
                };
                mutated = true;
              }

              if (meta?.fillConfig?.editable) {
                markers.tr = {
                  color: meta.fillConfig.required ? '#DC2626' : '#2C53F1',
                  size: 6,
                };
                mutated = true;
              }

              if (meta?.drillDown) {
                markers.bl = {
                  color: '#2C53F1',
                  size: 6,
                };
                mutated = true;
              }
            }

            // Hide raw text under SVG overlay for diagonal header / sparkline / qrcode / barcode cells
            if (
              meta?.diagonal ||
              meta?.sparkline ||
              (meta?.renderType &&
                (meta.renderType === 'qrcode' || meta.renderType === 'barcode' || meta.renderType === 'image') &&
                typeof rawVal === 'string' &&
                !hasCellPlaceholder(rawVal))
            ) {
              overrideVal = '';
              mutated = true;
            } else if (meta?.renderType === 'cnMoney' && typeof rawVal === 'number') {
              overrideVal = formatCnMoney(rawVal);
              mutated = true;
            } else if (fmtHook && rawVal !== undefined && rawVal !== null) {
              const formatted = fmtHook({
                sheetId: context.subUnitId,
                row: context.row,
                col: context.col,
                cellRef: cellCoordsToA1(context.row, context.col),
                value: rawVal,
                rawCell: (rawCell ?? cell) as Record<string, any> | undefined,
                meta: meta ?? undefined,
              });
              if (formatted !== undefined && formatted !== null) {
                overrideVal = formatted;
                mutated = true;
              }
            }

            if (mutated) {
              return next({
                ...cell,
                v: overrideVal,
                markers,
              });
            }
            return next(cell);
          },
        })
      );
    };
    bindCellContentInterceptor();
    this._sheetInterceptorInitializer = () => {
      bindBeforeCommandInterceptor();
      bindCellContentInterceptor();
    };
  }
}

export interface IUniverSheetsPivotTablePluginConfig {
  maxLimitItemCount?: number;
  autoDateGroup?: boolean;
  dateSystem?: DateSystem;
  notExecuteFormula?: boolean;
}

export interface IUniverSheetsPrintPluginConfig {
  enforceWatermark?: boolean;
}

export interface IUniverSheetsSlicerPluginConfig {
  maxMemberWindowSize?: number;
}

class SheetsSubPluginBase extends Plugin {
  constructor(
    public readonly config: Record<string, unknown> = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverSheetsChartPlugin extends SheetsSubPluginBase {
  static override pluginName = 'UNIVER_SHEETS_CHART_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverSheetsOutlinePlugin extends SheetsSubPluginBase {
  static override pluginName = 'UNIVER_SHEETS_OUTLINE_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverSheetsPivotTablePlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_PIVOT_TABLE_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsPivotTablePluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverSheetsPivotChartPlugin extends SheetsSubPluginBase {
  static override pluginName = 'UNIVER_SHEETS_PIVOT_CHART_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverSheetsPrintPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_PRINT_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsPrintPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverSheetsShapePlugin extends SheetsSubPluginBase {
  static override pluginName = 'UNIVER_SHEETS_SHAPE_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverSheetsSlicerPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_SLICER_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsSlicerPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverSheetSparklinePlugin extends SheetsSubPluginBase {
  static override pluginName = 'UNIVER_SHEET_SPARKLINE_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverRangePreprocessPlugin extends SheetsSubPluginBase {
  static override pluginName = 'UNIVER_RANGE_PREPROCESS_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverFormulaEnginePlugin, UniverSheetsExtPlugin)
export class UniverProFormulaEnginePlugin extends SheetsSubPluginBase {
  static override pluginName = 'UNIVER_PRO_FORMULA_ENGINE_PLUGIN';
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverExchangeClientPlugin extends SheetsSubPluginBase {
  static override pluginName = 'UNIVER_EXCHANGE_CLIENT_PLUGIN';
}

@DependentOn(UniverSheetsExtPlugin)
export class UniverSheetsExchangeClientPlugin extends SheetsSubPluginBase {
  static override pluginName = 'UNIVER_SHEETS_EXCHANGE_CLIENT_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}
