import {
  CanceledError,
  type Dependency,
  type ICellDataForSheetInterceptor,
  type ICommandInfo,
  ICommandService,
  Inject,
  Injector,
  type IRange,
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
  RemoveSheetFilterViewCommand,
  RemoveSheetShapeCommand,
  RemoveSheetSlicerCommand,
  RemoveSheetTimelineCommand,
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
  UpdateSheetFillTrackingMutation,
  UpdateSheetRowColHiddenMutation,
  UpdateSheetTemplateMetadataMutation,
} from './commands/sheet-template.command';
import { type ISheetIoAdapter, ISheetIoService, SheetIoService } from './services/sheet-io.service';
import {
  ISheetTemplateService,
  type SheetSnapshotContract,
  SheetTemplateService,
} from './services/sheet-template.service';
import type { ISheetAiCopilotAdapter } from './types/sheet-report';
import {
  a1ToCellCoords,
  computeDatasetAggregation,
  hasCellPlaceholder,
} from './utils/sheet-dataset-engine';
import { ensureSheetFillBaseline } from './utils/sheet-fill-engine';
import {
  computeWeekOfYear,
  evaluateJsonPath,
  formatChineseNumeral,
  formatReportDate,
  formatReportNumber,
  getReportListElement,
  isReportParamEmpty,
  orderReportList,
  resolveReportParam,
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

export interface IUniverSheetsExtConfig {
  /** Optional pluggable frontend/backend XLSX, CSV, HTML, PDF, DrillDown & Fill IO adapter */
  io?: ISheetIoAdapter;
  /** Optional pluggable AI Copilot formula & report template generator */
  aiCopilot?: ISheetAiCopilotAdapter;
  /**
   * Snapshot custom metadata contract:
   * - `'default'`: full `cell.custom.yudaoMeta` + top-level sync
   * - `'aj'`: strict AJ-Report compatibility (`expand`, `group: '1'|'0'`, `hideIf`, `auto: '1'|'0'`, never writes `yudaoMeta`)
   */
  snapshotContract?: SheetSnapshotContract;
  /** Enable cell corner markers directly on core plugin startup (helpful when mounting without `@yudao/univer-sheets-ui`) */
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
  override maxParams = 1;

  override calculate(variant: BaseValueObject): BaseValueObject {
    const first = unwrapFirstCell(variant);
    const raw = first?.getValue?.() ?? 0;
    return StringValueObject.create(formatCnMoney(raw as number | string));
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
  static override packageName = '@yudao/univer-sheets';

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

    for (const rng of targetRanges) {
      for (let r = rng.startRow; r <= rng.endRow; r++) {
        for (let c = rng.startColumn; c <= rng.endColumn; c++) {
          if (!templateService.isCellEditable(unitId, r, c, subUnitId, sheetName)) {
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
    ];
    dependencies.forEach((dep) => this._injector.add(dep));

    if (this._config.io) {
      this._injector.get(ISheetIoService).setAdapter(this._config.io);
    }

    const templateService = this._injector.get(ISheetTemplateService);
    if (this._config.aiCopilot) {
      templateService.setAiCopilotAdapter(this._config.aiCopilot);
    }
    if (this._config.snapshotContract) {
      templateService.setSnapshotContract(this._config.snapshotContract);
    }
    if (typeof this._config.datasetMarkers === 'boolean') {
      templateService.setDatasetMarkersEnabled(this._config.datasetMarkers);
    }

    const focusSub = this._univerInstanceService
      .getCurrentTypeOfUnit$<Workbook>(UniverInstanceType.UNIVER_SHEET)
      .subscribe((unit) => {
        if (!unit) return;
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
      InsertSheetFillRowCommand,
      DeleteSheetFillRowCommand,
      ApplyImportedSheetDataCommand,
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

    if (this._sheetInterceptorService) {
      this.disposeWithMe(
        this._sheetInterceptorService.interceptBeforeCommand({
          priority: 100,
          performCheck: async (info) =>
            this._checkCommandAllowedByProtection(info, templateService),
        })
      );
    }

    // Register native enterprise report formula executors (`CNMONEY`, `SEQ`, `CASE`, `DBSUM`, `DBAVG`, `DBMAX`, `DBMIN`, `DBCOUNT`)
    if (this._functionService) {
      const resolveDatasetForUnit = (uId?: Nullable<string>) => {
        const targetId =
          uId ||
          this._univerInstanceService
            .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
            ?.getUnitId();
        return targetId ? templateService.getActiveDataset(targetId) : undefined;
      };

      const customExecutors: Array<{ name: string; instance: BaseFunction }> = [
        { name: 'CNMONEY', instance: new CnMoneyFormulaFunction('CNMONEY') },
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
            computeMomGrowth(unwrapFirstCell(args[0])?.getValue?.(), unwrapFirstCell(args[1])?.getValue?.())
          ),
        },
        {
          name: 'YOY',
          instance: new GenericEnterpriseFormulaExecutor('YOY', 2, 2, (args) =>
            computeYoyGrowth(unwrapFirstCell(args[0])?.getValue?.(), unwrapFirstCell(args[1])?.getValue?.())
          ),
        },
        {
          name: 'RATIO',
          instance: new GenericEnterpriseFormulaExecutor('RATIO', 2, 2, (args) => {
            const v = unwrapFirstCell(args[0])?.getValue?.();
            const vals = extractVariantValues(args[1]);
            return computeShareRatio(v, vals.length > 1 ? vals : vals[0]);
          }),
        },
        {
          name: 'NVL',
          instance: new GenericEnterpriseFormulaExecutor('NVL', 2, 2, (args) =>
            evaluateNvl(unwrapFirstCell(args[0])?.getValue?.(), unwrapFirstCell(args[1])?.getValue?.())
          ),
        },
        {
          name: 'INTVAL',
          instance: new GenericEnterpriseFormulaExecutor('INTVAL', 1, 1, (args) =>
            evaluateIntVal(unwrapFirstCell(args[0])?.getValue?.())
          ),
        },
        {
          name: 'STRVAL',
          instance: new GenericEnterpriseFormulaExecutor('STRVAL', 1, 1, (args) =>
            evaluateStrVal(unwrapFirstCell(args[0])?.getValue?.())
          ),
        },
        {
          name: 'JSON',
          instance: new GenericEnterpriseFormulaExecutor('JSON', 2, 2, (args) =>
            evaluateJsonPath(
              unwrapFirstCell(args[0])?.getValue?.(),
              String(unwrapFirstCell(args[1])?.getValue?.() ?? '')
            )
          ),
        },
        {
          name: 'FORMATDATE',
          instance: new GenericEnterpriseFormulaExecutor('FORMATDATE', 1, 2, (args) =>
            formatReportDate(
              unwrapFirstCell(args[0])?.getValue?.(),
              args[1] ? String(unwrapFirstCell(args[1])?.getValue?.() ?? 'yyyy-MM-dd') : 'yyyy-MM-dd'
            )
          ),
        },
        {
          name: 'FORMATNUMBER',
          instance: new GenericEnterpriseFormulaExecutor('FORMATNUMBER', 1, 2, (args) =>
            formatReportNumber(
              unwrapFirstCell(args[0])?.getValue?.(),
              args[1] ? String(unwrapFirstCell(args[1])?.getValue?.() ?? '#,##0.00') : '#,##0.00'
            )
          ),
        },
        {
          name: 'CHN',
          instance: new GenericEnterpriseFormulaExecutor('CHN', 1, 1, (args) =>
            formatChineseNumeral(unwrapFirstCell(args[0])?.getValue?.())
          ),
        },
        {
          name: 'ORDER',
          instance: new GenericEnterpriseFormulaExecutor('ORDER', 1, 2, (args) => {
            const vals = extractVariantValues(args[0]);
            return orderReportList(
              vals.length > 1 ? vals : vals[0],
              args[1] ? unwrapFirstCell(args[1])?.getValue?.() : 'asc'
            );
          }),
        },
        {
          name: 'GET',
          instance: new GenericEnterpriseFormulaExecutor('GET', 2, 2, (args) => {
            const vals = extractVariantValues(args[0]);
            return getReportListElement(
              vals.length > 1 ? vals : vals[0],
              unwrapFirstCell(args[1])?.getValue?.() ?? 0
            );
          }),
        },
        {
          name: 'PARAM',
          instance: new GenericEnterpriseFormulaExecutor('PARAM', 1, 1, (args, uId) =>
            resolveReportParam(
              resolveDatasetForUnit(uId),
              String(unwrapFirstCell(args[0])?.getValue?.() ?? '')
            )
          ),
        },
        {
          name: 'PARAMEMPTY',
          instance: new GenericEnterpriseFormulaExecutor('PARAMEMPTY', 1, 1, (args, uId) =>
            isReportParamEmpty(
              resolveDatasetForUnit(uId),
              String(unwrapFirstCell(args[0])?.getValue?.() ?? '')
            )
          ),
        },
        {
          name: 'WEEK',
          instance: new GenericEnterpriseFormulaExecutor('WEEK', 1, 2, (args) =>
            computeWeekOfYear(
              unwrapFirstCell(args[0])?.getValue?.(),
              args[1] ? Number(unwrapFirstCell(args[1])?.getValue?.() ?? 2) : 2
            )
          ),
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

    // Draw rich cell corner indicators & format CNMONEY / diagonal suppressed text
    if (this._sheetInterceptorService) {
      this.disposeWithMe(
        this._sheetInterceptorService.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
          priority: 20,
          handler: (cell, context, next) => {
            if (!templateService.getDatasetMarkersEnabled()) {
              return next(cell);
            }
            const rawCell = context.rawData;
            const rawVal = cell?.v ?? rawCell?.v;
            const custom = ((rawCell ?? cell)?.custom ?? {}) as Record<string, unknown>;
            const meta = getCellYudaoMeta(rawCell ?? cell);
            const isAjContract = templateService.getSnapshotContract() === 'aj';

            const markers: ICellDataForSheetInterceptor['markers'] = {
              ...(cell?.markers ?? {}),
            };
            let mutated = false;
            let overrideVal = cell?.v;

            if (typeof rawVal === 'string' && hasCellPlaceholder(rawVal)) {
              const isHorizontal = meta?.expand === 'h';
              const isGrouped = meta?.group === true;
              const isList =
                isHorizontal ||
                isGrouped ||
                rawVal.includes('${#') ||
                rawVal.includes('#{#') ||
                rawVal.includes('[].') ||
                meta?.expand === 'v' ||
                (isAjContract && rawVal.includes('#{') && meta?.expand !== 'none');

              markers.tl = {
                color: isHorizontal
                  ? '#8b5cf6'
                  : isGrouped
                    ? '#d97706'
                    : isList
                      ? '#274fee'
                      : '#10b981',
                size: 6,
              };
              mutated = true;
            } else if (custom.auto === '1' || custom.auto === 1 || custom.auto === true) {
              // AJ static cell with `auto: '1'` (auto-follow neighbor expansion)
              markers.tl = {
                color: '#0d9488',
                size: 5,
              };
              mutated = true;
            }

            if (meta?.fillConfig?.editable) {
              markers.tr = {
                color: meta.fillConfig.required ? '#ef4444' : '#f59e0b',
                size: 6,
              };
              mutated = true;
            }

            if (meta?.drillDown) {
              markers.bl = {
                color: '#0ea5e9',
                size: 6,
              };
              mutated = true;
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
    }
  }
}
