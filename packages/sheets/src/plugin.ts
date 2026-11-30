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
  Optional,
  Plugin,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  BaseFunction,
  type BaseValueObject,
  IFunctionService,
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
  ApplyImportedSheetDataCommand,
  BindSheetCellDatasetCommand,
  DeleteSheetFillRowCommand,
  FillSheetDatasetCommand,
  GenerateSheetPivotCommand,
  InsertSheetFillRowCommand,
  RestoreSheetVersionCommand,
  SaveSheetVersionCommand,
  SetSheetCellMetaCommand,
  ToggleSheetGroupCollapseCommand,
  ToggleSheetTreeNodeCommand,
  UpdateSheetFillTrackingMutation,
} from './commands/sheet-template.command';
import { type ISheetIoAdapter, ISheetIoService, SheetIoService } from './services/sheet-io.service';
import {
  ISheetTemplateService,
  type SheetSnapshotContract,
  SheetTemplateService,
} from './services/sheet-template.service';
import type { ISheetAiCopilotAdapter } from './types/sheet-report';
import { hasCellPlaceholder } from './utils/sheet-dataset-engine';
import { ensureSheetFillBaseline } from './utils/sheet-fill-engine';
import { formatCnMoney, getCellYudaoMeta } from './utils/sheet-pro-analytics';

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

class CnMoneyFormulaFunction extends BaseFunction {
  override minParams = 1;
  override maxParams = 1;

  override calculate(variant: BaseValueObject): BaseValueObject {
    const first = variant?.isArray?.() ? (variant as any).getFirstCell?.() : variant;
    const raw = first?.getValue?.() ?? 0;
    return StringValueObject.create(formatCnMoney(raw as number | string));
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
      ToggleSheetGroupCollapseCommand,
      ToggleSheetTreeNodeCommand,
      UpdateSheetFillTrackingMutation,
      InsertSheetFillRowCommand,
      DeleteSheetFillRowCommand,
      ApplyImportedSheetDataCommand,
      SaveSheetVersionCommand,
      RestoreSheetVersionCommand,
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

    // Register native `=CNMONEY(...)` Chinese RMB uppercase formula executor in Univer Formula Engine
    if (this._functionService && !this._functionService.hasExecutor('CNMONEY')) {
      this._functionService.registerExecutors(new CnMoneyFormulaFunction('CNMONEY'));
      this.disposeWithMe({
        dispose: () => this._functionService?.unregisterExecutors('CNMONEY'),
      });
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
