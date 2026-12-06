import {
  type DocumentDataModel,
  ICommandService,
  Injector,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import {
  type DocExternalSheetData,
  type DocExternalUnitsMap,
  evaluateLiveDocFormula,
  type IDocFormulaExternalContext,
  type IDocInlineFormula,
  listDocInlineFormulas,
  RemoveDocLiveFormulaCommand,
  UpdateDocLiveFormulaCommand,
} from '@yudaocode/univer-docs';

export function mergeLiveUniverSheetsIntoExternalContext(
  injector: Injector,
  externalContext?: IDocFormulaExternalContext | Record<string, unknown>
): IDocFormulaExternalContext {
  const autoUnits: DocExternalUnitsMap = {};
  try {
    const instService = injector.get(IUniverInstanceService);
    const allUnits =
      (instService as unknown as { getAllUnitsForType?: (t: number) => any[] }).getAllUnitsForType?.(
        UniverInstanceType.UNIVER_SHEET
      ) ?? [];
    for (const wb of allUnits) {
      const snap = wb?.getSnapshot?.();
      if (!snap || typeof snap !== 'object') continue;
      const unitId = String(wb.getUnitId?.() || snap.id || '');
      const wbName = String(snap.name || '');
      const sheetMap: Record<string, DocExternalSheetData> = {};
      for (const [, sh] of Object.entries((snap.sheets ?? {}) as Record<string, any>)) {
        if (!sh || typeof sh !== 'object') continue;
        const shName = String(sh.name || sh.id || '');
        if (shName && sh.cellData) {
          sheetMap[shName] = sh.cellData as DocExternalSheetData;
        }
        if (sh.id && sh.cellData) {
          sheetMap[String(sh.id)] = sh.cellData as DocExternalSheetData;
        }
      }
      if (unitId) autoUnits[unitId] = sheetMap;
      if (wbName && !(wbName in autoUnits)) autoUnits[wbName] = sheetMap;
    }
  } catch {
    // Headless or doc-only instance without sheet units
  }

  if (!externalContext) {
    return Object.keys(autoUnits).length > 0 ? { externalUnits: autoUnits } : {};
  }

  const explicitExt =
    externalContext.externalUnits && typeof externalContext.externalUnits === 'object'
      ? (externalContext.externalUnits as DocExternalUnitsMap)
      : {};

  return {
    ...externalContext,
    externalUnits: {
      ...autoUnits,
      ...explicitExt,
    },
  };
}

export class FDocumentFormula {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _injector: Injector,
    private readonly _commandService: ICommandService
  ) {}

  private _resolveEntry(): IDocInlineFormula | undefined {
    return listDocInlineFormulas(this._docModel.getSnapshot()).find((f) => f.id === this._id);
  }

  getId(): string {
    return this._id;
  }

  getExpression(): string {
    return this._resolveEntry()?.formula ?? '';
  }

  getValue(): number | string | boolean | null {
    const entry = this._resolveEntry();
    if (!entry) return null;
    if (entry.rawValue !== undefined) {
      return entry.rawValue;
    }
    const evaluated = evaluateLiveDocFormula(
      this._docModel.getSnapshot(),
      entry.formula,
      mergeLiveUniverSheetsIntoExternalContext(this._injector)
    );
    return evaluated.rawValue;
  }

  getDisplayText(): string {
    return this._resolveEntry()?.value ?? '';
  }

  setExpression(
    expression: string,
    externalContext?: IDocFormulaExternalContext | Record<string, unknown>
  ): this {
    const mergedCtx = mergeLiveUniverSheetsIntoExternalContext(this._injector, externalContext);
    this._commandService.syncExecuteCommand(UpdateDocLiveFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      expression,
      externalContext: mergedCtx,
    });
    return this;
  }

  recalculate(
    externalContext?: IDocFormulaExternalContext | Record<string, unknown>
  ): this {
    const mergedCtx = mergeLiveUniverSheetsIntoExternalContext(this._injector, externalContext);
    this._commandService.syncExecuteCommand(UpdateDocLiveFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      externalContext: mergedCtx,
    });
    return this;
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocLiveFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}
