import {
  type DocumentDataModel,
  ICommandService,
  Injector,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import {
  type DocExternalSheetData,
  type DocExternalUnitsMap,
  evaluateLiveDocFormula,
  formatLiveFormulaDisplay,
  type IDocFormulaExternalContext,
  type IDocInlineFormula,
  listDocInlineFormulas,
  readDocTemplateMetadataFromSnapshot,
  RemoveDocLiveFormulaCommand,
  ReplaceDocUnitSnapshotCommand,
  spliceDocumentBodySpan,
  UpdateDocLiveFormulaCommand,
  writeDocTemplateMetadataToSnapshot,
} from '@yudaocode/univer-docs';

export interface IDocFormulaExternalReference {
  qualifier: string;
  sourceUnitId: string;
  sourceUnitType?: UniverInstanceType | number;
}

export interface IDocFormulaNumberFormat {
  pattern: string;
}

export interface IDocFormulaConfig {
  formula: string;
  numberFormat?: IDocFormulaNumberFormat;
  externalReferences?: IDocFormulaExternalReference[];
  lastValue?: number | string | boolean | null;
}

export interface IDocFormulaRange {
  startOffset: number;
  endOffset: number;
  segmentId: string;
}

export interface IDocFormulaResult {
  value: number | string | boolean | null;
  text: string;
  displayText: string;
  source: 'calculated' | 'persisted';
  stale: boolean;
}

export interface IDocFormulaInfo {
  rangeId: string;
  formula: string;
  range: IDocFormulaRange;
  config: IDocFormulaConfig;
  result: IDocFormulaResult;
}

export type IDocFormulaDescription = IDocFormulaInfo;

export interface IDocFormulaCreateFacadeOptions {
  id?: string;
  numberFormat?: IDocFormulaNumberFormat;
  externalReferences?: IDocFormulaExternalReference[];
  externalContext?: IDocFormulaExternalContext | Record<string, unknown>;
}

export interface IDocFormulaInsertFacadeOptions extends IDocFormulaCreateFacadeOptions {
  formula: string;
  startOffset: number;
  endOffset?: number;
}

export interface IDocFormulaUpdateFacadeOptions {
  formula: string;
  numberFormat?: IDocFormulaNumberFormat;
  externalReferences?: IDocFormulaExternalReference[];
  externalContext?: IDocFormulaExternalContext | Record<string, unknown>;
}

export type IDocFormulaUpdateOptions = IDocFormulaUpdateFacadeOptions;

export function mergeLiveUniverSheetsIntoExternalContext(
  injector: Injector,
  externalContext?: IDocFormulaExternalContext | Record<string, unknown>,
  externalReferences?: IDocFormulaExternalReference[]
): IDocFormulaExternalContext {
  const autoUnits: DocExternalUnitsMap = {};
  try {
    const instService = injector.get(IUniverInstanceService);
    const allUnits =
      (
        instService as unknown as { getAllUnitsForType?: (t: number) => any[] }
      ).getAllUnitsForType?.(UniverInstanceType.UNIVER_SHEET) ?? [];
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

    if (Array.isArray(externalReferences)) {
      for (const ref of externalReferences) {
        if (ref.qualifier && ref.sourceUnitId && autoUnits[ref.sourceUnitId]) {
          autoUnits[ref.qualifier] = autoUnits[ref.sourceUnitId];
        }
      }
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

  private _resolveRangeEntry() {
    const body = this._docModel.getSnapshot().body;
    return (body?.customRanges ?? []).find(
      (r) => r.rangeId === this._id && (r.properties as any)?.yudaoBlockKind === 'inlineFormula'
    );
  }

  getId(): string {
    return this._id;
  }

  getExpression(): string {
    return this._resolveEntry()?.formula ?? '';
  }

  getFormula(): string {
    return this.getExpression();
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

  getRange(): IDocFormulaRange | null {
    const cr = this._resolveRangeEntry();
    if (!cr) return null;
    return {
      startOffset: cr.startIndex,
      endOffset: cr.endIndex + 1,
      segmentId: '',
    };
  }

  getConfig(): IDocFormulaConfig | null {
    const entry = this._resolveEntry();
    const cr = this._resolveRangeEntry();
    if (!entry || !cr) return null;
    const rawProps = (cr.properties ?? {}) as Record<string, any>;
    const pattern =
      rawProps.numberFormatPattern ??
      entry.numberFormat ??
      (rawProps.spec?.numberFormat as string | undefined);
    const extRefs = Array.isArray(rawProps.externalReferences)
      ? (Tools.deepClone(rawProps.externalReferences) as IDocFormulaExternalReference[])
      : undefined;
    return {
      formula: entry.formula,
      ...(pattern ? { numberFormat: { pattern: String(pattern) } } : {}),
      ...(extRefs ? { externalReferences: extRefs } : {}),
      lastValue: entry.rawValue ?? entry.value ?? null,
    };
  }

  getResult(): IDocFormulaResult | null {
    const entry = this._resolveEntry();
    const cr = this._resolveRangeEntry();
    if (!entry || !cr) return null;
    const val = this.getValue();
    const text = entry.value ?? String(val ?? '');
    return {
      value: val,
      text,
      displayText: text,
      source: 'calculated',
      stale: false,
    };
  }

  describe(): IDocFormulaInfo | null {
    const range = this.getRange();
    const config = this.getConfig();
    const result = this.getResult();
    if (!range || !config || !result) return null;
    return {
      rangeId: this._id,
      formula: config.formula,
      range,
      config,
      result,
    };
  }

  setNumberFormat(numberFormat?: { pattern: string }): boolean {
    const entry = this._resolveEntry();
    const cr = this._resolveRangeEntry();
    if (!entry || !cr) return false;
    const snap = Tools.deepClone(this._docModel.getSnapshot());
    if (snap.disabled || !snap.body) return false;

    const pattern = numberFormat?.pattern;
    const extRefs = (cr.properties as any)?.externalReferences as
      | IDocFormulaExternalReference[]
      | undefined;
    const mergedCtx = mergeLiveUniverSheetsIntoExternalContext(this._injector, undefined, extRefs);
    const evaluated = evaluateLiveDocFormula(snap, entry.formula, mergedCtx);
    const nextText = formatLiveFormulaDisplay(evaluated.rawValue, evaluated.evaluatedString, {
      format: entry.format,
      decimals: entry.decimals,
      numberFormat: pattern,
    });

    const updatedEntry: IDocInlineFormula = {
      ...entry,
      numberFormat: pattern,
      rawValue: evaluated.rawValue,
      value: nextText,
      startIndex: cr.startIndex,
      endIndex: cr.startIndex + Math.max(0, nextText.length - 1),
    };

    snap.body = spliceDocumentBodySpan(snap.body, cr.startIndex, cr.endIndex, nextText, {
      targetRangeId: this._id,
      updatedRangeProperties: {
        ...(cr.properties ?? {}),
        yudaoBlockKind: 'inlineFormula',
        numberFormatPattern: pattern,
        spec: Tools.deepClone(updatedEntry),
      },
      textStyle: {
        cl: { rgb: '#2C53F1' },
        bg: { rgb: '#F3F5FF' },
        bl: 1,
      },
    });

    const meta = readDocTemplateMetadataFromSnapshot(snap);
    writeDocTemplateMetadataToSnapshot(snap, {
      ...meta,
      inlineFormulas: {
        ...(meta.inlineFormulas ?? {}),
        [this._id]: updatedEntry,
      },
    });

    return this._commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId: this._docModel.getUnitId(),
      snapshot: snap,
    });
  }

  update(options: IDocFormulaUpdateFacadeOptions): boolean {
    if (!options?.formula?.trim()) return false;
    const cr = this._resolveRangeEntry();
    if (!cr) return false;
    const normalized = options.formula.trim().startsWith('=')
      ? options.formula.trim()
      : `=${options.formula.trim()}`;
    const mergedCtx = mergeLiveUniverSheetsIntoExternalContext(
      this._injector,
      options.externalContext,
      options.externalReferences
    );
    const ok = this._commandService.syncExecuteCommand(UpdateDocLiveFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      expression: normalized,
      numberFormat: options.numberFormat?.pattern,
      externalContext: mergedCtx,
    });
    if (!ok) return false;

    if (options.externalReferences !== undefined || options.numberFormat !== undefined) {
      const liveRange = this._resolveRangeEntry();
      if (liveRange) {
        liveRange.properties = {
          ...(liveRange.properties ?? {}),
          ...(options.externalReferences
            ? { externalReferences: Tools.deepClone(options.externalReferences) }
            : {}),
          ...(options.numberFormat
            ? { numberFormatPattern: options.numberFormat.pattern }
            : {}),
        };
      }
      if (options.numberFormat) {
        this.setNumberFormat(options.numberFormat);
      }
    }
    return true;
  }

  replaceWithText(text: string): boolean {
    const cr = this._resolveRangeEntry();
    if (!cr) return false;
    const snap = Tools.deepClone(this._docModel.getSnapshot());
    if (snap.disabled || !snap.body) return false;

    const safeText = String(text ?? '').replace(/[\r\n]/g, ' ');
    const nextBody = spliceDocumentBodySpan(snap.body, cr.startIndex, cr.endIndex, safeText);
    nextBody.customRanges = (nextBody.customRanges ?? []).filter((r) => r.rangeId !== this._id);
    snap.body = nextBody;

    const meta = readDocTemplateMetadataFromSnapshot(snap);
    if (meta.inlineFormulas && this._id in meta.inlineFormulas) {
      const nextMap = { ...meta.inlineFormulas };
      delete nextMap[this._id];
      writeDocTemplateMetadataToSnapshot(snap, {
        ...meta,
        inlineFormulas: nextMap,
      });
    }

    return this._commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId: this._docModel.getUnitId(),
      snapshot: snap,
    });
  }

  convertToText(): boolean {
    const display = this.getDisplayText();
    if (!this._resolveRangeEntry()) return false;
    return this.replaceWithText(display);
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

  remove(): boolean {
    if (!this._resolveRangeEntry() && !this._resolveEntry()) return false;
    return this._commandService.syncExecuteCommand(RemoveDocLiveFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }

  delete(): boolean {
    return this.remove();
  }
}
