import { createIdentifier, Disposable, generateRandomId, type IWorkbookData, Tools } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
import type {
  ISheetAiCopilotAdapter,
  ISheetFloatingChart,
  ISheetLoopBlockConfig,
  ISheetPrintConfig,
  ISheetProtectionConfig,
  ISheetTemplateMetadata,
  ISheetVersionSnapshot,
} from '../types/sheet-report';
import { parseA1Range } from '../utils/sheet-dataset-engine';

export type SheetSnapshotContract = 'default' | 'aj';

export interface ISheetProtectionWarningEvent {
  unitId: string;
  message: string;
  timestamp: number;
}

export interface ISheetTemplateService {
  readonly metadataChange$: Observable<string>;
  readonly datasetMarkersEnabled$: Observable<boolean>;
  readonly protectionWarning$: Observable<ISheetProtectionWarningEvent | null>;

  getTemplateMetadata(unitId: string): ISheetTemplateMetadata;
  setTemplateMetadata(unitId: string, metadata: ISheetTemplateMetadata): void;
  patchPrintConfig(unitId: string, patch: Partial<ISheetPrintConfig>): void;

  getSheetProtection(unitId: string): ISheetProtectionConfig | undefined;
  setSheetProtection(unitId: string, config: ISheetProtectionConfig | undefined): void;
  isCellEditable(
    unitId: string,
    row: number,
    col: number,
    subUnitId?: string,
    sheetName?: string
  ): boolean;
  notifyProtectionBlocked(unitId: string, message?: string): void;

  getAiCopilotAdapter(): ISheetAiCopilotAdapter | undefined;
  setAiCopilotAdapter(adapter: ISheetAiCopilotAdapter | undefined): void;

  getCharts(unitId: string): ISheetFloatingChart[];
  addOrUpdateChart(unitId: string, chart: ISheetFloatingChart): void;
  removeChart(unitId: string, chartId: string): void;
  setCharts(unitId: string, charts: ISheetFloatingChart[]): void;

  getLoopBlocks(unitId: string): ISheetLoopBlockConfig[];
  addOrUpdateLoopBlock(unitId: string, block: ISheetLoopBlockConfig): void;
  removeLoopBlock(unitId: string, blockId: string): void;

  getActiveDataset(unitId: string): Record<string, unknown> | undefined;
  setActiveDataset(unitId: string, data: Record<string, unknown> | undefined): void;

  saveVersionSnapshot(
    unitId: string,
    snapshot: IWorkbookData,
    label?: string,
    author?: string
  ): ISheetVersionSnapshot;
  listVersionSnapshots(unitId: string): ISheetVersionSnapshot[];
  getVersionSnapshot(unitId: string, versionId: string): ISheetVersionSnapshot | undefined;
  deleteVersionSnapshot(unitId: string, versionId: string): void;

  getDatasetMarkersEnabled(): boolean;
  setDatasetMarkersEnabled(enabled: boolean): void;

  getSnapshotContract(): SheetSnapshotContract;
  setSnapshotContract(contract: SheetSnapshotContract): void;

  notifyCanvasRefresh(unitId?: string): void;
}

export const ISheetTemplateService = createIdentifier<ISheetTemplateService>(
  'yudao.univer-sheets.template.service'
);

export class SheetTemplateService extends Disposable implements ISheetTemplateService {
  private readonly _metadataChange$ = new BehaviorSubject<string>('');
  private readonly _datasetMarkersEnabled$ = new BehaviorSubject<boolean>(false);
  private readonly _protectionWarning$ = new BehaviorSubject<ISheetProtectionWarningEvent | null>(null);
  private readonly _metadataByUnit = new Map<string, ISheetTemplateMetadata>();
  private readonly _versionsByUnit = new Map<string, ISheetVersionSnapshot[]>();
  private readonly _datasetByUnit = new Map<string, Record<string, unknown>>();
  private _snapshotContract: SheetSnapshotContract = 'default';
  private _aiCopilotAdapter?: ISheetAiCopilotAdapter;

  readonly metadataChange$ = this._metadataChange$.asObservable();
  readonly datasetMarkersEnabled$ = this._datasetMarkersEnabled$.asObservable();
  readonly protectionWarning$ = this._protectionWarning$.asObservable();

  constructor() {
    super();
    this.disposeWithMe({
      dispose: () => {
        this._metadataChange$.complete();
        this._datasetMarkersEnabled$.complete();
        this._protectionWarning$.complete();
      },
    });
  }

  getTemplateMetadata(unitId: string): ISheetTemplateMetadata {
    return this._metadataByUnit.get(unitId) ?? {};
  }

  setTemplateMetadata(unitId: string, metadata: ISheetTemplateMetadata): void {
    this._metadataByUnit.set(unitId, metadata);
    this._metadataChange$.next(`${unitId}:${Date.now()}`);
  }

  patchPrintConfig(unitId: string, patch: Partial<ISheetPrintConfig>): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      printConfig: {
        ...(prev.printConfig ?? {}),
        ...patch,
      },
    });
  }

  getSheetProtection(unitId: string): ISheetProtectionConfig | undefined {
    return this.getTemplateMetadata(unitId).protection;
  }

  setSheetProtection(unitId: string, config: ISheetProtectionConfig | undefined): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      protection: config,
    });
  }

  isCellEditable(
    unitId: string,
    row: number,
    col: number,
    subUnitId?: string,
    sheetName?: string
  ): boolean {
    const prot = this.getSheetProtection(unitId);
    if (!prot || !prot.enabled) return true;

    const rawList = prot.editableRanges ?? [];
    if (rawList.length === 0) {
      return false;
    }

    for (const rawEntry of rawList) {
      const tokens = String(rawEntry ?? '')
        .split(/[,;\s]+/)
        .map((s) => s.trim())
        .filter(Boolean);

      for (const token of tokens) {
        let rangePart = token;
        const bangIdx = token.indexOf('!');
        if (bangIdx > 0) {
          const sheetQual = token.slice(0, bangIdx).replace(/^'|'$/g, '');
          rangePart = token.slice(bangIdx + 1);
          if (
            (subUnitId || sheetName) &&
            sheetQual !== subUnitId &&
            sheetQual !== sheetName
          ) {
            continue;
          }
        }
        const rng = parseA1Range(rangePart);
        if (
          rng &&
          row >= rng.startRow &&
          row <= rng.endRow &&
          col >= rng.startColumn &&
          col <= rng.endColumn
        ) {
          return true;
        }
      }
    }

    return false;
  }

  notifyProtectionBlocked(unitId: string, message?: string): void {
    const prot = this.getSheetProtection(unitId);
    const finalMsg =
      message ||
      prot?.message ||
      '当前区域受工作表锁定保护，仅允许在可编辑区域内修改内容';
    this._protectionWarning$.next({
      unitId,
      message: finalMsg,
      timestamp: Date.now(),
    });
  }

  getAiCopilotAdapter(): ISheetAiCopilotAdapter | undefined {
    return this._aiCopilotAdapter;
  }

  setAiCopilotAdapter(adapter: ISheetAiCopilotAdapter | undefined): void {
    this._aiCopilotAdapter = adapter;
  }

  getCharts(unitId: string): ISheetFloatingChart[] {
    return this.getTemplateMetadata(unitId).charts ?? [];
  }

  setCharts(unitId: string, charts: ISheetFloatingChart[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      charts,
    });
  }

  addOrUpdateChart(unitId: string, chart: ISheetFloatingChart): void {
    const cur = [...this.getCharts(unitId)];
    const idx = cur.findIndex((c) => c.id === chart.id);
    if (idx >= 0) cur[idx] = chart;
    else cur.push(chart);
    this.setCharts(unitId, cur);
  }

  removeChart(unitId: string, chartId: string): void {
    this.setCharts(
      unitId,
      this.getCharts(unitId).filter((c) => c.id !== chartId)
    );
  }

  getLoopBlocks(unitId: string): ISheetLoopBlockConfig[] {
    return this.getTemplateMetadata(unitId).loopBlocks ?? [];
  }

  addOrUpdateLoopBlock(unitId: string, block: ISheetLoopBlockConfig): void {
    const prev = this.getTemplateMetadata(unitId);
    const cur = [...(prev.loopBlocks ?? [])];
    const idx = cur.findIndex((b) => b.id === block.id);
    if (idx >= 0) cur[idx] = block;
    else cur.push(block);
    this.setTemplateMetadata(unitId, { ...prev, loopBlocks: cur });
  }

  removeLoopBlock(unitId: string, blockId: string): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      loopBlocks: (prev.loopBlocks ?? []).filter((b) => b.id !== blockId),
    });
  }

  getActiveDataset(unitId: string): Record<string, unknown> | undefined {
    return this._datasetByUnit.get(unitId) ?? this.getTemplateMetadata(unitId).sampleData;
  }

  setActiveDataset(unitId: string, data: Record<string, unknown> | undefined): void {
    if (data) {
      this._datasetByUnit.set(unitId, data);
    } else {
      this._datasetByUnit.delete(unitId);
    }
  }

  saveVersionSnapshot(
    unitId: string,
    snapshot: IWorkbookData,
    label?: string,
    author = '当前设计员'
  ): ISheetVersionSnapshot {
    const list = [...(this._versionsByUnit.get(unitId) ?? [])];
    const sheetCount = Object.keys(snapshot.sheets ?? {}).length;
    let nonEmptyCells = 0;
    for (const sh of Object.values(snapshot.sheets ?? {})) {
      for (const rowObj of Object.values(sh?.cellData ?? {})) {
        for (const cell of Object.values((rowObj ?? {}) as Record<string, any>)) {
          if (cell?.v != null && String(cell.v) !== '') nonEmptyCells++;
        }
      }
    }
    const entry: ISheetVersionSnapshot = {
      id: `ver_${generateRandomId(6)}`,
      unitId,
      label: label?.trim() || `里程碑 V${list.length + 1}`,
      author,
      createdAt: new Date().toISOString(),
      summary: `${sheetCount} 张工作表 · ${nonEmptyCells} 个非空单元格`,
      snapshot: Tools.deepClone(snapshot),
    };
    list.unshift(entry);
    this._versionsByUnit.set(unitId, list.slice(0, 30));
    this._metadataChange$.next(`${unitId}:ver:${Date.now()}`);
    return entry;
  }

  listVersionSnapshots(unitId: string): ISheetVersionSnapshot[] {
    return this._versionsByUnit.get(unitId) ?? [];
  }

  getVersionSnapshot(unitId: string, versionId: string): ISheetVersionSnapshot | undefined {
    return (this._versionsByUnit.get(unitId) ?? []).find((v) => v.id === versionId);
  }

  deleteVersionSnapshot(unitId: string, versionId: string): void {
    const next = (this._versionsByUnit.get(unitId) ?? []).filter((v) => v.id !== versionId);
    this._versionsByUnit.set(unitId, next);
    this._metadataChange$.next(`${unitId}:ver:${Date.now()}`);
  }

  getDatasetMarkersEnabled(): boolean {
    return this._datasetMarkersEnabled$.getValue();
  }

  setDatasetMarkersEnabled(enabled: boolean): void {
    if (this._datasetMarkersEnabled$.getValue() !== enabled) {
      this._datasetMarkersEnabled$.next(enabled);
    }
  }

  getSnapshotContract(): SheetSnapshotContract {
    return this._snapshotContract;
  }

  setSnapshotContract(contract: SheetSnapshotContract): void {
    this._snapshotContract = contract;
  }

  notifyCanvasRefresh(unitId = 'active'): void {
    this._metadataChange$.next(`${unitId}:${Date.now()}`);
  }
}
