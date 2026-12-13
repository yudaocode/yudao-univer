import {
  createIdentifier,
  Disposable,
  type DocumentDataModel,
  generateRandomId,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import {
  type DocWorkMode,
  type IDocBuildingBlockEntry,
  type IDocBuildingBlockSpec,
  type IDocContentChangeEvent,
  type IDocControlChangeEvent,
  type IDocControlValueChangeEvent,
  type IDocTableRowLoopConfig,
  type IDocTemplateMetadata,
  type IDocVersionSnapshot,
  YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE,
} from '../types/doc-sdt';
import {
  listDocSdtControls,
  readDocTemplateMetadataFromSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';

export interface IDocSdtService {
  readonly activeControlId$: Observable<string | null>;
  readonly metadataChange$: Observable<string>;
  readonly modeChange$: Observable<{ unitId: string; mode: DocWorkMode }>;
  readonly activeRoleChange$: Observable<{ unitId: string; role: string | undefined }>;
  readonly versionsChange$: Observable<string>;
  readonly controlChange$: Observable<IDocControlChangeEvent>;
  readonly controlValueChange$: Observable<IDocControlValueChangeEvent>;
  readonly contentChange$: Observable<IDocContentChangeEvent>;

  getActiveControlId(): string | null;
  setActiveControlId(controlId: string | null): void;
  bumpRevision(unitId?: string): void;
  emitControlValueChange(ev: IDocControlValueChangeEvent): void;
  emitContentChange(unitId?: string): void;

  getTemplateMetadata(unitId: string): IDocTemplateMetadata;
  setTemplateMetadata(unitId: string, metadata: IDocTemplateMetadata): void;
  setTableRowLoop(unitId: string, config: IDocTableRowLoopConfig | null, tableId?: string, rowIndex?: number): void;

  getDefaultMode(): DocWorkMode;
  setDefaultMode(mode: DocWorkMode): void;
  getDocMode(unitId?: string): DocWorkMode;
  setDocMode(unitId: string, mode: DocWorkMode): void;

  getActiveRole(unitId?: string): string | undefined;
  setActiveRole(unitId: string, role?: string): void;

  saveVersionSnapshot(unitId: string, label?: string): IDocVersionSnapshot | null;
  listVersionSnapshots(unitId: string): IDocVersionSnapshot[];
  getVersionSnapshot(unitId: string, versionId: string): IDocVersionSnapshot | null;

  saveBuildingBlock(unitId: string, spec: IDocBuildingBlockSpec): IDocBuildingBlockEntry;
  getBuildingBlocks(unitId?: string): IDocBuildingBlockEntry[];
  removeBuildingBlock(unitId: string, blockId: string): boolean;
}

export const IDocSdtService = createIdentifier<IDocSdtService>('yudao.univer-docs.sdt.service');

export class DocSdtService extends Disposable implements IDocSdtService {
  private readonly _activeControlId$ = new BehaviorSubject<string | null>(null);
  private readonly _metadataChange$ = new BehaviorSubject<string>('');
  private readonly _modeChange$ = new Subject<{ unitId: string; mode: DocWorkMode }>();
  private readonly _activeRoleChange$ = new Subject<{ unitId: string; role: string | undefined }>();
  private readonly _versionsChange$ = new BehaviorSubject<string>('');
  private readonly _controlChange$ = new Subject<IDocControlChangeEvent>();
  private readonly _controlValueChange$ = new Subject<IDocControlValueChangeEvent>();
  private readonly _contentChange$ = new Subject<IDocContentChangeEvent>();
  private readonly _metadataByUnit = new Map<string, IDocTemplateMetadata>();
  private readonly _modeByUnit = new Map<string, DocWorkMode>();
  private readonly _versionsByUnit = new Map<string, IDocVersionSnapshot[]>();
  private readonly _buildingBlocks = new Map<string, IDocBuildingBlockEntry>();
  private _defaultMode: DocWorkMode = 'design';

  readonly activeControlId$ = this._activeControlId$.asObservable();
  readonly metadataChange$ = this._metadataChange$.asObservable();
  readonly modeChange$ = this._modeChange$.asObservable();
  readonly activeRoleChange$ = this._activeRoleChange$.asObservable();
  readonly versionsChange$ = this._versionsChange$.asObservable();
  readonly controlChange$ = this._controlChange$.asObservable();
  readonly controlValueChange$ = this._controlValueChange$.asObservable();
  readonly contentChange$ = this._contentChange$.asObservable();

  constructor(@IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService) {
    super();
    this.disposeWithMe({
      dispose: () => {
        this._activeControlId$.complete();
        this._metadataChange$.complete();
        this._modeChange$.complete();
        this._activeRoleChange$.complete();
        this._versionsChange$.complete();
        this._controlChange$.complete();
        this._controlValueChange$.complete();
        this._contentChange$.complete();
      },
    });
  }

  getActiveControlId(): string | null {
    return this._activeControlId$.getValue();
  }

  setActiveControlId(controlId: string | null): void {
    const previousControlId = this._activeControlId$.getValue();
    if (previousControlId !== controlId) {
      this._activeControlId$.next(controlId);
      const docModel = this._getDocModel();
      const unitId = docModel?.getUnitId() || 'doc';
      const control =
        controlId && docModel
          ? listDocSdtControls(docModel.getSnapshot()).find((c) => c.id === controlId) ?? null
          : null;
      this._controlChange$.next({
        unitId,
        controlId,
        previousControlId,
        control,
      });
    }
  }

  bumpRevision(unitId?: string): void {
    const resolvedUnit = unitId || this._getDocModel()?.getUnitId() || 'doc';
    this._metadataChange$.next(`${resolvedUnit}:${Date.now()}`);
  }

  emitControlValueChange(ev: IDocControlValueChangeEvent): void {
    this._controlValueChange$.next(ev);
  }

  emitContentChange(unitId?: string): void {
    const docModel = this._getDocModel(unitId);
    if (!docModel) return;
    this._contentChange$.next({
      unitId: docModel.getUnitId(),
      snapshot: docModel.getSnapshot(),
    });
  }

  private _getDocModel(unitId?: string): DocumentDataModel | null {
    if (unitId) {
      return this._univerInstanceService.getUnit<DocumentDataModel>(unitId, UniverInstanceType.UNIVER_DOC) ?? null;
    }
    return this._univerInstanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC) ?? null;
  }

  getTemplateMetadata(unitId: string): IDocTemplateMetadata {
    const cached = this._metadataByUnit.get(unitId);
    const docModel = this._getDocModel(unitId);
    const fromSnap = docModel ? readDocTemplateMetadataFromSnapshot(docModel.getSnapshot()) : {};
    if (!cached) return fromSnap;
    return {
      ...fromSnap,
      ...cached,
      tableRowLoops: {
        ...(fromSnap.tableRowLoops ?? {}),
        ...(cached.tableRowLoops ?? {}),
      },
      ...(fromSnap.medicalFormulas || cached.medicalFormulas
        ? {
            medicalFormulas: {
              ...(fromSnap.medicalFormulas ?? {}),
              ...(cached.medicalFormulas ?? {}),
            },
          }
        : {}),
      ...(fromSnap.barcodeBlocks || cached.barcodeBlocks
        ? {
            barcodeBlocks: {
              ...(fromSnap.barcodeBlocks ?? {}),
              ...(cached.barcodeBlocks ?? {}),
            },
          }
        : {}),
      ...(cached.latexFormulas !== undefined || fromSnap.latexFormulas
        ? { latexFormulas: cached.latexFormulas ?? fromSnap.latexFormulas }
        : {}),
      ...(cached.inlineFormulas !== undefined || fromSnap.inlineFormulas
        ? { inlineFormulas: cached.inlineFormulas ?? fromSnap.inlineFormulas }
        : {}),
      ...(cached.docCharts !== undefined || fromSnap.docCharts
        ? { docCharts: cached.docCharts ?? fromSnap.docCharts }
        : {}),
      ...(cached.docShapes !== undefined || fromSnap.docShapes
        ? { docShapes: cached.docShapes ?? fromSnap.docShapes }
        : {}),
      ...(cached.tableRepeatHeaders !== undefined || fromSnap.tableRepeatHeaders
        ? { tableRepeatHeaders: cached.tableRepeatHeaders ?? fromSnap.tableRepeatHeaders }
        : {}),
      ...(cached.repeatingSections !== undefined || fromSnap.repeatingSections
        ? { repeatingSections: cached.repeatingSections ?? fromSnap.repeatingSections }
        : {}),
      ...(cached.smartArts !== undefined || fromSnap.smartArts
        ? { smartArts: cached.smartArts ?? fromSnap.smartArts }
        : {}),
      ...(cached.docFields !== undefined || fromSnap.docFields
        ? { docFields: cached.docFields ?? fromSnap.docFields }
        : {}),
      ...(cached.imageTransforms !== undefined || fromSnap.imageTransforms
        ? { imageTransforms: cached.imageTransforms ?? fromSnap.imageTransforms }
        : {}),
      ...(cached.printConfig !== undefined || fromSnap.printConfig
        ? { printConfig: cached.printConfig ?? fromSnap.printConfig }
        : {}),
      ...(cached.columnGroupConfig !== undefined || fromSnap.columnGroupConfig
        ? { columnGroupConfig: cached.columnGroupConfig ?? fromSnap.columnGroupConfig }
        : {}),
      ...(cached.docAreas !== undefined || fromSnap.docAreas
        ? { docAreas: cached.docAreas ?? fromSnap.docAreas }
        : {}),
      ...(cached.mainBadge !== undefined || fromSnap.mainBadge !== undefined
        ? { mainBadge: cached.mainBadge !== undefined ? cached.mainBadge : fromSnap.mainBadge }
        : {}),
      ...(cached.labelBadges !== undefined || fromSnap.labelBadges
        ? { labelBadges: cached.labelBadges ?? fromSnap.labelBadges }
        : {}),
      ...(cached.cascadeRules !== undefined || fromSnap.cascadeRules
        ? { cascadeRules: cached.cascadeRules ?? fromSnap.cascadeRules }
        : {}),
      ...(cached.cascadeBaselines !== undefined || fromSnap.cascadeBaselines
        ? { cascadeBaselines: cached.cascadeBaselines ?? fromSnap.cascadeBaselines }
        : {}),
      ...(cached.cascadeHeadingBaselines !== undefined || fromSnap.cascadeHeadingBaselines
        ? { cascadeHeadingBaselines: cached.cascadeHeadingBaselines ?? fromSnap.cascadeHeadingBaselines }
        : {}),
      ...(cached.styledSeparators !== undefined || fromSnap.styledSeparators
        ? { styledSeparators: cached.styledSeparators ?? fromSnap.styledSeparators }
        : {}),
      ...(cached.embedBlocks !== undefined || fromSnap.embedBlocks
        ? { embedBlocks: cached.embedBlocks ?? fromSnap.embedBlocks }
        : {}),
      ...(cached.macros !== undefined || fromSnap.macros
        ? { macros: { ...(fromSnap.macros ?? {}), ...(cached.macros ?? {}) } }
        : {}),
      ...(cached.graffitiStrokes !== undefined || fromSnap.graffitiStrokes
        ? { graffitiStrokes: cached.graffitiStrokes ?? fromSnap.graffitiStrokes }
        : {}),
      ...(fromSnap.comments !== undefined || cached.comments !== undefined
        ? { comments: fromSnap.comments ?? cached.comments }
        : {}),
      ...(fromSnap.titleProperties || cached.titleProperties
        ? {
            titleProperties: {
              ...(cached.titleProperties ?? {}),
              ...(fromSnap.titleProperties ?? {}),
            },
          }
        : {}),
      ...(cached.miniSheets !== undefined || fromSnap.miniSheets
        ? {
            miniSheets: {
              ...(fromSnap.miniSheets ?? {}),
              ...(cached.miniSheets ?? {}),
            },
          }
        : {}),
      ...(cached.lineNumbering !== undefined || fromSnap.lineNumbering !== undefined
        ? { lineNumbering: cached.lineNumbering ?? fromSnap.lineNumbering }
        : {}),
      ...(cached.captions !== undefined || fromSnap.captions !== undefined
        ? { captions: cached.captions ?? fromSnap.captions }
        : {}),
      ...(cached.crossRefs !== undefined || fromSnap.crossRefs !== undefined
        ? { crossRefs: cached.crossRefs ?? fromSnap.crossRefs }
        : {}),
      ...(fromSnap.permissionConfig !== undefined || cached.permissionConfig !== undefined
        ? {
            permissionConfig: {
              ...(fromSnap.permissionConfig ?? {}),
              ...(cached.permissionConfig ?? {}),
              points: {
                ...(fromSnap.permissionConfig?.points ?? {}),
                ...(cached.permissionConfig?.points ?? {}),
              },
              objectLocks: {
                ...(fromSnap.permissionConfig?.objectLocks ?? {}),
                ...(cached.permissionConfig?.objectLocks ?? {}),
              },
            },
          }
        : {}),
      ...(cached.authorityCitations !== undefined || fromSnap.authorityCitations !== undefined
        ? { authorityCitations: cached.authorityCitations ?? fromSnap.authorityCitations }
        : {}),
      ...(cached.toaConfig !== undefined || fromSnap.toaConfig !== undefined
        ? { toaConfig: cached.toaConfig ?? fromSnap.toaConfig }
        : {}),
    };
  }

  setTemplateMetadata(unitId: string, metadata: IDocTemplateMetadata): void {
    this._metadataByUnit.set(unitId, metadata);
    const docModel = this._getDocModel(unitId);
    if (docModel) {
      writeDocTemplateMetadataToSnapshot(docModel.getSnapshot(), metadata);
    }
    this._metadataChange$.next(`${unitId}:${Date.now()}`);
  }

  setTableRowLoop(
    unitId: string,
    config: IDocTableRowLoopConfig | null,
    tableId?: string,
    rowIndex?: number
  ): void {
    const prev = this.getTemplateMetadata(unitId);
    const nextLoops = { ...(prev.tableRowLoops ?? {}) };
    const key = config ? `${config.tableId}:${config.rowIndex}` : `${tableId}:${rowIndex}`;
    if (config) {
      nextLoops[key] = config;
    } else {
      delete nextLoops[key];
    }
    this.setTemplateMetadata(unitId, {
      ...prev,
      tableRowLoops: nextLoops,
    });
  }

  getDefaultMode(): DocWorkMode {
    return this._defaultMode;
  }

  setDefaultMode(mode: DocWorkMode): void {
    this._defaultMode = mode;
  }

  getDocMode(unitId?: string): DocWorkMode {
    const resolvedUnit = unitId || this._getDocModel()?.getUnitId();
    if (resolvedUnit && this._modeByUnit.has(resolvedUnit)) {
      return this._modeByUnit.get(resolvedUnit)!;
    }
    const docModel = this._getDocModel(resolvedUnit);
    if (docModel) {
      const snap = docModel.getSnapshot();
      const resEntry = snap.resources?.find((r) => r.name === YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE);
      if (resEntry?.data) {
        try {
          const parsed = JSON.parse(resEntry.data) as {
            points?: Record<string, boolean>;
            docMode?: DocWorkMode;
          };
          if (parsed.points && parsed.points.edit === false) {
            return 'view';
          }
          if (parsed.docMode === 'view' || parsed.docMode === 'form' || parsed.docMode === 'design') {
            return parsed.docMode;
          }
        } catch {
          // Ignore malformed permission config JSON
        }
      }
      const snapMeta = readDocTemplateMetadataFromSnapshot(snap);
      if (snapMeta.permissionConfig?.points?.edit === false) {
        return 'view';
      }
      if (snapMeta.permissionConfig?.docMode) {
        return snapMeta.permissionConfig.docMode;
      }
      if (snap.disabled) {
        return 'view';
      }
    }
    return this._defaultMode;
  }

  setDocMode(unitId: string, mode: DocWorkMode): void {
    this._modeByUnit.set(unitId, mode);
    const docModel = this._getDocModel(unitId);
    if (docModel) {
      docModel.getSnapshot().disabled = mode === 'view';
    }
    if (mode === 'view') {
      this.setActiveControlId(null);
    }
    this._modeChange$.next({ unitId, mode });
  }

  getActiveRole(unitId?: string): string | undefined {
    const resolvedUnit = unitId || this._getDocModel()?.getUnitId();
    if (!resolvedUnit) return undefined;
    const role = this.getTemplateMetadata(resolvedUnit).activeRole?.trim();
    return role || undefined;
  }

  setActiveRole(unitId: string, role?: string): void {
    const normalized = role?.trim() || undefined;
    const prev = this.getTemplateMetadata(unitId);
    const nextMeta: IDocTemplateMetadata = {
      ...prev,
      activeRole: normalized,
    };
    this.setTemplateMetadata(unitId, nextMeta);
    this._activeRoleChange$.next({ unitId, role: normalized });
  }

  saveVersionSnapshot(unitId: string, label?: string): IDocVersionSnapshot | null {
    const docModel = this._getDocModel(unitId);
    if (!docModel) return null;
    const snap = Tools.deepClone(docModel.getSnapshot());
    const list = [...(this._versionsByUnit.get(unitId) ?? [])];
    const ctrlCount = listDocSdtControls(snap).length;
    const tblCount = snap.body?.tables?.length ?? 0;
    const entry: IDocVersionSnapshot = {
      id: `doc_ver_${generateRandomId(6)}`,
      unitId,
      label: label?.trim() || `V${list.length + 1} 里程碑快照`,
      createdAt: new Date().toISOString(),
      summary: `${ctrlCount} 控件 · ${tblCount} 表格`,
      snapshot: snap,
    };
    list.unshift(entry);
    this._versionsByUnit.set(unitId, list.slice(0, 30));
    this._versionsChange$.next(`${unitId}:${Date.now()}`);
    return entry;
  }

  listVersionSnapshots(unitId: string): IDocVersionSnapshot[] {
    return this._versionsByUnit.get(unitId) ?? [];
  }

  getVersionSnapshot(unitId: string, versionId: string): IDocVersionSnapshot | null {
    return (this._versionsByUnit.get(unitId) ?? []).find((v) => v.id === versionId) ?? null;
  }

  saveBuildingBlock(unitId: string, spec: IDocBuildingBlockSpec): IDocBuildingBlockEntry {
    const id = spec.id?.trim() || `bb_${generateRandomId(6)}`;
    const entry: IDocBuildingBlockEntry = {
      ...Tools.deepClone(spec),
      id,
      name: spec.name.trim() || '未命名构建块',
      category: spec.category.trim() || '通用条款',
      content: spec.content ?? '',
    };
    this._buildingBlocks.set(id, entry);
    if (unitId) {
      const prev = this.getTemplateMetadata(unitId);
      const nextList = [...(prev.buildingBlocks ?? []).filter((b) => b.id !== id), entry];
      this.setTemplateMetadata(unitId, {
        ...prev,
        buildingBlocks: nextList,
      });
    }
    return entry;
  }

  getBuildingBlocks(unitId?: string): IDocBuildingBlockEntry[] {
    const merged = new Map<string, IDocBuildingBlockEntry>();
    for (const [id, blk] of this._buildingBlocks.entries()) {
      merged.set(id, Tools.deepClone(blk));
    }
    const resolvedUnit = unitId || this._getDocModel()?.getUnitId();
    if (resolvedUnit) {
      for (const blk of this.getTemplateMetadata(resolvedUnit).buildingBlocks ?? []) {
        merged.set(blk.id, Tools.deepClone(blk));
      }
    }
    return Array.from(merged.values());
  }

  removeBuildingBlock(unitId: string, blockId: string): boolean {
    const existedGlobal = this._buildingBlocks.delete(blockId);
    let existedUnit = false;
    if (unitId) {
      const prev = this.getTemplateMetadata(unitId);
      const beforeLen = prev.buildingBlocks?.length ?? 0;
      const nextList = (prev.buildingBlocks ?? []).filter((b) => b.id !== blockId);
      if (nextList.length !== beforeLen) {
        existedUnit = true;
        this.setTemplateMetadata(unitId, {
          ...prev,
          buildingBlocks: nextList,
        });
      }
    }
    return existedGlobal || existedUnit;
  }
}
