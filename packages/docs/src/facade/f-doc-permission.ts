import {
  type DocumentDataModel,
  ICommandService,
  Injector,
  type IObjectPermissionBatchResult,
  type IObjectPermissionChange,
  Tools,
} from '@univerjs/core';
import {
  SetDocActiveRoleCommand,
  SetDocAreaPropertiesCommand,
  SetDocModeCommand,
  SetDocTitlePropertiesCommand,
  UpdateDocSdtPropertiesCommand,
} from '../commands/doc-sdt.command';
import { ensureDocsExtCoreBootstrapped } from '../plugin';
import { IDocSdtService } from '../services/doc-sdt.service';
import {
  type DocWorkMode,
  type IDocPermissionConfig,
  type IDocPersistedObjectLock,
  YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE,
} from '../types/doc-sdt';
import {
  getDocAreasFromSnapshot,
  isOffsetReadonlyByArea,
} from '../utils/doc-areas-and-badges';
import { getDocTitleEntriesFromSnapshot } from '../utils/doc-round3-enhancements';
import {
  canRoleEditSdtControl,
  listDocSdtControls,
  readDocTemplateMetadataFromSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
import { resolveInjectorFromDocOrCommand } from './f-doc-model-helpers';

export function readPersistedDocPermissionConfig(
  docModel: DocumentDataModel,
  injector?: Injector | null
): IDocPermissionConfig {
  const snap = docModel.getSnapshot();
  let fromResource: IDocPermissionConfig | undefined;
  const entry = (snap.resources ?? []).find(
    (r) => r.name === YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE
  );
  if (entry?.data) {
    try {
      const parsed = JSON.parse(entry.data);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        fromResource = parsed as IDocPermissionConfig;
      }
    } catch {
      // Ignore malformed JSON
    }
  }

  const snapMeta = readDocTemplateMetadataFromSnapshot(snap);
  let serviceConfig: IDocPermissionConfig | undefined;
  if (injector) {
    try {
      ensureDocsExtCoreBootstrapped(injector);
      serviceConfig = injector
        .get(IDocSdtService)
        .getTemplateMetadata(docModel.getUnitId()).permissionConfig;
    } catch {
      // Headless fallback
    }
  }

  return {
    ...(snapMeta.permissionConfig ?? {}),
    ...(serviceConfig ?? {}),
    ...(fromResource ?? {}),
    points: {
      ...(snapMeta.permissionConfig?.points ?? {}),
      ...(serviceConfig?.points ?? {}),
      ...(fromResource?.points ?? {}),
    },
    objectLocks: {
      ...(snapMeta.permissionConfig?.objectLocks ?? {}),
      ...(serviceConfig?.objectLocks ?? {}),
      ...(fromResource?.objectLocks ?? {}),
    },
  };
}

export function writePersistedDocPermissionConfig(
  docModel: DocumentDataModel,
  injector: Injector | null | undefined,
  updater: (prev: IDocPermissionConfig) => IDocPermissionConfig
): IDocPermissionConfig {
  const prev = readPersistedDocPermissionConfig(docModel, injector);
  const next = Tools.deepClone(updater(Tools.deepClone(prev)));
  const snap = docModel.getSnapshot();

  if (injector) {
    try {
      ensureDocsExtCoreBootstrapped(injector);
      const sdtService = injector.get(IDocSdtService);
      const unitId = docModel.getUnitId();
      const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
      const nextMeta = {
        ...prevMeta,
        permissionConfig: next,
      };
      sdtService.setTemplateMetadata(unitId, nextMeta);
      writeDocTemplateMetadataToSnapshot(snap, nextMeta);
      return next;
    } catch {
      // Fall through to direct snapshot persistence
    }
  }

  const prevMeta = readDocTemplateMetadataFromSnapshot(snap);
  writeDocTemplateMetadataToSnapshot(snap, {
    ...prevMeta,
    permissionConfig: next,
  });
  return next;
}

export function isDocObjectLockedForEdit(
  docModel: DocumentDataModel,
  commandService: ICommandService,
  explicitInjector: Injector | undefined,
  objectId: string
): boolean {
  const injector = resolveInjectorFromDocOrCommand(docModel, commandService, explicitInjector);
  const snap = docModel.getSnapshot();
  if (snap.disabled) {
    return true;
  }

  const config = readPersistedDocPermissionConfig(docModel, injector);
  if (
    config.points?.edit === false ||
    config.points?.['2'] === false ||
    config.docMode === 'view'
  ) {
    return true;
  }

  let activeRole = config.activeRole;
  if (injector) {
    try {
      ensureDocsExtCoreBootstrapped(injector);
      const sdtService = injector.get(IDocSdtService);
      const unitId = docModel.getUnitId();
      if (sdtService.getDocMode(unitId) === 'view') {
        return true;
      }
      activeRole = sdtService.getActiveRole(unitId) ?? activeRole;
    } catch {
      // Headless fallback
    }
  }

  if (!objectId) {
    return false;
  }

  const lock: IDocPersistedObjectLock | undefined = config.objectLocks?.[objectId];
  if (lock) {
    if (lock.readOnly) {
      return true;
    }
    if (lock.editableRoles && lock.editableRoles.length > 0) {
      if (!activeRole || !lock.editableRoles.includes(activeRole)) {
        return true;
      }
    }
  }

  return false;
}

export class FDocumentPermission {
  constructor(
    private readonly _docModel: DocumentDataModel,
    private readonly _injector: Injector,
    private readonly _commandService: ICommandService
  ) {}

  private _readConfig(): IDocPermissionConfig {
    return readPersistedDocPermissionConfig(this._docModel, this._injector);
  }

  private _updateConfig(
    updater: (prev: IDocPermissionConfig) => IDocPermissionConfig
  ): IDocPermissionConfig {
    return writePersistedDocPermissionConfig(this._docModel, this._injector, updater);
  }

  getMode(): DocWorkMode {
    ensureDocsExtCoreBootstrapped(this._injector);
    return this._injector.get(IDocSdtService).getDocMode(this._docModel.getUnitId());
  }

  setMode(mode: DocWorkMode): boolean {
    ensureDocsExtCoreBootstrapped(this._injector);
    this._updateConfig((prev) => ({
      ...prev,
      docMode: mode,
      ...(mode !== 'view' ? { lastEditableMode: mode } : {}),
      points: {
        ...(prev.points ?? {}),
        edit: mode !== 'view',
      },
    }));
    return this._commandService.syncExecuteCommand(SetDocModeCommand.id, {
      unitId: this._docModel.getUnitId(),
      mode,
    });
  }

  isReadOnly(): boolean {
    const cfg = this._readConfig();
    if (cfg.points?.edit === false || cfg.points?.['2'] === false) {
      return true;
    }
    return this.getMode() === 'view' || Boolean(this._docModel.getSnapshot().disabled);
  }

  canEdit(): boolean {
    return !this.isReadOnly();
  }

  async setEditable(editable = true): Promise<void> {
    this._applyReadOnlyBoolean(!editable);
  }

  setReadOnly(): Promise<void>;
  setReadOnly(ro: boolean): boolean;
  setReadOnly(ro?: boolean): Promise<void> | boolean {
    if (arguments.length === 0) {
      this._applyReadOnlyBoolean(true);
      return Promise.resolve();
    }
    return this._applyReadOnlyBoolean(Boolean(ro));
  }

  private _applyReadOnlyBoolean(ro: boolean): boolean {
    const curMode = this.getMode();
    const cfg = this._readConfig();
    if (ro) {
      if (curMode !== 'view') {
        this._updateConfig((prev) => ({
          ...prev,
          lastEditableMode: curMode,
        }));
      }
      return this.setMode('view');
    }
    if (
      curMode !== 'view' &&
      !this._docModel.getSnapshot().disabled &&
      cfg.points?.edit !== false &&
      cfg.points?.['2'] !== false
    ) {
      this._updateConfig((prev) => ({
        ...prev,
        docMode: curMode,
        points: {
          ...(prev.points ?? {}),
          edit: true,
          ...(prev.points?.['2'] !== undefined ? { '2': true } : {}),
        },
      }));
      return true;
    }
    const targetMode = cfg.lastEditableMode ?? 'design';
    this._updateConfig((prev) => ({
      ...prev,
      docMode: targetMode,
      points: {
        ...(prev.points ?? {}),
        edit: true,
        ...(prev.points?.['2'] !== undefined ? { '2': true } : {}),
      },
    }));
    return this.setMode(targetMode);
  }

  getPoint(action: string | number): boolean {
    const key = String(action);
    const cfg = this._readConfig();
    if (cfg.points && Object.prototype.hasOwnProperty.call(cfg.points, key)) {
      return Boolean(cfg.points[key]);
    }
    if (action === 2 || key.toLowerCase().includes('edit')) {
      return this.canEdit();
    }
    return true;
  }

  async setPoint(action: string | number, value: boolean): Promise<void> {
    const key = String(action);
    const boolVal = Boolean(value);
    const isEditAction = action === 2 || key.toLowerCase().includes('edit');
    if (isEditAction) {
      this._applyReadOnlyBoolean(!boolVal);
    }
    this._updateConfig((prev) => ({
      ...prev,
      points: {
        ...(prev.points ?? {}),
        [key]: boolVal,
        ...(isEditAction ? { edit: boolVal } : {}),
      },
    }));
  }

  async setObjectPermissions(
    changes: IObjectPermissionChange[]
  ): Promise<IObjectPermissionBatchResult> {
    const succeeded: string[] = [];
    for (const ch of changes ?? []) {
      const objPerm = this.getObjectPermission(ch.objectId);
      if (ch.policy === null) {
        objPerm.setReadOnly(false);
        this._updateConfig((prev) => {
          const nextLocks = { ...(prev.objectLocks ?? {}) };
          delete nextLocks[ch.objectId];
          return { ...prev, objectLocks: nextLocks };
        });
      } else {
        const ro = ch.policy.edit !== 'all';
        const applied = objPerm.setReadOnly(ro);
        if (!applied) {
          this._updateConfig((prev) => ({
            ...prev,
            objectLocks: {
              ...(prev.objectLocks ?? {}),
              [ch.objectId]: {
                ...(prev.objectLocks?.[ch.objectId] ?? {}),
                readOnly: ro,
              },
            },
          }));
        }
      }
      succeeded.push(ch.objectId);
    }
    return {
      succeeded,
      failed: [],
    } as IObjectPermissionBatchResult;
  }

  getActiveRole(): string | undefined {
    ensureDocsExtCoreBootstrapped(this._injector);
    return (
      this._injector.get(IDocSdtService).getActiveRole(this._docModel.getUnitId()) ??
      this._readConfig().activeRole
    );
  }

  setActiveRole(role?: string): boolean {
    ensureDocsExtCoreBootstrapped(this._injector);
    const normalized = role?.trim() || undefined;
    this._updateConfig((prev) => ({
      ...prev,
      activeRole: normalized,
    }));
    return this._commandService.syncExecuteCommand(SetDocActiveRoleCommand.id, {
      unitId: this._docModel.getUnitId(),
      role,
    });
  }

  canEditArea(areaId: string): boolean {
    const globalMode = this.getMode();
    if (this.isReadOnly() || globalMode === 'view') {
      return false;
    }
    const snap = this._docModel.getSnapshot();
    const area = getDocAreasFromSnapshot(snap).find(
      (a) => a.id === areaId || a.name === areaId
    );
    if (!area || area.hide) {
      return false;
    }
    const lock = this._readConfig().objectLocks?.[area.id];
    if (lock?.readOnly) {
      return false;
    }
    if (area.mode === 'readonly') {
      return false;
    }
    if (area.mode === 'edit') {
      return true;
    }
    const areaStart = area.startIndex ?? 0;
    const areaEnd = area.endIndex ?? -1;
    const controlsInArea = listDocSdtControls(snap).filter(
      (c) => !c.segmentId && c.startIndex >= areaStart && c.endIndex <= areaEnd
    );
    if (controlsInArea.length === 0) {
      return false;
    }
    const activeRole = this.getActiveRole();
    return controlsInArea.some(
      (c) =>
        c.kind !== 'group' &&
        c.lock !== 'contentLocked' &&
        c.lock !== 'sdtContentLocked' &&
        canRoleEditSdtControl(c, globalMode, activeRole)
    );
  }

  setAreaReadOnly(areaId: string, ro: boolean): boolean {
    const area = getDocAreasFromSnapshot(this._docModel.getSnapshot()).find(
      (a) => a.id === areaId || a.name === areaId
    );
    const resolvedId = area?.id ?? areaId;
    return this._commandService.syncExecuteCommand(SetDocAreaPropertiesCommand.id, {
      unitId: this._docModel.getUnitId(),
      areaId: resolvedId,
      patch: { mode: ro ? 'readonly' : 'edit' },
    });
  }

  getObjectPermission(objectId: string): FDocumentObjectPermission {
    return new FDocumentObjectPermission(
      objectId,
      this._docModel,
      this._injector,
      this._commandService
    );
  }
}

export class FDocumentObjectPermission {
  private readonly _docPerm: FDocumentPermission;

  constructor(
    private readonly _objectId: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _injector: Injector,
    private readonly _commandService: ICommandService
  ) {
    this._docPerm = new FDocumentPermission(_docModel, _injector, _commandService);
  }

  getObjectId(): string {
    return this._objectId;
  }

  getActiveRole(): string | undefined {
    return this._docPerm.getActiveRole();
  }

  setActiveRole(role?: string): boolean {
    return this._docPerm.setActiveRole(role);
  }

  canEditArea(areaId: string): boolean {
    return this._docPerm.canEditArea(areaId);
  }

  isReadOnly(): boolean {
    if (this._docPerm.isReadOnly()) {
      return true;
    }
    const snap = this._docModel.getSnapshot();
    const globalMode = this._docPerm.getMode();
    const activeRole = this._docPerm.getActiveRole();

    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      if (
        sdt.kind === 'group' ||
        sdt.lock === 'contentLocked' ||
        sdt.lock === 'sdtContentLocked'
      ) {
        return true;
      }
      if (!canRoleEditSdtControl(sdt, globalMode, activeRole)) {
        return true;
      }
      if (!sdt.segmentId && isOffsetReadonlyByArea(snap, sdt.startIndex, globalMode)) {
        return true;
      }
      return false;
    }

    const area = getDocAreasFromSnapshot(snap).find(
      (a) => a.id === this._objectId || a.name === this._objectId
    );
    if (area) {
      return !this._docPerm.canEditArea(area.id);
    }

    const title = getDocTitleEntriesFromSnapshot(snap).find(
      (t) =>
        t.id === this._objectId ||
        t.conceptId === this._objectId ||
        t.paragraphId === this._objectId
    );
    if (title) {
      return Boolean(title.disabled);
    }

    const cfg = readPersistedDocPermissionConfig(this._docModel, this._injector);
    const persisted = cfg.objectLocks?.[this._objectId];
    if (persisted) {
      if (persisted.readOnly) return true;
      if (persisted.editableRoles && persisted.editableRoles.length > 0) {
        if (!activeRole || !persisted.editableRoles.includes(activeRole)) {
          return true;
        }
      }
    }
    return false;
  }

  canEdit(): boolean {
    return !this.isReadOnly();
  }

  canDelete(): boolean {
    if (this._docPerm.isReadOnly()) {
      return false;
    }
    const snap = this._docModel.getSnapshot();
    const globalMode = this._docPerm.getMode();

    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      if (
        sdt.deletable === false ||
        sdt.lock === 'sdtLocked' ||
        sdt.lock === 'sdtContentLocked'
      ) {
        return false;
      }
      if (!sdt.segmentId && isOffsetReadonlyByArea(snap, sdt.startIndex, globalMode)) {
        return false;
      }
      return true;
    }

    const area = getDocAreasFromSnapshot(snap).find(
      (a) => a.id === this._objectId || a.name === this._objectId
    );
    if (area) {
      return area.deletable !== false;
    }

    const title = getDocTitleEntriesFromSnapshot(snap).find(
      (t) =>
        t.id === this._objectId ||
        t.conceptId === this._objectId ||
        t.paragraphId === this._objectId
    );
    if (title) {
      return title.deletable !== false;
    }

    return !this.isReadOnly();
  }

  async setEditable(editable = true): Promise<void> {
    this._applyObjectReadOnly(!editable);
  }

  setReadOnly(): Promise<void>;
  setReadOnly(ro: boolean): boolean;
  setReadOnly(ro?: boolean): Promise<void> | boolean {
    if (arguments.length === 0) {
      this._applyObjectReadOnly(true);
      return Promise.resolve();
    }
    return this._applyObjectReadOnly(Boolean(ro));
  }

  private _applyObjectReadOnly(ro: boolean): boolean {
    if (this._docPerm.isReadOnly()) {
      return false;
    }
    const snap = this._docModel.getSnapshot();
    const unitId = this._docModel.getUnitId();

    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      return this._commandService.syncExecuteCommand(UpdateDocSdtPropertiesCommand.id, {
        unitId,
        controlId: sdt.id,
        segmentId: sdt.segmentId,
        patch: { lock: ro ? 'contentLocked' : 'unlocked' },
      });
    }

    const area = getDocAreasFromSnapshot(snap).find(
      (a) => a.id === this._objectId || a.name === this._objectId
    );
    if (area) {
      return this._commandService.syncExecuteCommand(SetDocAreaPropertiesCommand.id, {
        unitId,
        areaId: area.id,
        patch: { mode: ro ? 'readonly' : 'edit' },
      });
    }

    const title = getDocTitleEntriesFromSnapshot(snap).find(
      (t) =>
        t.id === this._objectId ||
        t.conceptId === this._objectId ||
        t.paragraphId === this._objectId
    );
    if (title) {
      return this._commandService.syncExecuteCommand(SetDocTitlePropertiesCommand.id, {
        unitId,
        idOrConceptId: title.id,
        patch: { disabled: ro },
      });
    }

    writePersistedDocPermissionConfig(this._docModel, this._injector, (prev) => {
      const existing = prev.objectLocks?.[this._objectId];
      return {
        ...prev,
        objectLocks: {
          ...(prev.objectLocks ?? {}),
          [this._objectId]: {
            ...(existing ?? {}),
            readOnly: ro,
          },
        },
      };
    });
    return true;
  }

  getEditableRoles(): string[] {
    const snap = this._docModel.getSnapshot();
    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      return [...(sdt.editableRoles ?? [])];
    }
    const cfg = readPersistedDocPermissionConfig(this._docModel, this._injector);
    return [...(cfg.objectLocks?.[this._objectId]?.editableRoles ?? [])];
  }

  setEditableRoles(roles: string[]): boolean {
    if (this._docPerm.isReadOnly()) {
      return false;
    }
    const snap = this._docModel.getSnapshot();
    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      return this._commandService.syncExecuteCommand(UpdateDocSdtPropertiesCommand.id, {
        unitId: this._docModel.getUnitId(),
        controlId: sdt.id,
        segmentId: sdt.segmentId,
        patch: { editableRoles: [...roles] },
      });
    }
    writePersistedDocPermissionConfig(this._docModel, this._injector, (prev) => {
      const existing = prev.objectLocks?.[this._objectId];
      return {
        ...prev,
        objectLocks: {
          ...(prev.objectLocks ?? {}),
          [this._objectId]: {
            readOnly: existing?.readOnly ?? false,
            editableRoles: [...roles],
          },
        },
      };
    });
    return true;
  }
}
