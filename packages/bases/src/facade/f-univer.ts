import {
  CanceledError,
  DisposableCollection,
  generateRandomId,
  ICommandService,
  type ICreateUnitOptions,
  type Injector,
  IUniverInstanceService,
  RedoCommand,
  Tools,
  UndoCommand,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  AddBaseTableCommand,
  AddBaseViewCommand,
  BaseEventSource,
  type BaseUnitModel,
  BatchInsertBaseRecordsCommand,
  createDefaultBaseUnitData,
  DeleteBaseRecordsCommand,
  ExchangeFormat,
  exportBaseTableToCsv,
  exportBaseToXlsxBytes,
  getRecordParentIdFromCells,
  type IAddBaseFieldCommandParams,
  type IAddBaseRecordCommandParams,
  type IAddBaseTableCommandParams,
  type IAddBaseViewCommandParams,
  type IBaseHierarchyChange,
  type IBaseIoAdapter,
  IBaseIoService,
  type IBaseSnapshot,
  type IBaseUnitData,
  type IBatchInsertBaseRecordsCommandParams,
  type IDeleteBaseRecordsCommandParams,
  importCsvToBaseTable,
  importXlsxBytesToBase,
  type ISetBaseRecordParentCommandParams,
  type IUpdateBaseRecordCommandParams,
  normalizeLinkIds,
  resolveTableHierarchyFieldId,
  SetBaseRecordParentCommand,
  UpdateBaseRecordCommand,
} from '@yudaocode/univer-bases';
import { FBase } from './f-base';
import { FBaseTable, FBaseTableField, FBaseTableRecord } from './f-base-entities';
import type {
  IBeforeBaseHierarchyChangeEventParams,
  IBeforeBaseTableCellValueChangeEventParams,
  IBeforeBaseTableCreateEventParams,
  IBeforeBaseTableFieldCreateEventParams,
  IBeforeBaseTableRecordCreateEventParams,
  IBeforeBaseTableViewCreateEventParams,
} from './f-event';

export interface IImportBaseExchangeOptions {
  id?: string;
  name?: string;
  importMode?: string;
  formulaPolicy?: string;
}

export interface IExportBaseExchangeOptions {
  exportMode?: string;
  formulaPolicy?: string;
  fileName?: string;
}

export interface ISnapshotBlockJson {
  version: string;
  unitType: UniverInstanceType.UNIVER_BASE;
  snapshot: IBaseSnapshot;
  blocks: Record<string, string>;
}

export type ISnapshotBlockJsonResponse = ISnapshotBlockJson | { snapshot: IBaseSnapshot } | IBaseSnapshot;

function createExportFile(
  content: Uint8Array | string,
  fileName: string,
  mimeType: string
): File {
  const part = typeof content === 'string' ? content : (content as BlobPart);
  if (typeof File !== 'undefined') {
    return new File([part], fileName, { type: mimeType });
  }
  const blob = new Blob([part], { type: mimeType }) as unknown as File;
  Object.defineProperty(blob, 'name', { value: fileName, configurable: true });
  return blob;
}

async function readExchangeInput(
  input: File | Blob | Uint8Array | string
): Promise<{ kind: 'xlsx'; bytes: Uint8Array; name?: string } | { kind: 'text'; text: string; delimiter?: ',' | '\t'; name?: string }> {
  if (input instanceof Uint8Array) {
    return { kind: 'xlsx', bytes: input };
  }
  if (typeof input === 'string') {
    const trimmed = input.trim();
    if (/^https?:\/\//i.test(trimmed) && typeof fetch === 'function') {
      const resp = await fetch(trimmed);
      const buf = new Uint8Array(await resp.arrayBuffer());
      if (buf.length >= 2 && buf[0] === 0x50 && buf[1] === 0x4b) {
        return { kind: 'xlsx', bytes: buf, name: trimmed.split('/').pop() };
      }
      const text = new TextDecoder('utf-8').decode(buf);
      return {
        kind: 'text',
        text,
        delimiter: trimmed.toLowerCase().endsWith('.tsv') ? '\t' : ',',
        name: trimmed.split('/').pop(),
      };
    }
    return {
      kind: 'text',
      text: input,
      delimiter: input.includes('\t') && !input.includes(',') ? '\t' : ',',
    };
  }
  const fileName = 'name' in input && typeof input.name === 'string' ? input.name : undefined;
  const buf = new Uint8Array(await input.arrayBuffer());
  if (
    (buf.length >= 2 && buf[0] === 0x50 && buf[1] === 0x4b) ||
    Boolean(fileName && /\.xlsx$/i.test(fileName))
  ) {
    return { kind: 'xlsx', bytes: buf, name: fileName };
  }
  const text = new TextDecoder('utf-8').decode(buf);
  return {
    kind: 'text',
    text,
    delimiter: fileName && /\.tsv$/i.test(fileName) ? '\t' : undefined,
    name: fileName,
  };
}

export interface IFUniverBasesMixin {
  /**
   * Creates a new `UNIVER_BASE` unit and returns its `FBase` facade instance.
   */
  createBase(data?: Partial<IBaseUnitData>, options?: ICreateUnitOptions): FBase;

  /**
   * Returns the currently active `FBase` facade instance, or `null` if none is active.
   */
  getActiveBase(): FBase | null;

  /**
   * Returns the `FBase` facade instance for the specified `unitId`, or `null` if not found.
   */
  getBase(unitId: string): FBase | null;

  /**
   * Returns all `FBase` facade instances in the current Univer instance.
   */
  getBases(): FBase[];

  /**
   * Imports `.xlsx` bytes directly into a newly mounted `UNIVER_BASE` unit and returns its `FBase` facade.
   */
  importBaseXlsx(
    bytes: Uint8Array,
    options?: { id?: string; name?: string },
    createOptions?: ICreateUnitOptions
  ): FBase;

  /**
   * Exports the specified `unitIdOrBase` (or active `FBase` when omitted) to `.xlsx` bytes.
   */
  exportBaseXlsx(unitIdOrBase?: string | FBase, options?: { tableIds?: string[] }): Uint8Array;

  /**
   * Imports an XLSX, CSV, or TSV file into Base snapshot data.
   */
  importBaseToSnapshotAsync(
    file: File | Blob | Uint8Array | string,
    options?: IImportBaseExchangeOptions
  ): Promise<IBaseSnapshot | undefined>;

  /**
   * Imports an XLSX, CSV, or TSV file into a persisted Base unit and returns its unit ID.
   */
  importBaseToUnitIdAsync(
    file: File | Blob | Uint8Array | string,
    options?: IImportBaseExchangeOptions
  ): Promise<string | undefined>;

  /**
   * Exports Base snapshot data as an XLSX, CSV, or TSV File.
   */
  exportBaseBySnapshotAsync(
    snapshot: IBaseSnapshot,
    format?: ExchangeFormat,
    tableId?: string,
    options?: IExportBaseExchangeOptions
  ): Promise<File | undefined>;

  /**
   * Exports a persisted Base unit as an XLSX, CSV, or TSV File.
   */
  exportBaseByUnitIdAsync(
    unitId: string,
    format?: ExchangeFormat,
    tableId?: string,
    options?: IExportBaseExchangeOptions
  ): Promise<File | undefined>;

  /**
   * Converts Base data into snapshot JSON accepted by the exchange service.
   */
  transformBaseDataToSnapshotJsonAsync(baseData: IBaseSnapshot): Promise<ISnapshotBlockJson>;

  /**
   * Converts Base snapshot JSON returned by the exchange service into Base data.
   */
  transformSnapshotJsonToBaseDataAsync(json: ISnapshotBlockJsonResponse): Promise<IBaseSnapshot>;

  /**
   * Sets a custom pluggable Import / Export / Save IO adapter for Univer Bases.
   */
  setBaseIoAdapter(adapter: IBaseIoAdapter): void;

  /**
   * Gets the currently configured Univer Bases IO adapter.
   */
  getBaseIoAdapter(): IBaseIoAdapter;
}

export class FUniverBasesMixin extends FUniver implements IFUniverBasesMixin {
  override _initialize(injector: Injector): void {
    const commandService = injector.get(ICommandService);
    const instanceService = injector.get(IUniverInstanceService);

    const resolveModel = (unitId?: string): BaseUnitModel | null => {
      if (unitId) {
        return (
          instanceService.getUnit<BaseUnitModel>(unitId, UniverInstanceType.UNIVER_BASE) ?? null
        );
      }
      return (
        instanceService.getCurrentUnitOfType<BaseUnitModel>(UniverInstanceType.UNIVER_BASE) ?? null
      );
    };

    // Track pre-command state per commandInfo object so after-events compute exact created/changed diffs
    const preTableOrderMap = new WeakMap<object, string[]>();
    const preFieldOrderMap = new WeakMap<object, string[]>();
    const preRecordOrderMap = new WeakMap<object, string[]>();
    const preViewOrderMap = new WeakMap<object, string[]>();
    const preHierarchyStateMap = new WeakMap<
      object,
      {
        unitId: string;
        tableId: string;
        fieldId: string;
        parents: Map<string, string | null>;
        source: BaseEventSource;
      }
    >();

    // 1. BeforeBaseTableCreate & BaseTableCreated
    this.disposeWithMe(
      this.registerEventHandler(this.Event.BeforeBaseTableCreate, () =>
        commandService.beforeCommandExecuted((commandInfo) => {
          if (commandInfo.id !== AddBaseTableCommand.id) return;
          const params = (commandInfo.params ?? {}) as IAddBaseTableCommandParams;
          const model = resolveModel(params.unitId);
          if (!model) return;
          const base = injector.createInstance(FBase, model);
          const index = params.index ?? model.getSnapshot().tableOrder.length;
          const eventParams: IBeforeBaseTableCreateEventParams = {
            base,
            table: params.tableSnapshot
              ? ({
                  ...Tools.deepClone(params.tableSnapshot),
                  id: params.tableId ?? params.tableSnapshot.id ?? '',
                  name: params.name ?? params.tableSnapshot.name ?? '',
                } as IBaseSnapshot['tables'][string])
              : undefined,
            index,
          };
          this.fireEvent(this.Event.BeforeBaseTableCreate, eventParams);
          if (eventParams.cancel) {
            throw new CanceledError();
          }
        })
      )
    );

    this.disposeWithMe(
      this.registerEventHandler(this.Event.BaseTableCreated, () => {
        const sub = new DisposableCollection();
        sub.add(
          commandService.beforeCommandExecuted((commandInfo) => {
            if (commandInfo.id !== AddBaseTableCommand.id) return;
            const params = (commandInfo.params ?? {}) as IAddBaseTableCommandParams;
            const model = resolveModel(params.unitId);
            if (model) {
              preTableOrderMap.set(commandInfo, [...model.getSnapshot().tableOrder]);
            }
          })
        );
        sub.add(
          commandService.onCommandExecuted((commandInfo) => {
            if (commandInfo.id !== AddBaseTableCommand.id) return;
            const params = (commandInfo.params ?? {}) as IAddBaseTableCommandParams;
            const model = resolveModel(params.unitId);
            if (!model) return;
            const prevOrder = new Set(preTableOrderMap.get(commandInfo) ?? []);
            const snap = model.getSnapshot();
            const createdId = snap.tableOrder.find((id) => !prevOrder.has(id));
            if (!createdId || !snap.tables[createdId]) return;
            const base = injector.createInstance(FBase, model);
            this.fireEvent(this.Event.BaseTableCreated, {
              base,
              table: Tools.deepClone(snap.tables[createdId]),
              index: snap.tableOrder.indexOf(createdId),
            });
          })
        );
        return sub;
      })
    );

    // 2. BeforeBaseTableFieldCreate & BaseTableFieldCreated
    this.disposeWithMe(
      this.registerEventHandler(this.Event.BeforeBaseTableFieldCreate, () =>
        commandService.beforeCommandExecuted((commandInfo) => {
          if (commandInfo.id !== AddBaseFieldCommand.id) return;
          const params = commandInfo.params as IAddBaseFieldCommandParams | undefined;
          if (!params) return;
          const model = resolveModel(params.unitId);
          if (!model) return;
          const tableId = params.tableId || model.getActiveTableId();
          const rawTable = model.getTable(tableId);
          if (!rawTable) return;
          const base = injector.createInstance(FBase, model);
          const table = new FBaseTable(model, commandService, tableId, base);
          const eventParams: IBeforeBaseTableFieldCreateEventParams = {
            base,
            table,
            field: {
              id: params.fieldId ?? '',
              name: params.name,
              type: params.type,
              width: params.width,
              required: params.required,
              readonly: params.readonly,
              defaultValue: params.defaultValue,
              description: params.description,
              config: params.config ? Tools.deepClone(params.config) : undefined,
            },
            index: params.index ?? rawTable.fieldOrder.length,
          };
          this.fireEvent(this.Event.BeforeBaseTableFieldCreate, eventParams);
          if (eventParams.cancel) {
            throw new CanceledError();
          }
        })
      )
    );

    this.disposeWithMe(
      this.registerEventHandler(this.Event.BaseTableFieldCreated, () => {
        const sub = new DisposableCollection();
        sub.add(
          commandService.beforeCommandExecuted((commandInfo) => {
            if (commandInfo.id !== AddBaseFieldCommand.id) return;
            const params = commandInfo.params as IAddBaseFieldCommandParams | undefined;
            if (!params) return;
            const model = resolveModel(params.unitId);
            const tableId = params.tableId || model?.getActiveTableId();
            const rawTable = tableId ? model?.getTable(tableId) : undefined;
            if (rawTable) {
              preFieldOrderMap.set(commandInfo, [...rawTable.fieldOrder]);
            }
          })
        );
        sub.add(
          commandService.onCommandExecuted((commandInfo) => {
            if (commandInfo.id !== AddBaseFieldCommand.id) return;
            const params = commandInfo.params as IAddBaseFieldCommandParams | undefined;
            if (!params) return;
            const model = resolveModel(params.unitId);
            if (!model) return;
            const tableId = params.tableId || model.getActiveTableId();
            const rawTable = model.getTable(tableId);
            if (!rawTable) return;
            const prevSet = new Set(preFieldOrderMap.get(commandInfo) ?? []);
            const createdId = rawTable.fieldOrder.find((fid) => !prevSet.has(fid));
            if (!createdId || !rawTable.fields[createdId]) return;
            const base = injector.createInstance(FBase, model);
            const table = new FBaseTable(model, commandService, tableId, base);
            this.fireEvent(this.Event.BaseTableFieldCreated, {
              base,
              table,
              field: Tools.deepClone(rawTable.fields[createdId]),
              index: rawTable.fieldOrder.indexOf(createdId),
            });
          })
        );
        return sub;
      })
    );

    // 3. BeforeBaseTableRecordCreate & BaseTableRecordCreated
    this.disposeWithMe(
      this.registerEventHandler(this.Event.BeforeBaseTableRecordCreate, () =>
        commandService.beforeCommandExecuted((commandInfo) => {
          if (
            commandInfo.id !== AddBaseRecordCommand.id &&
            commandInfo.id !== BatchInsertBaseRecordsCommand.id
          ) {
            return;
          }
          const params = (commandInfo.params ?? {}) as
            | IAddBaseRecordCommandParams
            | IBatchInsertBaseRecordsCommandParams;
          const model = resolveModel(params.unitId);
          if (!model) return;
          const tableId = params.tableId || model.getActiveTableId();
          const rawTable = model.getTable(tableId);
          if (!rawTable) return;

          const nowMs = Date.now();
          const previewRecords =
            commandInfo.id === AddBaseRecordCommand.id
              ? [
                  {
                    id: (params as IAddBaseRecordCommandParams).recordId ?? '',
                    orderKey: (params as IAddBaseRecordCommandParams).orderKey ?? '',
                    createdAt: (params as IAddBaseRecordCommandParams).createdAt ?? nowMs,
                    updatedAt: (params as IAddBaseRecordCommandParams).updatedAt ?? nowMs,
                    createdTime: '',
                    lastModifiedTime: '',
                    cells: Tools.deepClone((params as IAddBaseRecordCommandParams).cells ?? {}),
                    values: Tools.deepClone((params as IAddBaseRecordCommandParams).cells ?? {}),
                  },
                ]
              : (params as IBatchInsertBaseRecordsCommandParams).records.map((r) => ({
                  id: r.id ?? '',
                  orderKey: r.orderKey ?? '',
                  createdAt: r.createdAt ?? nowMs,
                  updatedAt: r.updatedAt ?? nowMs,
                  createdTime: '',
                  lastModifiedTime: '',
                  cells: Tools.deepClone(r.cells ?? {}),
                  values: Tools.deepClone(r.cells ?? {}),
                }));

          const base = injector.createInstance(FBase, model);
          const eventParams: IBeforeBaseTableRecordCreateEventParams = {
            base,
            table: new FBaseTable(model, commandService, tableId, base),
            records: previewRecords,
          };
          this.fireEvent(this.Event.BeforeBaseTableRecordCreate, eventParams);
          if (eventParams.cancel) {
            throw new CanceledError();
          }
        })
      )
    );

    this.disposeWithMe(
      this.registerEventHandler(this.Event.BaseTableRecordCreated, () => {
        const sub = new DisposableCollection();
        sub.add(
          commandService.beforeCommandExecuted((commandInfo) => {
            if (
              commandInfo.id !== AddBaseRecordCommand.id &&
              commandInfo.id !== BatchInsertBaseRecordsCommand.id
            ) {
              return;
            }
            const params = (commandInfo.params ?? {}) as { unitId?: string; tableId?: string };
            const model = resolveModel(params.unitId);
            const tableId = params.tableId || model?.getActiveTableId();
            const rawTable = tableId ? model?.getTable(tableId) : undefined;
            if (rawTable) {
              preRecordOrderMap.set(commandInfo, [...rawTable.recordOrder]);
            }
          })
        );
        sub.add(
          commandService.onCommandExecuted((commandInfo) => {
            if (
              commandInfo.id !== AddBaseRecordCommand.id &&
              commandInfo.id !== BatchInsertBaseRecordsCommand.id
            ) {
              return;
            }
            const params = (commandInfo.params ?? {}) as { unitId?: string; tableId?: string };
            const model = resolveModel(params.unitId);
            if (!model) return;
            const tableId = params.tableId || model.getActiveTableId();
            const rawTable = model.getTable(tableId);
            if (!rawTable) return;
            const prevSet = new Set(preRecordOrderMap.get(commandInfo) ?? []);
            const newIds = rawTable.recordOrder.filter((rid) => !prevSet.has(rid));
            if (newIds.length === 0) return;
            const base = injector.createInstance(FBase, model);
            this.fireEvent(this.Event.BaseTableRecordCreated, {
              base,
              table: new FBaseTable(model, commandService, tableId, base),
              records: newIds
                .map((rid) => rawTable.records[rid])
                .filter(Boolean)
                .map((r) => {
                  const c = Tools.deepClone(r);
                  const ts = Date.now();
                  return {
                    ...c,
                    values: c.values ?? c.cells,
                    orderKey: c.orderKey ?? '',
                    createdAt: c.createdAt ?? ts,
                    updatedAt: c.updatedAt ?? ts,
                  };
                }),
            });
          })
        );
        return sub;
      })
    );

    // 4. BeforeBaseTableViewCreate & BaseTableViewCreated
    this.disposeWithMe(
      this.registerEventHandler(this.Event.BeforeBaseTableViewCreate, () =>
        commandService.beforeCommandExecuted((commandInfo) => {
          if (commandInfo.id !== AddBaseViewCommand.id) return;
          const params = commandInfo.params as IAddBaseViewCommandParams | undefined;
          if (!params) return;
          const model = resolveModel(params.unitId);
          if (!model) return;
          const tableId = params.tableId || model.getActiveTableId();
          const rawTable = model.getTable(tableId);
          if (!rawTable) return;
          const base = injector.createInstance(FBase, model);
          const eventParams: IBeforeBaseTableViewCreateEventParams = {
            base,
            table: new FBaseTable(model, commandService, tableId, base),
            view: {
              ...(params.view ? Tools.deepClone(params.view) : {}),
              id: params.viewId ?? params.view?.id ?? '',
              name: params.name ?? params.view?.name ?? '',
              type: params.type,
            },
            index: params.index ?? rawTable.viewOrder.length,
          };
          this.fireEvent(this.Event.BeforeBaseTableViewCreate, eventParams);
          if (eventParams.cancel) {
            throw new CanceledError();
          }
        })
      )
    );

    this.disposeWithMe(
      this.registerEventHandler(this.Event.BaseTableViewCreated, () => {
        const sub = new DisposableCollection();
        sub.add(
          commandService.beforeCommandExecuted((commandInfo) => {
            if (commandInfo.id !== AddBaseViewCommand.id) return;
            const params = commandInfo.params as IAddBaseViewCommandParams | undefined;
            if (!params) return;
            const model = resolveModel(params.unitId);
            const tableId = params.tableId || model?.getActiveTableId();
            const rawTable = tableId ? model?.getTable(tableId) : undefined;
            if (rawTable) {
              preViewOrderMap.set(commandInfo, [...rawTable.viewOrder]);
            }
          })
        );
        sub.add(
          commandService.onCommandExecuted((commandInfo) => {
            if (commandInfo.id !== AddBaseViewCommand.id) return;
            const params = commandInfo.params as IAddBaseViewCommandParams | undefined;
            if (!params) return;
            const model = resolveModel(params.unitId);
            if (!model) return;
            const tableId = params.tableId || model.getActiveTableId();
            const rawTable = model.getTable(tableId);
            if (!rawTable) return;
            const prevSet = new Set(preViewOrderMap.get(commandInfo) ?? []);
            const createdId = rawTable.viewOrder.find((vid) => !prevSet.has(vid));
            if (!createdId || !rawTable.views[createdId]) return;
            const base = injector.createInstance(FBase, model);
            this.fireEvent(this.Event.BaseTableViewCreated, {
              base,
              table: new FBaseTable(model, commandService, tableId, base),
              view: Tools.deepClone(rawTable.views[createdId]),
              index: rawTable.viewOrder.indexOf(createdId),
            });
          })
        );
        return sub;
      })
    );

    // 5. BeforeBaseTableCellValueChange & BaseTableCellValueChanged
    this.disposeWithMe(
      this.registerEventHandler(this.Event.BeforeBaseTableCellValueChange, () =>
        commandService.beforeCommandExecuted((commandInfo) => {
          if (commandInfo.id !== UpdateBaseRecordCommand.id) return;
          const params = commandInfo.params as IUpdateBaseRecordCommandParams | undefined;
          if (!params?.cells || !params.recordId) return;
          const model = resolveModel(params.unitId);
          if (!model) return;
          const tableId = params.tableId || model.getActiveTableId();
          const rawTable = model.getTable(tableId);
          if (!rawTable?.records[params.recordId]) return;
          const base = injector.createInstance(FBase, model);
          const table = new FBaseTable(model, commandService, tableId, base);
          const record = new FBaseTableRecord(
            model,
            commandService,
            tableId,
            params.recordId,
            table,
            base
          );

          for (const [fid, val] of Object.entries(params.cells)) {
            if (!rawTable.fields[fid]) continue;
            const field = new FBaseTableField(model, commandService, tableId, fid);
            const eventParams: IBeforeBaseTableCellValueChangeEventParams = {
              base,
              table,
              field,
              record,
              value: Tools.deepClone(val),
            };
            this.fireEvent(this.Event.BeforeBaseTableCellValueChange, eventParams);
            if (eventParams.cancel) {
              throw new CanceledError();
            }
          }
        })
      )
    );

    this.disposeWithMe(
      this.registerEventHandler(this.Event.BaseTableCellValueChanged, () =>
        commandService.onCommandExecuted((commandInfo) => {
          if (commandInfo.id !== UpdateBaseRecordCommand.id) return;
          const params = commandInfo.params as IUpdateBaseRecordCommandParams | undefined;
          if (!params?.cells || !params.recordId) return;
          const model = resolveModel(params.unitId);
          if (!model) return;
          const tableId = params.tableId || model.getActiveTableId();
          const rawTable = model.getTable(tableId);
          if (!rawTable?.records[params.recordId]) return;
          const base = injector.createInstance(FBase, model);
          const table = new FBaseTable(model, commandService, tableId, base);
          const record = new FBaseTableRecord(
            model,
            commandService,
            tableId,
            params.recordId,
            table,
            base
          );

          for (const fid of Object.keys(params.cells)) {
            if (!rawTable.fields[fid]) continue;
            const field = new FBaseTableField(model, commandService, tableId, fid);
            this.fireEvent(this.Event.BaseTableCellValueChanged, {
              base,
              table,
              field,
              record,
              value: record.getValue(fid),
            });
          }
        })
      )
    );

    // 6. BeforeBaseHierarchyChange & BaseHierarchyChanged
    const computePreviewHierarchyChanges = (
      commandInfo: { id: string; params?: unknown }
    ): {
      model: BaseUnitModel;
      tableId: string;
      changes: IBaseHierarchyChange[];
      source: BaseEventSource;
    } | null => {
      if (commandInfo.id === SetBaseRecordParentCommand.id) {
        const p = commandInfo.params as ISetBaseRecordParentCommandParams | undefined;
        if (!p) return null;
        const model = resolveModel(p.unitId);
        const rawTable = model?.getTable(p.tableId);
        if (!model || !rawTable) return null;
        const oldParent = getRecordParentIdFromCells(rawTable.records[p.recordId], p.fieldId);
        if (oldParent === p.parentRecordId) return null;
        return {
          model,
          tableId: p.tableId,
          changes: [
            {
              recordId: p.recordId,
              fieldId: p.fieldId,
              oldParentRecordId: oldParent,
              parentRecordId: p.parentRecordId,
            },
          ],
          source: p.source ?? BaseEventSource.Facade,
        };
      }
      if (commandInfo.id === AddBaseRecordCommand.id) {
        const p = commandInfo.params as IAddBaseRecordCommandParams | undefined;
        if (!p?.cells) return null;
        const model = resolveModel(p.unitId);
        const tableId = p.tableId || model?.getActiveTableId() || '';
        const rawTable = model?.getTable(tableId);
        if (!model || !rawTable) return null;
        const hFieldId = resolveTableHierarchyFieldId(rawTable);
        if (!(hFieldId in p.cells)) return null;
        const parentId = normalizeLinkIds(p.cells[hFieldId])[0] ?? null;
        if (!parentId) return null;
        return {
          model,
          tableId,
          changes: [
            {
              recordId: p.recordId ?? '',
              fieldId: hFieldId,
              oldParentRecordId: null,
              parentRecordId: parentId,
            },
          ],
          source: p.source ?? BaseEventSource.Facade,
        };
      }
      if (commandInfo.id === UpdateBaseRecordCommand.id) {
        const p = commandInfo.params as IUpdateBaseRecordCommandParams | undefined;
        if (!p?.cells || !p.recordId) return null;
        const model = resolveModel(p.unitId);
        const tableId = p.tableId || model?.getActiveTableId() || '';
        const rawTable = model?.getTable(tableId);
        if (!model || !rawTable) return null;
        const hFieldId = resolveTableHierarchyFieldId(rawTable);
        if (!(hFieldId in p.cells)) return null;
        const oldParent = getRecordParentIdFromCells(rawTable.records[p.recordId], hFieldId);
        const nextParent = normalizeLinkIds(p.cells[hFieldId])[0] ?? null;
        if (oldParent === nextParent) return null;
        return {
          model,
          tableId,
          changes: [
            {
              recordId: p.recordId,
              fieldId: hFieldId,
              oldParentRecordId: oldParent,
              parentRecordId: nextParent,
            },
          ],
          source: p.source ?? BaseEventSource.UI,
        };
      }
      if (commandInfo.id === DeleteBaseRecordsCommand.id) {
        const p = commandInfo.params as IDeleteBaseRecordsCommandParams | undefined;
        if (!p?.recordIds?.length) return null;
        const model = resolveModel(p.unitId);
        const tableId = p.tableId || model?.getActiveTableId() || '';
        const rawTable = model?.getTable(tableId);
        if (!model || !rawTable?.hierarchyFieldId) return null;
        const hFieldId = rawTable.hierarchyFieldId;
        const delSet = new Set(p.recordIds);
        const changes: IBaseHierarchyChange[] = [];
        for (const rid of rawTable.recordOrder) {
          if (delSet.has(rid)) continue;
          const oldParent = getRecordParentIdFromCells(rawTable.records[rid], hFieldId);
          if (oldParent && delSet.has(oldParent)) {
            changes.push({
              recordId: rid,
              fieldId: hFieldId,
              oldParentRecordId: oldParent,
              parentRecordId: null,
            });
          }
        }
        if (changes.length === 0) return null;
        return {
          model,
          tableId,
          changes,
          source: BaseEventSource.Facade,
        };
      }
      return null;
    };

    this.disposeWithMe(
      this.registerEventHandler(this.Event.BeforeBaseHierarchyChange, () =>
        commandService.beforeCommandExecuted((commandInfo) => {
          const preview = computePreviewHierarchyChanges(commandInfo);
          if (!preview) return;
          const base = injector.createInstance(FBase, preview.model);
          const eventParams: IBeforeBaseHierarchyChangeEventParams = {
            base,
            table: new FBaseTable(preview.model, commandService, preview.tableId, base),
            changes: preview.changes,
            source: preview.source,
          };
          this.fireEvent(this.Event.BeforeBaseHierarchyChange, eventParams);
          if (eventParams.cancel) {
            throw new CanceledError();
          }
        })
      )
    );

    this.disposeWithMe(
      this.registerEventHandler(this.Event.BaseHierarchyChanged, () => {
        const sub = new DisposableCollection();
        const hierarchyCommands = new Set<string>([
          SetBaseRecordParentCommand.id,
          AddBaseRecordCommand.id,
          UpdateBaseRecordCommand.id,
          DeleteBaseRecordsCommand.id,
          UndoCommand.id,
          RedoCommand.id,
        ]);

        sub.add(
          commandService.beforeCommandExecuted((commandInfo, options) => {
            if (!hierarchyCommands.has(commandInfo.id)) return;
            const p = (commandInfo.params ?? {}) as {
              unitId?: string;
              tableId?: string;
              fieldId?: string;
              source?: BaseEventSource;
            };
            const model = resolveModel(p.unitId);
            if (!model) return;
            const tableId = p.tableId || model.getActiveTableId();
            const rawTable = model.getTable(tableId);
            if (!rawTable) return;
            const fieldId = p.fieldId || resolveTableHierarchyFieldId(rawTable);
            const parents = new Map<string, string | null>();
            for (const rid of rawTable.recordOrder) {
              parents.set(rid, getRecordParentIdFromCells(rawTable.records[rid], fieldId));
            }
            const source: BaseEventSource =
              commandInfo.id === UndoCommand.id
                ? BaseEventSource.Undo
                : commandInfo.id === RedoCommand.id
                  ? BaseEventSource.Redo
                  : options?.fromCollab
                    ? BaseEventSource.Remote
                    : (p.source ?? BaseEventSource.Facade);

            preHierarchyStateMap.set(commandInfo, {
              unitId: model.getUnitId(),
              tableId,
              fieldId,
              parents,
              source,
            });
          })
        );

        sub.add(
          commandService.onCommandExecuted((commandInfo) => {
            const pre = preHierarchyStateMap.get(commandInfo);
            if (!pre) return;
            const model = resolveModel(pre.unitId);
            const rawTable = model?.getTable(pre.tableId);
            if (!model || !rawTable) return;
            const fieldId = rawTable.hierarchyFieldId ?? pre.fieldId;
            if (!rawTable.fields[fieldId] && pre.parents.size === 0) return;

            const changes: IBaseHierarchyChange[] = [];
            const allRecordIds = new Set<string>([
              ...pre.parents.keys(),
              ...rawTable.recordOrder,
            ]);
            for (const rid of allRecordIds) {
              const oldParent = pre.parents.get(rid) ?? null;
              const newParent =
                rawTable.fields[fieldId] && rawTable.records[rid]
                  ? getRecordParentIdFromCells(rawTable.records[rid], fieldId)
                  : null;
              if (oldParent !== newParent) {
                changes.push({
                  recordId: rid,
                  fieldId,
                  oldParentRecordId: oldParent,
                  parentRecordId: newParent,
                });
              }
            }
            if (changes.length === 0) return;
            const base = injector.createInstance(FBase, model);
            this.fireEvent(this.Event.BaseHierarchyChanged, {
              base,
              table: new FBaseTable(model, commandService, pre.tableId, base),
              changes,
              source: pre.source,
            });
          })
        );

        return sub;
      })
    );
  }

  override createBase(data?: Partial<IBaseUnitData>, options?: ICreateUnitOptions): FBase {
    const model = this._univerInstanceService.createUnit<Partial<IBaseUnitData>, BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE,
      data ?? {},
      options
    );
    return this._injector.createInstance(FBase, model);
  }

  override getActiveBase(): FBase | null {
    const model = this._univerInstanceService.getCurrentUnitOfType<BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE
    );
    if (!model) return null;
    return this._injector.createInstance(FBase, model);
  }

  override getBase(unitId: string): FBase | null {
    const model = this._univerInstanceService.getUnit<BaseUnitModel>(
      unitId,
      UniverInstanceType.UNIVER_BASE
    );
    if (!model) return null;
    return this._injector.createInstance(FBase, model);
  }

  override getBases(): FBase[] {
    const units = this._univerInstanceService.getAllUnitsForType<BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE
    );
    return units.map((model) => this._injector.createInstance(FBase, model));
  }

  override importBaseXlsx(
    bytes: Uint8Array,
    options?: { id?: string; name?: string },
    createOptions?: ICreateUnitOptions
  ): FBase {
    const snapshot = importXlsxBytesToBase(bytes, options);
    return this.createBase(snapshot, createOptions);
  }

  override exportBaseXlsx(
    unitIdOrBase?: string | FBase,
    options?: { tableIds?: string[] }
  ): Uint8Array {
    if (unitIdOrBase instanceof FBase) {
      return unitIdOrBase.exportXlsx(options);
    }
    const target = unitIdOrBase ? this.getBase(unitIdOrBase) : this.getActiveBase();
    if (!target) {
      throw new Error('[UniverBases] No active or matching Base unit found for exportBaseXlsx().');
    }
    return target.exportXlsx(options);
  }

  override async importBaseToSnapshotAsync(
    file: File | Blob | Uint8Array | string,
    options?: IImportBaseExchangeOptions
  ): Promise<IBaseSnapshot | undefined> {
    const parsed = await readExchangeInput(file);
    const derivedName = options?.name ?? parsed.name?.replace(/\.[^.]+$/, '');
    if (parsed.kind === 'xlsx') {
      return importXlsxBytesToBase(parsed.bytes, {
        id: options?.id,
        name: derivedName,
      });
    }
    if (!parsed.text.trim()) return undefined;
    const table = importCsvToBaseTable(parsed.text, {
      tableName: derivedName || 'Imported Table',
      delimiter: parsed.delimiter,
    });
    return createDefaultBaseUnitData({
      id: options?.id || `base-${generateRandomId(6)}`,
      name: derivedName || 'Imported Base',
      activeTableId: table.id,
      activeViewId: table.activeViewId,
      tableOrder: [table.id],
      tables: { [table.id]: table },
    });
  }

  override async importBaseToUnitIdAsync(
    file: File | Blob | Uint8Array | string,
    options?: IImportBaseExchangeOptions
  ): Promise<string | undefined> {
    const snapshot = await this.importBaseToSnapshotAsync(file, options);
    if (!snapshot) return undefined;
    const created = this.createBase(snapshot);
    return created.getId();
  }

  override async exportBaseBySnapshotAsync(
    snapshot: IBaseSnapshot,
    format: ExchangeFormat = ExchangeFormat.XLSX,
    tableId?: string,
    options?: IExportBaseExchangeOptions
  ): Promise<File | undefined> {
    if (!snapshot) return undefined;
    const baseFileName = (options?.fileName || snapshot.name || 'base').replace(/\.[^.]+$/, '');
    if (format === ExchangeFormat.CSV || format === ExchangeFormat.TSV) {
      const delimiter = format === ExchangeFormat.TSV ? '\t' : ',';
      const ext = format === ExchangeFormat.TSV ? 'tsv' : 'csv';
      const mime = format === ExchangeFormat.TSV ? 'text/tab-separated-values' : 'text/csv';
      const text = exportBaseTableToCsv(snapshot, tableId, { delimiter });
      return createExportFile(text, `${baseFileName}.${ext}`, mime);
    }
    const bytes = exportBaseToXlsxBytes(snapshot, tableId ? { tableIds: [tableId] } : undefined);
    return createExportFile(
      bytes,
      `${baseFileName}.xlsx`,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
  }

  override async exportBaseByUnitIdAsync(
    unitId: string,
    format: ExchangeFormat = ExchangeFormat.XLSX,
    tableId?: string,
    options?: IExportBaseExchangeOptions
  ): Promise<File | undefined> {
    const base = this.getBase(unitId);
    if (!base) return undefined;
    return this.exportBaseBySnapshotAsync(base.save(), format, tableId, options);
  }

  override async transformBaseDataToSnapshotJsonAsync(
    baseData: IBaseSnapshot
  ): Promise<ISnapshotBlockJson> {
    const cloned = Tools.deepClone(baseData);
    const blocks: Record<string, string> = {};
    for (const tid of cloned.tableOrder) {
      if (cloned.tables[tid]) {
        blocks[tid] = JSON.stringify(cloned.tables[tid]);
      }
    }
    return {
      version: '1.6.3',
      unitType: UniverInstanceType.UNIVER_BASE,
      snapshot: cloned,
      blocks,
    };
  }

  override async transformSnapshotJsonToBaseDataAsync(
    json: ISnapshotBlockJsonResponse
  ): Promise<IBaseSnapshot> {
    if (json && typeof json === 'object' && 'snapshot' in json && json.snapshot) {
      return createDefaultBaseUnitData(Tools.deepClone(json.snapshot));
    }
    return createDefaultBaseUnitData(Tools.deepClone(json as IBaseSnapshot));
  }

  override setBaseIoAdapter(adapter: IBaseIoAdapter): void {
    this._injector.get(IBaseIoService).setAdapter(adapter);
  }

  override getBaseIoAdapter(): IBaseIoAdapter {
    return this._injector.get(IBaseIoService).getAdapter();
  }
}

FUniver.extend(FUniverBasesMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverBasesMixin {}
}
