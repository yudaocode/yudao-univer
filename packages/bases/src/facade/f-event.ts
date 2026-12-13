import { FEventName, type IEventBase } from '@univerjs/core/facade';
import type {
  BaseCellValue,
  BaseEventSource,
  IBaseHierarchyChange,
  IFieldSnapshot,
  IRecordSnapshot,
  ITableSnapshot,
  IViewSnapshot,
} from '@yudaocode/univer-bases';
import type { FBase } from './f-base';
import type { FBaseTable, FBaseTableField, FBaseTableRecord } from './f-base-entities';

export interface IBaseTableCreatedEventParams extends IEventBase {
  base: FBase;
  table?: ITableSnapshot;
  index?: number;
}

export interface IBeforeBaseTableCreateEventParams extends IEventBase {
  base: FBase;
  table?: ITableSnapshot;
  index?: number;
}

export interface IBaseTableFieldCreatedEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  field: IFieldSnapshot;
  index?: number;
  viewIndexes?: Record<string, number>;
}

export interface IBeforeBaseTableFieldCreateEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  field: IFieldSnapshot;
  index?: number;
  viewIndexes?: Record<string, number>;
}

export interface IBaseTableRecordCreatedEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  records: IRecordSnapshot[];
}

export interface IBeforeBaseTableRecordCreateEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  records: IRecordSnapshot[];
}

export interface IBaseTableViewCreatedEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  view: IViewSnapshot;
  index?: number;
}

export interface IBeforeBaseTableViewCreateEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  view: IViewSnapshot;
  index?: number;
}

export interface IBaseTableCellValueChangedEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  field: FBaseTableField;
  record: FBaseTableRecord;
  value: BaseCellValue;
}

export interface IBeforeBaseTableCellValueChangeEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  field: FBaseTableField;
  record: FBaseTableRecord;
  value: BaseCellValue;
}

export interface IBaseHierarchyChangedEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  changes: readonly IBaseHierarchyChange[];
  source: BaseEventSource;
}

export interface IBeforeBaseHierarchyChangeEventParams extends IEventBase {
  base: FBase;
  table: FBaseTable;
  changes: readonly IBaseHierarchyChange[];
  source: BaseEventSource;
}

export interface IFEventNameBasesMixin {
  readonly BaseTableCreated: 'BaseTableCreated';
  readonly BeforeBaseTableCreate: 'BeforeBaseTableCreate';
  readonly BaseTableFieldCreated: 'BaseTableFieldCreated';
  readonly BeforeBaseTableFieldCreate: 'BeforeBaseTableFieldCreate';
  readonly BaseTableRecordCreated: 'BaseTableRecordCreated';
  readonly BeforeBaseTableRecordCreate: 'BeforeBaseTableRecordCreate';
  readonly BaseTableViewCreated: 'BaseTableViewCreated';
  readonly BeforeBaseTableViewCreate: 'BeforeBaseTableViewCreate';
  readonly BaseTableCellValueChanged: 'BaseTableCellValueChanged';
  readonly BeforeBaseTableCellValueChange: 'BeforeBaseTableCellValueChange';
  readonly BaseHierarchyChanged: 'BaseHierarchyChanged';
  readonly BeforeBaseHierarchyChange: 'BeforeBaseHierarchyChange';
  readonly FormulaShapeResultChanged: 'FormulaShapeResultChanged';
}

export class FEventNameBasesMixin extends FEventName implements IFEventNameBasesMixin {
  override get BaseTableCreated(): 'BaseTableCreated' {
    return 'BaseTableCreated';
  }

  override get BeforeBaseTableCreate(): 'BeforeBaseTableCreate' {
    return 'BeforeBaseTableCreate';
  }

  override get BaseTableFieldCreated(): 'BaseTableFieldCreated' {
    return 'BaseTableFieldCreated';
  }

  override get BeforeBaseTableFieldCreate(): 'BeforeBaseTableFieldCreate' {
    return 'BeforeBaseTableFieldCreate';
  }

  override get BaseTableRecordCreated(): 'BaseTableRecordCreated' {
    return 'BaseTableRecordCreated';
  }

  override get BeforeBaseTableRecordCreate(): 'BeforeBaseTableRecordCreate' {
    return 'BeforeBaseTableRecordCreate';
  }

  override get BaseTableViewCreated(): 'BaseTableViewCreated' {
    return 'BaseTableViewCreated';
  }

  override get BeforeBaseTableViewCreate(): 'BeforeBaseTableViewCreate' {
    return 'BeforeBaseTableViewCreate';
  }

  override get BaseTableCellValueChanged(): 'BaseTableCellValueChanged' {
    return 'BaseTableCellValueChanged';
  }

  override get BeforeBaseTableCellValueChange(): 'BeforeBaseTableCellValueChange' {
    return 'BeforeBaseTableCellValueChange';
  }

  override get BaseHierarchyChanged(): 'BaseHierarchyChanged' {
    return 'BaseHierarchyChanged';
  }

  override get BeforeBaseHierarchyChange(): 'BeforeBaseHierarchyChange' {
    return 'BeforeBaseHierarchyChange';
  }

  override get FormulaShapeResultChanged(): 'FormulaShapeResultChanged' {
    return 'FormulaShapeResultChanged';
  }
}

export interface IBaseEventParamConfig {
  BaseTableCreated: IBaseTableCreatedEventParams;
  BeforeBaseTableCreate: IBeforeBaseTableCreateEventParams;
  BaseTableFieldCreated: IBaseTableFieldCreatedEventParams;
  BeforeBaseTableFieldCreate: IBeforeBaseTableFieldCreateEventParams;
  BaseTableRecordCreated: IBaseTableRecordCreatedEventParams;
  BeforeBaseTableRecordCreate: IBeforeBaseTableRecordCreateEventParams;
  BaseTableViewCreated: IBaseTableViewCreatedEventParams;
  BeforeBaseTableViewCreate: IBeforeBaseTableViewCreateEventParams;
  BaseTableCellValueChanged: IBaseTableCellValueChangedEventParams;
  BeforeBaseTableCellValueChange: IBeforeBaseTableCellValueChangeEventParams;
  BaseHierarchyChanged: IBaseHierarchyChangedEventParams;
  BeforeBaseHierarchyChange: IBeforeBaseHierarchyChangeEventParams;
}

FEventName.extend(FEventNameBasesMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEventName extends IFEventNameBasesMixin {}
  interface IEventParamConfig extends IBaseEventParamConfig {}
}
