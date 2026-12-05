import { type ICreateUnitOptions, UniverInstanceType } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  type BaseUnitModel,
  exportBaseToXlsxBytes,
  type IBaseIoAdapter,
  IBaseIoService,
  type IBaseUnitData,
  importXlsxBytesToBase,
} from '@yudaocode/univer-bases';
import { FBase } from './f-base';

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
   * Sets a custom pluggable Import / Export / Save IO adapter for Univer Bases.
   */
  setBaseIoAdapter(adapter: IBaseIoAdapter): void;

  /**
   * Gets the currently configured Univer Bases IO adapter.
   */
  getBaseIoAdapter(): IBaseIoAdapter;
}

export class FUniverBasesMixin extends FUniver implements IFUniverBasesMixin {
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
