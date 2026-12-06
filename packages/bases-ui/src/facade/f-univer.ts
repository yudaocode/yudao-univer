import { FUniver } from '@univerjs/core/facade';
import { FBaseUI } from './f-base-ui';

export interface IFUniverBasesUIMixin {
  /**
   * Returns the Base UI facade for the current injector, sharing its selection, editor, and UI state services.
   */
  getBaseUI(): FBaseUI;
}

export class FUniverBasesUIMixin extends FUniver implements IFUniverBasesUIMixin {
  override getBaseUI(): FBaseUI {
    return this._injector.createInstance(FBaseUI);
  }
}

FUniver.extend(FUniverBasesUIMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverBasesUIMixin {}
}
