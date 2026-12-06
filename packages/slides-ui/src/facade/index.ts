import { ISlideSelectionService } from '@yudaocode/univer-slides';
import { FSlideDeck } from '@yudaocode/univer-slides/facade';

export interface IFSlideDeckUIMixin {
  /**
   * Returns `true` when an inline shape/text box or table cell editor is currently active on the canvas.
   */
  isTextEditing(): boolean;

  /**
   * Commits and exits any active inline text or table-cell editing session on the presentation canvas.
   */
  endTextEditingAsync(): Promise<boolean>;
}

export class FSlideDeckUIMixin extends FSlideDeck implements IFSlideDeckUIMixin {
  override isTextEditing(): boolean {
    if (!this._injector.has(ISlideSelectionService)) return false;
    const state = this._injector.get(ISlideSelectionService).getState();
    return Boolean(state.editingElementId || state.editingTableCell);
  }

  override async endTextEditingAsync(): Promise<boolean> {
    if (!this._injector.has(ISlideSelectionService)) return false;
    const sel = this._injector.get(ISlideSelectionService);
    const state = sel.getState();
    const wasEditing = Boolean(state.editingElementId || state.editingTableCell);
    sel.setEditingElement(null);
    sel.setEditingTableCell(null);
    return wasEditing;
  }
}

FSlideDeck.extend(FSlideDeckUIMixin);

declare module '@yudaocode/univer-slides/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FSlideDeck extends IFSlideDeckUIMixin {}
}
