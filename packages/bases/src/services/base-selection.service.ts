import { createIdentifier, Disposable } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';

export type BaseModalType =
  | null
  | 'import'
  | 'export'
  | 'addField'
  | 'addView'
  | 'addWidget'
  | 'linkPicker';

export interface ILinkPickerSession {
  tableId: string;
  recordId: string;
  fieldId: string;
  linkedTableId: string;
  allowMultiple: boolean;
}

export interface IBaseSelectionState {
  selectedRecordIds: string[];
  activeRecordDrawerId: string | null;
  searchQuery: string;
  activeModal: BaseModalType;
  linkPickerSession: ILinkPickerSession | null;
  lastToastMessage: string | null;
}

export interface IBaseSelectionService {
  readonly state$: Observable<IBaseSelectionState>;
  getState(): IBaseSelectionState;
  setSelectedRecords(recordIds: string[]): void;
  toggleRecordSelected(recordId: string): void;
  clearSelection(): void;
  openRecordDrawer(recordId: string | null): void;
  setSearchQuery(query: string): void;
  openModal(modal: BaseModalType): void;
  openLinkPicker(session: ILinkPickerSession | null): void;
  notifyToast(message: string | null): void;
}

export const IBaseSelectionService = createIdentifier<IBaseSelectionService>(
  'univer.bases.selection.service'
);

export class BaseSelectionService extends Disposable implements IBaseSelectionService {
  private readonly _state$ = new BehaviorSubject<IBaseSelectionState>({
    selectedRecordIds: [],
    activeRecordDrawerId: null,
    searchQuery: '',
    activeModal: null,
    linkPickerSession: null,
    lastToastMessage: null,
  });

  readonly state$: Observable<IBaseSelectionState> = this._state$.asObservable();

  override dispose(): void {
    super.dispose();
    this._state$.complete();
  }

  getState(): IBaseSelectionState {
    return this._state$.getValue();
  }

  setSelectedRecords(recordIds: string[]): void {
    this._state$.next({
      ...this.getState(),
      selectedRecordIds: Array.from(new Set(recordIds)),
    });
  }

  toggleRecordSelected(recordId: string): void {
    const cur = this.getState().selectedRecordIds;
    const next = cur.includes(recordId)
      ? cur.filter((id) => id !== recordId)
      : [...cur, recordId];
    this.setSelectedRecords(next);
  }

  clearSelection(): void {
    this.setSelectedRecords([]);
  }

  openRecordDrawer(recordId: string | null): void {
    this._state$.next({
      ...this.getState(),
      activeRecordDrawerId: recordId,
    });
  }

  setSearchQuery(query: string): void {
    this._state$.next({
      ...this.getState(),
      searchQuery: query,
    });
  }

  openModal(modal: BaseModalType): void {
    this._state$.next({
      ...this.getState(),
      activeModal: modal,
      ...(modal !== 'linkPicker' ? { linkPickerSession: null } : {}),
    });
  }

  openLinkPicker(session: ILinkPickerSession | null): void {
    this._state$.next({
      ...this.getState(),
      activeModal: session ? 'linkPicker' : null,
      linkPickerSession: session,
    });
  }

  notifyToast(message: string | null): void {
    this._state$.next({
      ...this.getState(),
      lastToastMessage: message,
    });
  }
}
