import { type IRange, type IWorkbookData, Tools } from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  ApplySheetFilterViewCommand,
  cellCoordsToA1,
  evaluateFilterViewVisibleRows,
  type IFilterViewEvalResult,
  type ISheetFilterCriterion,
  type ISheetFilterView,
  type ISheetTemplateMetadata,
  ISheetTemplateService,
  letterToColIndex,
  parseA1Range,
  RemoveSheetFilterViewCommand,
  SaveSheetFilterViewCommand,
  YUDAO_SHEETS_FILTER_VIEWS,
} from '@yudaocode/univer-sheets';
import type { IFSheetFacadeHost } from './f-slicer-timeline-chart';

export interface ICreateSheetFilterViewOptions {
  name: string;
  range?: string | IRange | { getRange(): IRange };
  id?: string;
  createdBy?: string;
  criteriaByCol?: Record<number, ISheetFilterCriterion | Array<string | number>>;
  sortSpec?: ISheetFilterView['sortSpec'];
  activate?: boolean;
}

export function normalizeFilterViewRangeA1(
  rangeInput: string | IRange | { getRange(): IRange } | undefined,
  fallbackRangeA1 = 'A1:A1'
): string {
  if (!rangeInput) return fallbackRangeA1;
  if (typeof rangeInput === 'string') {
    const trimmed = rangeInput.trim();
    if (!trimmed) return fallbackRangeA1;
    const clean = trimmed.includes('!') ? trimmed.slice(trimmed.indexOf('!') + 1) : trimmed;
    const parsed = parseA1Range(clean);
    if (!parsed) return clean;
    const startA1 = cellCoordsToA1(parsed.startRow, parsed.startColumn);
    const endA1 = cellCoordsToA1(parsed.endRow, parsed.endColumn);
    return `${startA1}:${endA1}`;
  }
  const rawRange: IRange =
    typeof (rangeInput as { getRange?: () => IRange }).getRange === 'function'
      ? (rangeInput as { getRange(): IRange }).getRange()
      : (rangeInput as IRange);
  const sr = Math.max(0, Math.floor(rawRange.startRow ?? 0));
  const sc = Math.max(0, Math.floor(rawRange.startColumn ?? 0));
  const er = Math.max(sr, Math.floor(rawRange.endRow ?? sr));
  const ec = Math.max(sc, Math.floor(rawRange.endColumn ?? sc));
  return `${cellCoordsToA1(sr, sc)}:${cellCoordsToA1(er, ec)}`;
}

export function ensureFilterViewsHydratedOnService(host: IFSheetFacadeHost): ISheetTemplateMetadata {
  const tplSvc = host.getInjector().get(ISheetTemplateService);
  const unitId = host.getId();
  const meta = tplSvc.getTemplateMetadata(unitId);
  if (meta.filterViews && meta.filterViews.length > 0) {
    return meta;
  }

  const wb = host.getWorkbook();
  const snap =
    (wb as unknown as { _snapshot?: IWorkbookData & Record<string, any> })._snapshot ??
    (wb.save() as IWorkbookData & Record<string, any>);
  if (!snap) return meta;

  let restoredViews: ISheetFilterView[] = [];
  const restoredActiveMap: Record<string, string | null> = {
    ...(meta.activeFilterViewBySheet ?? {}),
  };

  const inlineMeta = snap.__templateMetadata as Partial<ISheetTemplateMetadata> | undefined;
  if (Array.isArray(inlineMeta?.filterViews) && inlineMeta.filterViews.length > 0) {
    restoredViews = Tools.deepClone(inlineMeta.filterViews);
    if (inlineMeta.activeFilterViewBySheet) {
      Object.assign(restoredActiveMap, inlineMeta.activeFilterViewBySheet);
    }
  }

  if (restoredViews.length === 0 && Array.isArray(snap.resources)) {
    const fvRes = snap.resources.find((r) => r?.name === YUDAO_SHEETS_FILTER_VIEWS);
    if (fvRes?.data) {
      try {
        const parsed = JSON.parse(fvRes.data);
        if (Array.isArray(parsed)) {
          restoredViews = parsed as ISheetFilterView[];
        }
      } catch {
        // Ignore malformed resource JSON
      }
    }
    if (restoredViews.length === 0) {
      const tplRes = snap.resources.find(
        (r) =>
          r?.name === 'SHEET_TEMPLATE_METADATA_PLUGIN' ||
          r?.name === 'YUDAO_SHEET_TEMPLATE_META'
      );
      if (tplRes?.data) {
        try {
          const parsedMeta = JSON.parse(tplRes.data) as ISheetTemplateMetadata;
          if (Array.isArray(parsedMeta?.filterViews)) {
            restoredViews = parsedMeta.filterViews;
          }
          if (parsedMeta?.activeFilterViewBySheet) {
            Object.assign(restoredActiveMap, parsedMeta.activeFilterViewBySheet);
          }
        } catch {
          // Ignore malformed resource JSON
        }
      }
    }
  }

  if (restoredViews.length > 0) {
    for (const fv of restoredViews) {
      if (fv.isActive && restoredActiveMap[fv.sheetId] === undefined) {
        restoredActiveMap[fv.sheetId] = fv.id;
      }
    }
    const nextMeta: ISheetTemplateMetadata = {
      ...meta,
      filterViews: Tools.deepClone(restoredViews),
      ...(Object.keys(restoredActiveMap).length > 0
        ? { activeFilterViewBySheet: restoredActiveMap }
        : {}),
    };
    tplSvc.setTemplateMetadata(unitId, nextMeta);
    return tplSvc.getTemplateMetadata(unitId);
  }

  return meta;
}

export function collectWorkbookFilterViewsWithResourceFallback(
  host: IFSheetFacadeHost,
  sheetId?: string
): ISheetFilterView[] {
  const meta = ensureFilterViewsHydratedOnService(host);
  const activeMap = meta.activeFilterViewBySheet ?? {};
  const all = (meta.filterViews ?? []).map((fv) => ({
    ...Tools.deepClone(fv),
    isActive:
      activeMap[fv.sheetId] !== undefined
        ? activeMap[fv.sheetId] === fv.id
        : Boolean(fv.isActive),
  }));
  return sheetId ? all.filter((v) => v.sheetId === sheetId) : all;
}

export function resolveSheetActiveFilterViewId(
  host: IFSheetFacadeHost,
  sheetId: string
): string | null {
  const meta = ensureFilterViewsHydratedOnService(host);
  const explicit = meta.activeFilterViewBySheet?.[sheetId];
  if (explicit !== undefined) {
    if (!explicit) return null;
    const exists = (meta.filterViews ?? []).some(
      (v) => v.sheetId === sheetId && v.id === explicit
    );
    return exists ? explicit : null;
  }
  const activeHit = (meta.filterViews ?? []).find((v) => v.sheetId === sheetId && v.isActive);
  return activeHit ? activeHit.id : null;
}

function normalizeIncomingFilterCriterion(
  raw:
    | ISheetFilterCriterion
    | Array<string | number>
    | Record<string, any>
    | null
    | undefined
): ISheetFilterCriterion | Array<string | number> | null {
  if (raw === null || raw === undefined) return null;
  if (Array.isArray(raw)) {
    return [...raw];
  }
  if (typeof raw !== 'object') return null;

  const anyCrit = raw as Record<string, any>;
  if (anyCrit.filters) {
    const filterList = Array.isArray(anyCrit.filters)
      ? anyCrit.filters
      : Array.isArray(anyCrit.filters.filters)
        ? anyCrit.filters.filters
        : undefined;
    if (filterList) {
      return { values: [...filterList] };
    }
  }
  if (anyCrit.customFilters) {
    const cfList = Array.isArray(anyCrit.customFilters)
      ? anyCrit.customFilters
      : Array.isArray(anyCrit.customFilters.customFilters)
        ? anyCrit.customFilters.customFilters
        : undefined;
    if (cfList && cfList.length > 0 && cfList[0]) {
      const first = cfList[0];
      return {
        operator: (first.operator ?? 'equal') as ISheetFilterCriterion['operator'],
        threshold: first.val ?? first.value,
        value: first.val ?? first.value,
      };
    }
  }
  return Tools.deepClone(raw as ISheetFilterCriterion);
}

/**
 * Facade wrapper for an independent collaborator worksheet Filter View (`<customSheetView>`).
 * Extends `FBase` so `dispose()`, `disposeWithMe()`, and `ensureNotDisposed()` are available.
 */
export class FSheetFilterView extends FBase {
  private readonly _host: IFSheetFacadeHost;
  private readonly _viewId: string;
  private _cache: ISheetFilterView;

  constructor(host: IFSheetFacadeHost, initialView: ISheetFilterView) {
    super();
    this._host = host;
    this._viewId = initialView.id;
    this._cache = Tools.deepClone(initialView);
  }

  private _syncFromStore(): ISheetFilterView {
    const hit = collectWorkbookFilterViewsWithResourceFallback(this._host).find(
      (v) => v.id === this._viewId
    );
    if (hit) {
      this._cache = hit;
    }
    return this._cache;
  }

  private _resolveAbsoluteColumnIndex(colOffsetOrIndex: number | string): number {
    const rng = this.getRange();
    if (typeof colOffsetOrIndex === 'string') {
      const trimmed = colOffsetOrIndex.trim();
      if (/^[A-Za-z]+$/.test(trimmed)) {
        return letterToColIndex(trimmed.toUpperCase());
      }
      const parsedNum = Number(trimmed);
      if (Number.isFinite(parsedNum)) {
        colOffsetOrIndex = parsedNum;
      } else {
        return rng.startColumn;
      }
    }
    const col = Math.max(0, Math.floor(colOffsetOrIndex));
    if (rng.startColumn > 0 && col < rng.startColumn) {
      return rng.startColumn + col;
    }
    return col;
  }

  private _persistUpdatedView(nextView: ISheetFilterView): void {
    this.ensureNotDisposed();
    const wasActive = this.isActive();
    this._cache = Tools.deepClone(nextView);
    this._host.getCommandService().syncExecuteCommand(SaveSheetFilterViewCommand.id, {
      unitId: this._host.getId(),
      view: Tools.deepClone(nextView),
    });
    if (wasActive) {
      this._host.getCommandService().syncExecuteCommand(ApplySheetFilterViewCommand.id, {
        unitId: this._host.getId(),
        sheetId: nextView.sheetId,
        viewId: nextView.id,
      });
    }
  }

  getId(): string {
    this.ensureNotDisposed();
    return this._viewId;
  }

  public override ensureNotDisposed(): void {
    super.ensureNotDisposed();
  }

  getSheetId(): string {
    this.ensureNotDisposed();
    return this._syncFromStore().sheetId;
  }

  getName(): string {
    this.ensureNotDisposed();
    return this._syncFromStore().name;
  }

  setName(name: string): this {
    this.ensureNotDisposed();
    const trimmed = String(name ?? '').trim();
    if (!trimmed) {
      throw new Error('Filter view name must not be empty.');
    }
    const cur = this._syncFromStore();
    this._persistUpdatedView({
      ...cur,
      name: trimmed,
    });
    return this;
  }

  getRange(): IRange {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    const parsed = parseA1Range(cur.range);
    if (parsed) return parsed;
    const sheet = this._host.getWorkbook().getSheetBySheetId(cur.sheetId);
    const maxR = Math.max(0, (sheet?.getRowCount() ?? 1) - 1);
    const maxC = Math.max(0, (sheet?.getColumnCount() ?? 1) - 1);
    return {
      startRow: 0,
      startColumn: 0,
      endRow: maxR,
      endColumn: maxC,
    };
  }

  getRangeA1(): string {
    this.ensureNotDisposed();
    return normalizeFilterViewRangeA1(this._syncFromStore().range);
  }

  setRange(range: string | IRange | { getRange(): IRange }): this {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    const nextRangeA1 = normalizeFilterViewRangeA1(range, cur.range);
    this._persistUpdatedView({
      ...cur,
      range: nextRangeA1,
    });
    return this;
  }

  getColumnCriteria(
    colOffsetOrIndex: number | string
  ): ISheetFilterCriterion | Array<string | number> | undefined {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    const absCol = this._resolveAbsoluteColumnIndex(colOffsetOrIndex);
    const hit = cur.criteriaByCol?.[absCol];
    return hit ? Tools.deepClone(hit) : undefined;
  }

  setColumnCriteria(
    colOffsetOrIndex: number | string,
    criteria:
      | ISheetFilterCriterion
      | Array<string | number>
      | Record<string, any>
      | null
      | undefined
  ): this {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    const absCol = this._resolveAbsoluteColumnIndex(colOffsetOrIndex);
    const nextCriteriaByCol = Tools.deepClone(cur.criteriaByCol ?? {});
    const normalized = normalizeIncomingFilterCriterion(criteria);
    if (normalized === null) {
      delete nextCriteriaByCol[absCol];
    } else {
      nextCriteriaByCol[absCol] = normalized;
    }
    this._persistUpdatedView({
      ...cur,
      criteriaByCol: nextCriteriaByCol,
    });
    return this;
  }

  removeColumnCriteria(colOffsetOrIndex: number | string): this {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    const absCol = this._resolveAbsoluteColumnIndex(colOffsetOrIndex);
    const nextCriteriaByCol = Tools.deepClone(cur.criteriaByCol ?? {});
    delete nextCriteriaByCol[absCol];
    this._persistUpdatedView({
      ...cur,
      criteriaByCol: nextCriteriaByCol,
    });
    return this;
  }

  clearCriteria(): this {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    this._persistUpdatedView({
      ...cur,
      criteriaByCol: {},
    });
    return this;
  }

  getSortSpec(): ISheetFilterView['sortSpec'] | undefined {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    return cur.sortSpec ? Tools.deepClone(cur.sortSpec) : undefined;
  }

  setSortSpec(sortSpec: ISheetFilterView['sortSpec'] | null | undefined): this {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    const next: ISheetFilterView = {
      ...cur,
    };
    if (!sortSpec) {
      delete next.sortSpec;
    } else {
      const absCol = this._resolveAbsoluteColumnIndex(sortSpec.colIndex);
      const isDesc = sortSpec.order === 'desc' || sortSpec.ascending === false;
      next.sortSpec = {
        colIndex: absCol,
        order: isDesc ? 'desc' : 'asc',
        ascending: !isDesc,
      };
    }
    this._persistUpdatedView(next);
    return this;
  }

  isActive(): boolean {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    return resolveSheetActiveFilterViewId(this._host, cur.sheetId) === this._viewId;
  }

  evaluate(): IFilterViewEvalResult {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    const sheet =
      this._host.getWorkbook().getSheetBySheetId(cur.sheetId) ??
      this._host.getWorkbook().getActiveSheet();
    return evaluateFilterViewVisibleRows(
      sheet?.getConfig() ?? {},
      cur,
      this._host.getWorkbook().save().styles
    );
  }

  getVisibleRows(): number[] {
    return this.evaluate().visibleRows;
  }

  getFilteredOutRows(): number[] {
    return this.evaluate().hiddenRows;
  }

  activate(): boolean {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    return this._host.getCommandService().syncExecuteCommand(ApplySheetFilterViewCommand.id, {
      unitId: this._host.getId(),
      sheetId: cur.sheetId,
      viewId: this._viewId,
    });
  }

  deactivate(): boolean {
    this.ensureNotDisposed();
    const cur = this._syncFromStore();
    if (!this.isActive()) return true;
    return this._host.getCommandService().syncExecuteCommand(ApplySheetFilterViewCommand.id, {
      unitId: this._host.getId(),
      sheetId: cur.sheetId,
      viewId: null,
    });
  }

  delete(): boolean {
    this.ensureNotDisposed();
    return this._host.getCommandService().syncExecuteCommand(RemoveSheetFilterViewCommand.id, {
      unitId: this._host.getId(),
      viewId: this._viewId,
    });
  }

  remove(): boolean {
    return this.delete();
  }

  toJSON(): ISheetFilterView {
    this.ensureNotDisposed();
    const cur = Tools.deepClone(this._syncFromStore());
    cur.isActive = this.isActive();
    return cur;
  }
}
