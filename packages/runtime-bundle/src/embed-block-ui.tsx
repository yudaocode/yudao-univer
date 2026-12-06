import type { ICellData, IDocumentData, IWorkbookData } from '@univerjs/core';
import { type IBaseUnitData, queryBaseTableView } from '@yudaocode/univer-bases';
import {
  exportBoardToSvg,
  type IBoardFrameElement,
  type IBoardUnitData,
} from '@yudaocode/univer-boards';
import { listDocTables } from '@yudaocode/univer-docs';
import type { IPdfTableElement, IPdfUnitData } from '@yudaocode/univer-pdfs';
import { evaluateBasicSheetFormulas, parseA1Range } from '@yudaocode/univer-sheets';
import { type ISlideUnitData, renderSlidePageToSvg } from '@yudaocode/univer-slides';
import React, { useEffect, useMemo, useState } from 'react';
import { flushSync } from 'react-dom';
import { createRoot, type Root } from 'react-dom/client';
import {
  type EmbedDisplayTarget,
  FEmbed,
  formatUnitResourceRef,
  getSharedEmbedRegistry,
  type IEmbedRecord,
  type IEmbedRegistry,
  type IRegisteredEmbedUnit,
} from './embed-manager';
import { deepCloneSnapshot, extractDocParagraphs } from './history-compare';
import type { DesignerType } from './types';

export const EMBED_SOURCE_UNIT_BADGES: Readonly<
  Record<
    DesignerType,
    {
      label: string;
      color: string;
      bg: string;
      border: string;
    }
  >
> = {
  excel: { label: '表格', color: '#15803d', bg: '#f0fdf4', border: '#bbf7d0' },
  word: { label: '文档', color: '#1d4ed8', bg: '#eff6ff', border: '#bfdbfe' },
  slides: { label: '演示', color: '#c2410c', bg: '#fff7ed', border: '#fed7aa' },
  bases: { label: '多维表', color: '#6d28d9', bg: '#f5f3ff', border: '#ddd6fe' },
  boards: { label: '白板', color: '#0e7490', bg: '#ecfeff', border: '#a5f3fc' },
  pdf: { label: 'PDF', color: '#b91c1c', bg: '#fef2f2', border: '#fecaca' },
};

export interface IEmbedSubTargetOption {
  value: string;
  label: string;
}

export interface IEmbedResolvedViewPayload {
  embedId: string;
  resourceRef: string;
  targetUnitId: string;
  targetUnitType: DesignerType;
  unitName: string;
  persistedDisplayTarget?: string;
  localNavigation?: string;
  effectiveTarget?: string;
  formula?: string;
  formulaResult?: unknown;
  refreshCount: number;
  availableTargets: IEmbedSubTargetOption[];
  grid?: unknown[][];
  excerpt?: string;
  elementCount?: number;
  svgPreview?: string;
  svgDataUri?: string;
}

export interface IEmbedBlockViewProps {
  embed?: FEmbed;
  record?: IEmbedRecord;
  embedId?: string;
  registry?: IEmbedRegistry;
  defaultActivatedInPlace?: boolean;
  defaultFullscreen?: boolean;
  onActivateInPlaceChange?: (active: boolean) => void;
  onFullscreenChange?: (fullscreen: boolean) => void;
  onDisplayTargetCommit?: (displayTarget: string | undefined) => void;
}

export interface IMountEmbedBlockViewOptions extends IEmbedBlockViewProps {}

export interface IEmbedBlockViewState {
  activatedInPlace: boolean;
  fullscreen: boolean;
  localNavigation?: string;
  payload: IEmbedResolvedViewPayload;
}

export interface IEmbedBlockViewHandle {
  navigateLocal(target: string | undefined): void;
  setDisplayTarget(target: string | undefined): void;
  setActivatedInPlace(active: boolean): void;
  setFullscreen(fullscreen: boolean): void;
  refresh(): void;
  getState(): IEmbedBlockViewState;
  getElement(): React.ReactElement;
  dispose(): void;
}

export interface IEmbedTargetPickerResult {
  resourceRef: string;
  targetUnitId: string;
  targetUnitType: DesignerType;
  displayTarget?: string;
  formula?: string;
}

export interface IEmbedTargetPickerModalProps {
  registry?: IEmbedRegistry;
  hostUnitId?: string;
  defaultFilterType?: 'all' | DesignerType;
  defaultUnitId?: string;
  defaultDisplayTarget?: string;
  defaultFormula?: string;
  onConfirm?: (result: IEmbedTargetPickerResult) => void;
  onCancel?: () => void;
}

export interface IOpenEmbedTargetPickerOptions extends IEmbedTargetPickerModalProps {
  container?: HTMLElement;
}

export interface IEmbedTargetPickerHandle {
  readonly promise: Promise<IEmbedTargetPickerResult | null>;
  setFilterType(filterType: 'all' | DesignerType): void;
  selectUnit(unitId: string): void;
  setDisplayTarget(target: string | undefined): void;
  setFormula(formula: string | undefined): void;
  confirm(): IEmbedTargetPickerResult;
  cancel(): void;
  getElement(): React.ReactElement;
  dispose(): void;
}

function encodeSvgDataUri(svg: string): string {
  const bytes = new TextEncoder().encode(svg);
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return `data:image/svg+xml;base64,${btoa(binary)}`;
}

export function listUnitAvailableEmbedTargets(
  unit: IRegisteredEmbedUnit | undefined
): IEmbedSubTargetOption[] {
  if (!unit || !unit.snapshot || typeof unit.snapshot !== 'object') return [];

  if (unit.unitType === 'excel') {
    const wb = unit.snapshot as Partial<IWorkbookData>;
    const sheets = wb.sheets ?? {};
    const ids = wb.sheetOrder?.length ? wb.sheetOrder : Object.keys(sheets);
    return ids
      .map((sid) => {
        const sh = sheets[sid];
        if (!sh) return null;
        const name = sh.name || sid;
        return { value: `${name}!A1:E10`, label: `工作表 · ${name}` };
      })
      .filter((x): x is IEmbedSubTargetOption => Boolean(x));
  }

  if (unit.unitType === 'bases') {
    const base = unit.snapshot as IBaseUnitData;
    const tables = base.tables ?? {};
    const ids = base.tableOrder?.length ? base.tableOrder : Object.keys(tables);
    const opts: IEmbedSubTargetOption[] = [];
    for (const tid of ids) {
      const tbl = tables[tid];
      if (!tbl) continue;
      opts.push({ value: tbl.id, label: `数据表 · ${tbl.name}` });
      for (const vid of tbl.viewOrder ?? Object.keys(tbl.views ?? {})) {
        const v = tbl.views?.[vid];
        if (v) {
          opts.push({
            value: `${tbl.id}::${v.id}`,
            label: `${tbl.name} / ${v.name}`,
          });
        }
      }
    }
    return opts;
  }

  if (unit.unitType === 'slides') {
    const deck = unit.snapshot as ISlideUnitData;
    const order = deck.slideOrder?.length ? deck.slideOrder : Object.keys(deck.slides ?? {});
    return order
      .map((sid, idx) => {
        const slide = deck.slides?.[sid];
        if (!slide) return null;
        return {
          value: sid,
          label: `第 ${idx + 1} 页 · ${slide.title || sid}`,
        };
      })
      .filter((x): x is IEmbedSubTargetOption => Boolean(x));
  }

  if (unit.unitType === 'boards') {
    const board = unit.snapshot as IBoardUnitData;
    const frames = Object.values(board.elements ?? {}).filter(
      (el): el is IBoardFrameElement => Boolean(el && el.type === 'frame' && !el.hidden)
    );
    return frames.map((f) => ({
      value: f.id,
      label: `画框 · ${f.title || f.id}`,
    }));
  }

  if (unit.unitType === 'pdf') {
    const pdf = unit.snapshot as IPdfUnitData;
    const order = pdf.document?.pageOrder ?? Object.keys(pdf.document?.pages ?? {});
    return order.map((pid, idx) => ({
      value: pid,
      label: `第 ${idx + 1} 页 (${pid})`,
    }));
  }

  if (unit.unitType === 'word') {
    const doc = unit.snapshot as Partial<IDocumentData>;
    const tables = listDocTables(doc);
    return tables.map((t, idx) => ({
      value: t.tableId,
      label: `文档表格 #${idx + 1} (${t.tableId})`,
    }));
  }

  return [];
}

function buildLiveEmbedViewPayload(
  registry: IEmbedRegistry,
  embedFacade: FEmbed | undefined,
  fallbackRecord: IEmbedRecord | undefined,
  localNavOverride?: string
): IEmbedResolvedViewPayload {
  const embedId = embedFacade?.id ?? fallbackRecord?.id ?? '';
  const liveRecord = (embedId ? registry.getEmbed(embedId) : undefined) ?? fallbackRecord;
  if (!liveRecord) {
    throw new Error(`Embed record "${embedId}" could not be resolved.`);
  }

  const unit = registry.getUnit(liveRecord.targetUnitId);
  const availableTargets = listUnitAvailableEmbedTargets(unit);
  const localNavigation =
    localNavOverride !== undefined
      ? localNavOverride
      : embedFacade
        ? embedFacade.getLocalNavigation()
        : registry.getEmbedLocalNavigation(liveRecord.id);
function formatEmbedDisplayTargetString(target: EmbedDisplayTarget | undefined): string | undefined {
  if (target === undefined) return undefined;
  if (typeof target === 'string') return target;
  if ('subUnitId' in target && typeof target.subUnitId === 'string') return target.subUnitId;
  if ('pageId' in target && typeof target.pageId === 'string') return target.pageId;
  if ('tableId' in target && typeof target.tableId === 'string' && target.tableId) {
    return target.viewId ? `${target.tableId}::${target.viewId}` : target.tableId;
  }
  if ('dashboardId' in target && typeof target.dashboardId === 'string' && target.dashboardId) {
    return target.dashboardId;
  }
  return undefined;
}

  const persistedDisplayTarget = formatEmbedDisplayTargetString(liveRecord.displayTarget);
  const effectiveTarget = localNavigation || persistedDisplayTarget;

  let formulaResult: unknown;
  if (liveRecord.formula && liveRecord.formula.trim()) {
    formulaResult = embedFacade
      ? embedFacade.getFormulaResult()
      : registry.evaluateCrossUnitFormula(liveRecord.formula);
  } else if (liveRecord.resolvedPreview.value !== undefined) {
    formulaResult = liveRecord.resolvedPreview.value;
  }

  let grid = liveRecord.resolvedPreview.grid
    ? deepCloneSnapshot(liveRecord.resolvedPreview.grid)
    : undefined;
  let excerpt = liveRecord.resolvedPreview.excerpt;
  let elementCount = liveRecord.resolvedPreview.elementCount;
  let svgPreview: string | undefined;

  if (unit && unit.snapshot && typeof unit.snapshot === 'object') {
    if (unit.unitType === 'excel') {
      const wb = unit.snapshot as Partial<IWorkbookData>;
      const sheets = wb.sheets ?? {};
      const targetStr = effectiveTarget ?? '';
      const bangIdx = targetStr.indexOf('!');
      const sheetQualifier = bangIdx > 0 ? targetStr.slice(0, bangIdx).replace(/^'|'$/g, '') : targetStr;
      const rangeToken = bangIdx > 0 ? targetStr.slice(bangIdx + 1) : 'A1:E10';
      const sheet =
        sheets[sheetQualifier] ??
        Object.values(sheets).find((s) => s?.id === sheetQualifier || s?.name === sheetQualifier) ??
        sheets[wb.sheetOrder?.[0] ?? Object.keys(sheets)[0]];

      if (sheet) {
        const clonedCells = deepCloneSnapshot(sheet.cellData ?? {}) as Record<
          number,
          Record<number, ICellData>
        >;
        evaluateBasicSheetFormulas(clonedCells, undefined, sheet.mergeData);
        const parsedRange = parseA1Range(rangeToken) ?? {
          startRow: 0,
          endRow: 5,
          startColumn: 0,
          endColumn: 3,
        };
        const builtGrid: unknown[][] = [];
        let maxNonEmptyRow = -1;
        let maxNonEmptyCol = -1;
        for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
          const rowArr: unknown[] = [];
          for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
            const v = clonedCells[r]?.[c]?.v ?? '';
            if (v !== '' && v !== null && v !== undefined) {
              maxNonEmptyRow = Math.max(maxNonEmptyRow, r - parsedRange.startRow);
              maxNonEmptyCol = Math.max(maxNonEmptyCol, c - parsedRange.startColumn);
            }
            rowArr.push(v);
          }
          builtGrid.push(rowArr);
        }
        if (maxNonEmptyRow >= 0 && maxNonEmptyCol >= 0) {
          grid = builtGrid
            .slice(0, maxNonEmptyRow + 1)
            .map((row) => row.slice(0, maxNonEmptyCol + 1));
        } else if (!grid) {
          grid = builtGrid.slice(0, 3).map((r) => r.slice(0, 3));
        }
      }
    } else if (unit.unitType === 'bases') {
      const base = unit.snapshot as IBaseUnitData;
      const [tblToken, viewToken] = (effectiveTarget ?? '').split('::').map((s) => s.trim());
      const tbl =
        (tblToken
          ? base.tables?.[tblToken] ??
            Object.values(base.tables ?? {}).find((t) => t?.name === tblToken)
          : undefined) ??
        base.tables?.[base.activeTableId] ??
        Object.values(base.tables ?? {})[0];
      if (tbl) {
        const q = queryBaseTableView(base, tbl.id, viewToken || tbl.activeViewId);
        grid = [
          q.visibleFields.map((f) => f.name),
          ...q.rows.slice(0, 12).map((row) =>
            q.visibleFields.map((f) => row.displayValues[f.id] ?? '')
          ),
        ];
      }
    } else if (unit.unitType === 'word') {
      const doc = unit.snapshot as Partial<IDocumentData>;
      const paras = extractDocParagraphs(doc);
      if (paras.length > 0) {
        excerpt = paras.slice(0, 6).join('\n');
      }
    } else if (unit.unitType === 'pdf') {
      const pdf = unit.snapshot as IPdfUnitData;
      const pid =
        effectiveTarget && pdf.document?.pages?.[effectiveTarget]
          ? effectiveTarget
          : pdf.document?.pageOrder?.[0];
      if (pid) {
        const els = Object.values(pdf.editState?.elementsByPage?.[pid] ?? {}).filter(
          (e) => e && !e.hidden
        );
        elementCount = els.length;
        const tbl = els.find((e): e is IPdfTableElement => e.type === 'table');
        if (tbl && tbl.rows?.length) {
          grid = [
            (tbl.columns ?? []).map((c) => c.header),
            ...tbl.rows.slice(0, 8),
          ];
        }
        const texts = els
          .map((e) => ('content' in e && typeof e.content === 'string' ? e.content : ''))
          .filter(Boolean);
        if (texts.length > 0) {
          excerpt = texts.join(' · ');
        }
      }
    } else if (unit.unitType === 'slides') {
      const deck = unit.snapshot as ISlideUnitData;
      const order = deck.slideOrder ?? Object.keys(deck.slides ?? {});
      const targetSlideId =
        effectiveTarget && deck.slides?.[effectiveTarget]
          ? effectiveTarget
          : deck.activeSlideId || order[0];
      const slide = targetSlideId ? deck.slides?.[targetSlideId] : undefined;
      if (slide) {
        const slideIdx = Math.max(0, order.indexOf(slide.id));
        elementCount = Object.values(slide.elements ?? {}).filter((e) => e && !e.hidden).length;
        svgPreview = renderSlidePageToSvg(slide, deck, slideIdx + 1);
      }
    } else if (unit.unitType === 'boards') {
      const board = unit.snapshot as IBoardUnitData;
      const frameId =
        effectiveTarget && board.elements?.[effectiveTarget]?.type === 'frame'
          ? effectiveTarget
          : undefined;
      elementCount = Object.values(board.elements ?? {}).filter((e) => e && !e.hidden).length;
      svgPreview = exportBoardToSvg(board, frameId ? { frameId } : undefined);
    }
  }

  return {
    embedId: liveRecord.id,
    resourceRef: liveRecord.resourceRef,
    targetUnitId: liveRecord.targetUnitId,
    targetUnitType: liveRecord.targetUnitType,
    unitName: unit?.name || liveRecord.targetUnitId,
    persistedDisplayTarget,
    localNavigation,
    effectiveTarget,
    formula: liveRecord.formula,
    formulaResult,
    refreshCount: liveRecord.refreshCount,
    availableTargets,
    grid,
    excerpt,
    elementCount,
    svgPreview,
    svgDataUri: svgPreview ? encodeSvgDataUri(svgPreview) : undefined,
  };
}

const UnitTypeIcon: React.FC<{ unitType: DesignerType }> = ({ unitType }) => {
  if (unitType === 'excel' || unitType === 'bases') {
    return (
      <svg
        width="13"
        height="13"
        viewBox="0 0 16 16"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.6"
        aria-hidden="true"
      >
        <rect x="2" y="2.5" width="12" height="11" rx="2" />
        <path d="M2 6.5h12M6.5 2.5v11" />
      </svg>
    );
  }
  if (unitType === 'slides' || unitType === 'boards') {
    return (
      <svg
        width="13"
        height="13"
        viewBox="0 0 16 16"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.6"
        aria-hidden="true"
      >
        <rect x="2" y="3" width="12" height="9" rx="1.8" />
        <path d="M5.5 14h5M8 12v2" />
      </svg>
    );
  }
  return (
    <svg
      width="13"
      height="13"
      viewBox="0 0 16 16"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.6"
      aria-hidden="true"
    >
      <path d="M4 2h5.5L13 5.5V14H4V2z" />
      <path d="M9.5 2v3.5H13M6 8.5h5M6 11h3.5" />
    </svg>
  );
};

interface IEmbedBlockPureViewProps {
  state: IEmbedBlockViewState;
  onNavigateLocal: (target: string | undefined) => void;
  onRefresh: () => void;
  onToggleActivate: () => void;
  onToggleFullscreen: () => void;
}

export const EmbedBlockPureView: React.FC<IEmbedBlockPureViewProps> = ({
  state,
  onNavigateLocal,
  onRefresh,
  onToggleActivate,
  onToggleFullscreen,
}) => {
  const { payload, activatedInPlace, fullscreen } = state;
  const badge = EMBED_SOURCE_UNIT_BADGES[payload.targetUnitType];

  const renderBodyContent = () => {
    if (
      (payload.targetUnitType === 'excel' || payload.targetUnitType === 'bases') &&
      payload.grid &&
      payload.grid.length > 0
    ) {
      return (
        <div style={{ overflowX: 'auto' }}>
          <table
            data-embed-preview-grid="true"
            style={{
              width: '100%',
              borderCollapse: 'collapse',
              fontSize: 12,
              color: '#0f172a',
            }}
          >
            <tbody>
              {payload.grid.map((row, rIdx) => (
                <tr key={rIdx}>
                  {row.map((cell, cIdx) => {
                    const Tag = rIdx === 0 ? 'th' : 'td';
                    return (
                      <Tag
                        key={cIdx}
                        style={{
                          border: '1px solid #e2e8f0',
                          padding: '5px 8px',
                          background: rIdx === 0 ? '#f8fafc' : '#ffffff',
                          fontWeight: rIdx === 0 ? 600 : 400,
                          textAlign: typeof cell === 'number' ? 'right' : 'left',
                        }}
                      >
                        {cell === null || cell === undefined ? '' : String(cell)}
                      </Tag>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );
    }

    if (
      (payload.targetUnitType === 'slides' || payload.targetUnitType === 'boards') &&
      payload.svgDataUri
    ) {
      return (
        <div
          data-embed-preview-vector="true"
          style={{
            display: 'flex',
            flexDirection: 'column',
            gap: 8,
          }}
        >
          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              fontSize: 11.5,
              color: '#475569',
            }}
          >
            <span>目标范围: {payload.effectiveTarget || '默认视图'}</span>
            <span>画布元素数: {payload.elementCount ?? 0}</span>
          </div>
          <div
            style={{
              border: '1px solid #e2e8f0',
              borderRadius: 6,
              background: '#f8fafc',
              padding: 8,
              textAlign: 'center',
            }}
          >
            <img
              src={payload.svgDataUri}
              alt={`${badge.label}矢量预览`}
              style={{
                maxWidth: '100%',
                maxHeight: fullscreen ? '70vh' : 240,
                objectFit: 'contain',
                display: 'inline-block',
              }}
            />
          </div>
        </div>
      );
    }

    return (
      <div
        data-embed-preview-excerpt="true"
        style={{
          padding: '8px 10px',
          borderRadius: 6,
          background: '#f8fafc',
          border: '1px solid #e2e8f0',
          fontSize: 12,
          lineHeight: 1.6,
          color: '#1e293b',
          whiteSpace: 'pre-wrap',
        }}
      >
        {payload.excerpt ||
          (payload.grid && payload.grid.length > 0
            ? payload.grid.map((r) => r.join(' | ')).join('\n')
            : `已关联 ${badge.label} 单元「${payload.unitName}」`)}
      </div>
    );
  };

  const cardElement = (
    <section
      data-univer-embed-block={payload.embedId}
      data-target-unit-type={payload.targetUnitType}
      data-activated-in-place={activatedInPlace ? 'true' : 'false'}
      data-fullscreen={fullscreen ? 'true' : 'false'}
      style={{
        borderRadius: 10,
        border: `1.5px solid ${activatedInPlace ? '#2563eb' : '#cbd5e1'}`,
        background: '#ffffff',
        boxShadow: activatedInPlace
          ? '0 0 0 3px rgba(37, 99, 235, 0.14)'
          : '0 2px 10px rgba(15, 23, 42, 0.06)',
        overflow: 'hidden',
        fontFamily:
          '-apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif',
      }}
    >
      {/* Header Bar */}
      <header
        data-embed-header="bar"
        style={{
          padding: '8px 12px',
          background: '#f8fafc',
          borderBottom: '1px solid #e2e8f0',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 8,
          flexWrap: 'wrap',
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          <span
            data-embed-unit-badge={payload.targetUnitType}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: 4,
              padding: '2px 8px',
              borderRadius: 999,
              border: `1px solid ${badge.border}`,
              background: badge.bg,
              color: badge.color,
              fontSize: 11,
              fontWeight: 600,
            }}
          >
            <UnitTypeIcon unitType={payload.targetUnitType} />
            <span>{badge.label}</span>
          </span>

          <strong style={{ fontSize: 12.5, color: '#0f172a' }}>{payload.unitName}</strong>

          {payload.availableTargets.length > 0 && (
            <select
              aria-label="切换嵌入子目标"
              data-embed-target-select="true"
              value={payload.effectiveTarget ?? ''}
              onChange={(e) => onNavigateLocal(e.target.value || undefined)}
              style={{
                padding: '3px 7px',
                borderRadius: 6,
                border: '1px solid #cbd5e1',
                background: '#ffffff',
                fontSize: 11.5,
                color: '#334155',
              }}
            >
              {!payload.availableTargets.some((o) => o.value === payload.effectiveTarget) &&
                payload.effectiveTarget && (
                  <option value={payload.effectiveTarget}>{payload.effectiveTarget}</option>
                )}
              {payload.availableTargets.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>
          )}

          {payload.formula && (
            <span
              data-embed-formula-pill="true"
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 5,
                padding: '2px 8px',
                borderRadius: 999,
                background: '#eff6ff',
                border: '1px solid #bfdbfe',
                color: '#1d4ed8',
                fontSize: 11,
                fontWeight: 600,
              }}
            >
              <span>{payload.formula}</span>
              <span>=</span>
              <strong data-embed-formula-value="true">
                {payload.formulaResult !== undefined ? String(payload.formulaResult) : ''}
              </strong>
            </span>
          )}
        </div>

        <div style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
          <button
            type="button"
            data-embed-action="refresh"
            onClick={onRefresh}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: 4,
              padding: '3px 8px',
              borderRadius: 5,
              border: '1px solid #cbd5e1',
              background: '#ffffff',
              color: '#334155',
              fontSize: 11,
              cursor: 'pointer',
            }}
          >
            <svg
              width="11"
              height="11"
              viewBox="0 0 16 16"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.7"
              strokeLinecap="round"
              aria-hidden="true"
            >
              <path d="M13 8a5 5 0 1 1-1.3-3.4M13 2.5V6H9.5" />
            </svg>
            <span>刷新</span>
          </button>

          <button
            type="button"
            data-embed-action="activate-in-place"
            onClick={onToggleActivate}
            style={{
              padding: '3px 8px',
              borderRadius: 5,
              border: `1px solid ${activatedInPlace ? '#2563eb' : '#cbd5e1'}`,
              background: activatedInPlace ? '#2563eb' : '#ffffff',
              color: activatedInPlace ? '#ffffff' : '#334155',
              fontSize: 11,
              fontWeight: 500,
              cursor: 'pointer',
            }}
          >
            {activatedInPlace ? '退出编辑' : '原位激活'}
          </button>

          <button
            type="button"
            data-embed-action="fullscreen-preview"
            onClick={onToggleFullscreen}
            style={{
              padding: '3px 8px',
              borderRadius: 5,
              border: '1px solid #cbd5e1',
              background: fullscreen ? '#0f172a' : '#ffffff',
              color: fullscreen ? '#ffffff' : '#334155',
              fontSize: 11,
              cursor: 'pointer',
            }}
          >
            {fullscreen ? '退出全屏' : '全屏预览'}
          </button>
        </div>
      </header>

      {/* Body Preview */}
      <div data-embed-body="content" style={{ padding: 12 }}>
        {renderBodyContent()}
      </div>
    </section>
  );

  if (!fullscreen) {
    return cardElement;
  }

  return (
    <div
      data-embed-fullscreen-modal="backdrop"
      style={{
        position: 'fixed',
        inset: 0,
        zIndex: 999,
        background: 'rgba(15, 23, 42, 0.55)',
        padding: 28,
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
      }}
    >
      <div style={{ width: 'min(1080px, 95vw)', maxHeight: '90vh', overflow: 'auto' }}>
        {cardElement}
      </div>
    </div>
  );
};

/**
 * Interactive Cross-Engine `EmbedBlockView` React component.
 */
export const EmbedBlockView: React.FC<IEmbedBlockViewProps> = (props) => {
  const registry =
    props.registry ?? props.embed?.getRegistry() ?? getSharedEmbedRegistry();
  const targetEmbedId = props.embed?.id ?? props.embedId ?? props.record?.id ?? '';

  const [, setVersionTick] = useState(0);
  const [activatedInPlace, setActivatedInPlace] = useState(
    Boolean(props.defaultActivatedInPlace)
  );
  const [fullscreen, setFullscreen] = useState(Boolean(props.defaultFullscreen));
  const [localNav, setLocalNav] = useState<string | undefined>(() =>
    props.embed
      ? props.embed.getLocalNavigation()
      : targetEmbedId
        ? registry.getEmbedLocalNavigation(targetEmbedId)
        : undefined
  );

  useEffect(() => {
    return registry.onEmbedUpdate((ev) => {
      if (!targetEmbedId || ev.embedId === targetEmbedId) {
        setVersionTick((t) => t + 1);
      }
    });
  }, [registry, targetEmbedId]);

  const payload = buildLiveEmbedViewPayload(
    registry,
    props.embed,
    props.record,
    localNav
  );

  return (
    <EmbedBlockPureView
      state={{
        activatedInPlace,
        fullscreen,
        localNavigation: localNav,
        payload,
      }}
      onNavigateLocal={(nextTarget) => {
        if (props.embed) {
          props.embed.navigateLocal(nextTarget);
        } else if (targetEmbedId) {
          registry.setEmbedLocalNavigation(targetEmbedId, nextTarget);
        }
        setLocalNav(nextTarget);
      }}
      onRefresh={() => setVersionTick((t) => t + 1)}
      onToggleActivate={() => {
        const next = !activatedInPlace;
        setActivatedInPlace(next);
        props.onActivateInPlaceChange?.(next);
      }}
      onToggleFullscreen={() => {
        const next = !fullscreen;
        setFullscreen(next);
        props.onFullscreenChange?.(next);
      }}
    />
  );
};

/**
 * Mounts a live reactive `EmbedBlockView` into `container`, automatically updating
 * whenever `registry.updateUnitSnapshot(...)` fires.
 */
export function mountEmbedBlockView(
  container: HTMLElement,
  options: IMountEmbedBlockViewOptions
): IEmbedBlockViewHandle {
  const registry =
    options.registry ?? options.embed?.getRegistry() ?? getSharedEmbedRegistry();
  const targetEmbedId = options.embed?.id ?? options.embedId ?? options.record?.id ?? '';

  let activatedInPlace = Boolean(options.defaultActivatedInPlace);
  let fullscreen = Boolean(options.defaultFullscreen);
  let localNav: string | undefined = options.embed
    ? options.embed.getLocalNavigation()
    : targetEmbedId
      ? registry.getEmbedLocalNavigation(targetEmbedId)
      : undefined;
  let disposed = false;

  let hostNode: HTMLElement | null = null;
  let reactRoot: Root | null = null;

  if (
    typeof document !== 'undefined' &&
    container &&
    typeof (container as { appendChild?: unknown }).appendChild === 'function'
  ) {
    const created = document.createElement('div');
    created.setAttribute('data-univer-embed-block-host', targetEmbedId);
    container.appendChild(created);
    hostNode = created;
    if (typeof Element !== 'undefined' && created instanceof Element) {
      reactRoot = createRoot(created);
    }
  }

  const computeState = (): IEmbedBlockViewState => ({
    activatedInPlace,
    fullscreen,
    localNavigation: localNav,
    payload: buildLiveEmbedViewPayload(
      registry,
      options.embed,
      options.record,
      localNav
    ),
  });

  const buildElement = (): React.ReactElement => {
    const state = computeState();
    return (
      <EmbedBlockPureView
        state={state}
        onNavigateLocal={(target) => handle.navigateLocal(target)}
        onRefresh={() => handle.refresh()}
        onToggleActivate={() => handle.setActivatedInPlace(!activatedInPlace)}
        onToggleFullscreen={() => handle.setFullscreen(!fullscreen)}
      />
    );
  };

  const rerender = () => {
    if (disposed || !reactRoot) return;
    const el = buildElement();
    try {
      flushSync(() => {
        reactRoot?.render(el);
      });
    } catch {
      reactRoot.render(el);
    }
  };

  const unsub = registry.onEmbedUpdate((ev) => {
    if (!targetEmbedId || ev.embedId === targetEmbedId) {
      rerender();
    }
  });

  const handle: IEmbedBlockViewHandle = {
    navigateLocal(target) {
      if (options.embed) {
        options.embed.navigateLocal(target);
      } else if (targetEmbedId) {
        registry.setEmbedLocalNavigation(targetEmbedId, target);
      }
      localNav = target;
      rerender();
    },

    setDisplayTarget(target) {
      if (options.embed) {
        options.embed.setDisplayTarget(target);
      } else if (targetEmbedId) {
        registry.updateEmbedDisplayTarget(targetEmbedId, target);
      }
      options.onDisplayTargetCommit?.(target);
      rerender();
    },

    setActivatedInPlace(active) {
      activatedInPlace = active;
      options.onActivateInPlaceChange?.(active);
      rerender();
    },

    setFullscreen(flag) {
      fullscreen = flag;
      options.onFullscreenChange?.(flag);
      rerender();
    },

    refresh() {
      rerender();
    },

    getState: () => computeState(),
    getElement: () => buildElement(),

    dispose() {
      if (disposed) return;
      disposed = true;
      unsub();
      if (reactRoot) {
        try {
          reactRoot.unmount();
        } catch {
          // Ignore unmount error
        }
        reactRoot = null;
      }
      if (hostNode && typeof hostNode.remove === 'function') {
        hostNode.remove();
      }
      hostNode = null;
    },
  };

  rerender();
  return handle;
}

// ============================================================================
// Cross-Engine EmbedTargetPickerModal & Imperative Picker Opener
// ============================================================================

export const EmbedTargetPickerModal: React.FC<IEmbedTargetPickerModalProps> = (props) => {
  const registry = props.registry ?? getSharedEmbedRegistry();
  const [filterType, setFilterType] = useState<'all' | DesignerType>(
    props.defaultFilterType ?? 'all'
  );

  const candidateUnits = useMemo(
    () =>
      registry
        .listUnits()
        .filter((u) => !props.hostUnitId || u.unitId !== props.hostUnitId)
        .filter((u) => filterType === 'all' || u.unitType === filterType),
    [registry, props.hostUnitId, filterType]
  );

  const [selectedUnitId, setSelectedUnitId] = useState<string>(
    props.defaultUnitId ?? candidateUnits[0]?.unitId ?? ''
  );
  const selectedUnit =
    candidateUnits.find((u) => u.unitId === selectedUnitId) ?? candidateUnits[0];

  const subTargets = useMemo(
    () => listUnitAvailableEmbedTargets(selectedUnit),
    [selectedUnit]
  );

  const [displayTarget, setDisplayTarget] = useState<string>(
    props.defaultDisplayTarget ?? subTargets[0]?.value ?? ''
  );
  const [formula, setFormula] = useState<string>(props.defaultFormula ?? '');

  const filterTabs: Array<{ key: 'all' | DesignerType; label: string }> = [
    { key: 'all', label: '全部' },
    { key: 'excel', label: '表格' },
    { key: 'word', label: '文档' },
    { key: 'slides', label: '演示' },
    { key: 'bases', label: '多维表' },
    { key: 'boards', label: '白板' },
    { key: 'pdf', label: 'PDF' },
  ];

  const handleConfirm = () => {
    if (!selectedUnit) return;
    const result: IEmbedTargetPickerResult = {
      resourceRef: formatUnitResourceRef({
        unitId: selectedUnit.unitId,
        type: selectedUnit.unitType,
      }),
      targetUnitId: selectedUnit.unitId,
      targetUnitType: selectedUnit.unitType,
      ...(displayTarget.trim() ? { displayTarget: displayTarget.trim() } : {}),
      ...(formula.trim() ? { formula: formula.trim() } : {}),
    };
    props.onConfirm?.(result);
  };

  return (
    <div
      data-univer-embed-picker="modal"
      style={{
        width: 480,
        maxWidth: '94vw',
        borderRadius: 12,
        border: '1px solid #cbd5e1',
        background: '#ffffff',
        boxShadow: '0 16px 40px rgba(15, 23, 42, 0.18)',
        padding: 16,
        display: 'flex',
        flexDirection: 'column',
        gap: 12,
        fontFamily:
          '-apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif',
      }}
    >
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
        <strong style={{ fontSize: 14, color: '#0f172a' }}>插入跨引擎动态嵌入块</strong>
        {props.onCancel && (
          <button
            type="button"
            aria-label="取消选择"
            onClick={props.onCancel}
            style={{
              border: 'none',
              background: 'transparent',
              color: '#64748b',
              cursor: 'pointer',
              padding: 4,
            }}
          >
            <svg
              width="14"
              height="14"
              viewBox="0 0 16 16"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.8"
              strokeLinecap="round"
            >
              <path d="M4 4l8 8M12 4l-8 8" />
            </svg>
          </button>
        )}
      </div>

      {/* Unit Type Filter Pills */}
      <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
        {filterTabs.map((tab) => {
          const active = filterType === tab.key;
          return (
            <button
              key={tab.key}
              type="button"
              data-picker-filter={tab.key}
              onClick={() => setFilterType(tab.key)}
              style={{
                padding: '3px 9px',
                borderRadius: 999,
                border: `1px solid ${active ? '#2563eb' : '#cbd5e1'}`,
                background: active ? '#2563eb' : '#f8fafc',
                color: active ? '#ffffff' : '#334155',
                fontSize: 11.5,
                cursor: 'pointer',
              }}
            >
              {tab.label}
            </button>
          );
        })}
      </div>

      {/* Candidate Units List */}
      <div
        style={{
          maxHeight: 168,
          overflowY: 'auto',
          border: '1px solid #e2e8f0',
          borderRadius: 8,
          padding: 6,
          display: 'flex',
          flexDirection: 'column',
          gap: 4,
        }}
      >
        {candidateUnits.length === 0 ? (
          <div style={{ padding: 16, textAlign: 'center', fontSize: 12, color: '#64748b' }}>
            当前注册表中暂无可嵌入的目标单元
          </div>
        ) : (
          candidateUnits.map((u) => {
            const badge = EMBED_SOURCE_UNIT_BADGES[u.unitType];
            const active = selectedUnit?.unitId === u.unitId;
            return (
              <button
                key={u.unitId}
                type="button"
                data-picker-unit={u.unitId}
                onClick={() => {
                  setSelectedUnitId(u.unitId);
                  const nextSub = listUnitAvailableEmbedTargets(u);
                  setDisplayTarget(nextSub[0]?.value ?? '');
                }}
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  padding: '6px 10px',
                  borderRadius: 6,
                  border: `1px solid ${active ? '#2563eb' : 'transparent'}`,
                  background: active ? '#eff6ff' : '#ffffff',
                  cursor: 'pointer',
                  textAlign: 'left',
                }}
              >
                <span style={{ fontSize: 12.5, fontWeight: 600, color: '#0f172a' }}>
                  {u.name || u.unitId}
                </span>
                <span
                  style={{
                    padding: '1px 7px',
                    borderRadius: 999,
                    background: badge.bg,
                    color: badge.color,
                    border: `1px solid ${badge.border}`,
                    fontSize: 11,
                    fontWeight: 600,
                  }}
                >
                  {badge.label}
                </span>
              </button>
            );
          })
        )}
      </div>

      {/* Sub-target & Optional Cross-Unit Formula */}
      <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
        <label style={{ display: 'flex', flexDirection: 'column', gap: 4, fontSize: 12 }}>
          <span style={{ color: '#475569', fontWeight: 500 }}>展示范围 / 子目标 (displayTarget)</span>
          {subTargets.length > 0 ? (
            <select
              value={displayTarget}
              onChange={(e) => setDisplayTarget(e.target.value)}
              style={{
                padding: '6px 8px',
                borderRadius: 6,
                border: '1px solid #cbd5e1',
                fontSize: 12,
              }}
            >
              {subTargets.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>
          ) : (
            <input
              type="text"
              value={displayTarget}
              placeholder="例如 Sheet1!A1:D10 或画框/幻灯片 ID"
              onChange={(e) => setDisplayTarget(e.target.value)}
              style={{
                padding: '6px 8px',
                borderRadius: 6,
                border: '1px solid #cbd5e1',
                fontSize: 12,
              }}
            />
          )}
        </label>

        <label style={{ display: 'flex', flexDirection: 'column', gap: 4, fontSize: 12 }}>
          <span style={{ color: '#475569', fontWeight: 500 }}>可选跨单元实时公式</span>
          <input
            type="text"
            value={formula}
            placeholder="例如 =SUM([Unit]Sheet1!B2:B10)"
            onChange={(e) => setFormula(e.target.value)}
            style={{
              padding: '6px 8px',
              borderRadius: 6,
              border: '1px solid #cbd5e1',
              fontSize: 12,
            }}
          />
        </label>
      </div>

      <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
        {props.onCancel && (
          <button
            type="button"
            onClick={props.onCancel}
            style={{
              padding: '6px 12px',
              borderRadius: 6,
              border: '1px solid #cbd5e1',
              background: '#ffffff',
              color: '#334155',
              fontSize: 12,
              cursor: 'pointer',
            }}
          >
            取消
          </button>
        )}
        <button
          type="button"
          data-picker-action="confirm"
          disabled={!selectedUnit}
          onClick={handleConfirm}
          style={{
            padding: '6px 14px',
            borderRadius: 6,
            border: 'none',
            background: selectedUnit ? '#2563eb' : '#94a3b8',
            color: '#ffffff',
            fontSize: 12,
            fontWeight: 600,
            cursor: selectedUnit ? 'pointer' : 'not-allowed',
          }}
        >
          确认嵌入
        </button>
      </div>
    </div>
  );
};

/**
 * Opens an interactive or headless `EmbedTargetPickerModal` bound to `IEmbedRegistry`.
 */
export function openEmbedTargetPicker(
  options: IOpenEmbedTargetPickerOptions = {}
): IEmbedTargetPickerHandle {
  const registry = options.registry ?? getSharedEmbedRegistry();
  let filterType: 'all' | DesignerType = options.defaultFilterType ?? 'all';
  let disposed = false;

  const listFilteredUnits = () =>
    registry
      .listUnits()
      .filter((u) => !options.hostUnitId || u.unitId !== options.hostUnitId)
      .filter((u) => filterType === 'all' || u.unitType === filterType);

  const initialUnits = listFilteredUnits();
  let selectedUnitId = options.defaultUnitId ?? initialUnits[0]?.unitId ?? '';
  let displayTarget: string | undefined =
    options.defaultDisplayTarget ??
    listUnitAvailableEmbedTargets(initialUnits.find((u) => u.unitId === selectedUnitId))[0]?.value;
  let formula: string | undefined = options.defaultFormula;

  let resolvePromise!: (res: IEmbedTargetPickerResult | null) => void;
  const promise = new Promise<IEmbedTargetPickerResult | null>((resolve) => {
    resolvePromise = resolve;
  });

  let hostNode: HTMLElement | null = null;
  let reactRoot: Root | null = null;

  if (
    typeof document !== 'undefined' &&
    options.container &&
    typeof (options.container as { appendChild?: unknown }).appendChild === 'function'
  ) {
    const created = document.createElement('div');
    created.setAttribute('data-univer-embed-picker-host', 'true');
    options.container.appendChild(created);
    hostNode = created;
    if (typeof Element !== 'undefined' && created instanceof Element) {
      reactRoot = createRoot(created);
    }
  }

  const buildElement = (): React.ReactElement => (
    <EmbedTargetPickerModal
      registry={registry}
      hostUnitId={options.hostUnitId}
      defaultFilterType={filterType}
      defaultUnitId={selectedUnitId}
      defaultDisplayTarget={displayTarget}
      defaultFormula={formula}
      onConfirm={(res) => {
        options.onConfirm?.(res);
        resolvePromise(res);
        handle.dispose();
      }}
      onCancel={() => {
        options.onCancel?.();
        resolvePromise(null);
        handle.dispose();
      }}
    />
  );

  const rerender = () => {
    if (disposed || !reactRoot) return;
    const el = buildElement();
    try {
      flushSync(() => {
        reactRoot?.render(el);
      });
    } catch {
      reactRoot.render(el);
    }
  };

  const handle: IEmbedTargetPickerHandle = {
    promise,

    setFilterType(nextFilter) {
      filterType = nextFilter;
      const candidates = listFilteredUnits();
      if (!candidates.some((u) => u.unitId === selectedUnitId)) {
        selectedUnitId = candidates[0]?.unitId ?? '';
        displayTarget = listUnitAvailableEmbedTargets(candidates[0])[0]?.value;
      }
      rerender();
    },

    selectUnit(unitId) {
      selectedUnitId = unitId;
      const unit = registry.getUnit(unitId);
      displayTarget = listUnitAvailableEmbedTargets(unit)[0]?.value;
      rerender();
    },

    setDisplayTarget(target) {
      displayTarget = target;
      rerender();
    },

    setFormula(expr) {
      formula = expr;
      rerender();
    },

    confirm() {
      const unit =
        listFilteredUnits().find((u) => u.unitId === selectedUnitId) ??
        registry.getUnit(selectedUnitId);
      if (!unit) {
        throw new Error(`Target unit "${selectedUnitId}" is not registered in EmbedRegistry.`);
      }
      const res: IEmbedTargetPickerResult = {
        resourceRef: formatUnitResourceRef({
          unitId: unit.unitId,
          type: unit.unitType,
        }),
        targetUnitId: unit.unitId,
        targetUnitType: unit.unitType,
        ...(displayTarget && displayTarget.trim() ? { displayTarget: displayTarget.trim() } : {}),
        ...(formula && formula.trim() ? { formula: formula.trim() } : {}),
      };
      options.onConfirm?.(res);
      resolvePromise(res);
      handle.dispose();
      return res;
    },

    cancel() {
      options.onCancel?.();
      resolvePromise(null);
      handle.dispose();
    },

    getElement: () => buildElement(),

    dispose() {
      if (disposed) return;
      disposed = true;
      if (reactRoot) {
        try {
          reactRoot.unmount();
        } catch {
          // Ignore unmount error
        }
        reactRoot = null;
      }
      if (hostNode && typeof hostNode.remove === 'function') {
        hostNode.remove();
      }
      hostNode = null;
    },
  };

  rerender();
  return handle;
}
