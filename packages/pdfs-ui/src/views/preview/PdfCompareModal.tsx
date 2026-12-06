import { IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  comparePdfBytes,
  comparePdfUnits,
  exportPdfBytes,
  fromPdfmeTemplate,
  importPdfBytesToUnit,
  type IPdfComparisonResult,
  type IPdfmeTemplate,
  type IPdfSearchHighlight,
  IPdfSelectionService,
  type IPdfUnitData,
  type IPdfVersionSnapshot,
  mmToPt,
  PDF_DIFF_COLORS,
  type PdfUnitModel,
} from '@yudaocode/univer-pdfs';
import React, { useMemo, useRef, useState } from 'react';
import { of } from 'rxjs';
import { UiCompareDiffIcon, UiFilePdfIcon } from '../../icons/pdf-icons';

export type PdfCompareFilterTab = 'all' | 'text' | 'element';

export interface IPdfUnifiedDiffRow {
  key: string;
  kind: 'text' | 'element';
  status: 'added' | 'removed' | 'modified' | 'moved';
  pageIndex: number;
  summary: string;
  beforeText?: string;
  afterText?: string;
  elementId?: string;
  xMm?: number;
  yMm?: number;
  color: string;
}

export interface IPdfCompareSummaryCounts {
  added: number;
  removed: number;
  modified: number;
  total: number;
}

export function buildUnifiedDiffRows(result: IPdfComparisonResult | null): IPdfUnifiedDiffRow[] {
  if (!result) return [];
  const rows: IPdfUnifiedDiffRow[] = [];

  result.textDiffs.forEach((td, idx) => {
    const label =
      td.status === 'added'
        ? `新增文本: "${td.after}"`
        : td.status === 'removed'
          ? `删除文本: "${td.before}"`
          : `修改文本: "${td.before}" -> "${td.after}"`;
    rows.push({
      key: `txt-${td.pageIndex}-${idx}`,
      kind: 'text',
      status: td.status,
      pageIndex: td.pageIndex,
      summary: label,
      beforeText: td.before,
      afterText: td.after,
      xMm: td.xMm,
      yMm: td.yMm,
      color: td.color || PDF_DIFF_COLORS[td.status],
    });
  });

  result.elementDiffs.forEach((ed, idx) => {
    rows.push({
      key: `el-${ed.pageIndex}-${ed.id}-${idx}`,
      kind: 'element',
      status: ed.status,
      pageIndex: ed.pageIndex,
      summary: ed.summary,
      elementId: ed.id,
      color: ed.color || PDF_DIFF_COLORS[ed.status],
    });
  });

  rows.sort((a, b) => a.pageIndex - b.pageIndex);
  return rows;
}

export function filterPdfComparisonDiffRows(
  result: IPdfComparisonResult | null,
  tab: PdfCompareFilterTab
): IPdfUnifiedDiffRow[] {
  const all = buildUnifiedDiffRows(result);
  if (tab === 'text') return all.filter((r) => r.kind === 'text');
  if (tab === 'element') return all.filter((r) => r.kind === 'element');
  return all;
}

export function summarizePdfComparisonResult(
  result: IPdfComparisonResult | null
): IPdfCompareSummaryCounts {
  const rows = buildUnifiedDiffRows(result);
  let added = 0;
  let removed = 0;
  let modified = 0;
  for (const row of rows) {
    if (row.status === 'added') added++;
    else if (row.status === 'removed') removed++;
    else modified++;
  }
  return {
    added,
    removed,
    modified,
    total: rows.length,
  };
}

/**
 * Jumps `IPdfSelectionService` to the target page of a diff item and sets `searchHighlight$`
 * (plus selecting the element when present on the active unit).
 */
export function jumpPdfDiffItemToCanvas(
  selectionService: IPdfSelectionService,
  currentUnit: IPdfUnitData,
  row: IPdfUnifiedDiffRow,
  comparedUnit?: IPdfUnitData | null
): IPdfSearchHighlight | null {
  const pageOrder = currentUnit.document.pageOrder ?? [];
  if (pageOrder.length === 0) return null;

  const clampedPageIdx = Math.max(0, Math.min(pageOrder.length - 1, row.pageIndex));
  const targetPageId = pageOrder[clampedPageIdx];
  selectionService.setActivePage(targetPageId);

  let left = row.xMm !== undefined ? mmToPt(row.xMm) : 36;
  let top = row.yMm !== undefined ? mmToPt(row.yMm) : 36;
  let width = 160;
  let height = 22;

  if (row.elementId) {
    const curEl = currentUnit.editState.elementsByPage[targetPageId]?.[row.elementId];
    if (curEl) {
      left = curEl.transform.left;
      top = curEl.transform.top;
      width = Math.max(16, curEl.transform.width);
      height = Math.max(14, curEl.transform.height);
      selectionService.selectElements([curEl.id]);
    } else if (comparedUnit) {
      const cmpPid = comparedUnit.document.pageOrder[row.pageIndex];
      const cmpEl = cmpPid ? comparedUnit.editState.elementsByPage[cmpPid]?.[row.elementId] : undefined;
      if (cmpEl) {
        left = cmpEl.transform.left;
        top = cmpEl.transform.top;
        width = Math.max(16, cmpEl.transform.width);
        height = Math.max(14, cmpEl.transform.height);
      }
    }
  }

  const highlight: IPdfSearchHighlight = {
    pageId: targetPageId,
    left,
    top,
    width,
    height,
    ...(row.elementId ? { elementId: row.elementId } : {}),
    ...(row.afterText || row.beforeText ? { query: row.afterText || row.beforeText } : {}),
  };

  selectionService.setSearchHighlight(highlight);
  selectionService.requestScrollToTopPt(Math.max(0, top - 32), targetPageId);
  return highlight;
}

/**
 * Compares `currentSnapshot` against an uploaded `.pdf` or `.json` file payload.
 */
export async function parseUploadedCompareSource(
  fileName: string,
  fileBytes: Uint8Array,
  currentSnapshot: IPdfUnitData
): Promise<{
  label: string;
  result: IPdfComparisonResult;
  comparedUnit: IPdfUnitData;
}> {
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.json')) {
    const jsonText = new TextDecoder('utf-8').decode(fileBytes);
    const parsed = JSON.parse(jsonText) as Record<string, unknown>;
    const uploadedUnit: IPdfUnitData =
      Array.isArray(parsed.schemas) && 'basePdf' in parsed
        ? fromPdfmeTemplate(parsed as unknown as IPdfmeTemplate, { name: fileName })
        : (parsed as unknown as IPdfUnitData);
    const result = comparePdfUnits(uploadedUnit, currentSnapshot);
    return {
      label: fileName,
      result,
      comparedUnit: uploadedUnit,
    };
  }

  const [currentPdfBytes, importedUploadedUnit] = await Promise.all([
    exportPdfBytes(currentSnapshot),
    importPdfBytesToUnit(fileBytes, { fileName }),
  ]);
  const byteComparison = await comparePdfBytes(fileBytes, currentPdfBytes);
  return {
    label: fileName,
    result: byteComparison,
    comparedUnit: importedUploadedUnit,
  };
}

function collectAvailableVersions(
  selectionService: IPdfSelectionService,
  unitId: string,
  snapshot: IPdfUnitData
): IPdfVersionSnapshot[] {
  const serviceVersions = selectionService.listVersionSnapshots(unitId);
  const inlineVersions: IPdfVersionSnapshot[] = Array.isArray(snapshot.versions)
    ? snapshot.versions
    : Array.isArray(snapshot.metadata?.versions)
      ? (snapshot.metadata?.versions as IPdfVersionSnapshot[])
      : [];

  const seen = new Set<string>();
  const merged: IPdfVersionSnapshot[] = [];
  for (const v of [...serviceVersions, ...inlineVersions]) {
    if (!v || !v.id || seen.has(v.id)) continue;
    seen.add(v.id);
    merged.push(v);
  }
  return merged;
}

function statusBadgeLabel(status: IPdfUnifiedDiffRow['status']): string {
  if (status === 'added') return '新增';
  if (status === 'removed') return '删除';
  if (status === 'moved') return '位移';
  return '修改';
}

export interface IPdfCompareModalProps {
  forceOpen?: boolean;
  initialCompareUnit?: IPdfUnitData | null;
  onClose?: () => void;
}

export const PdfCompareModal: React.FC<IPdfCompareModalProps> = ({
  forceOpen,
  initialCompareUnit,
  onClose,
}) => {
  const instanceService = useDependency(IUniverInstanceService);
  const selectionService = useDependency(IPdfSelectionService);

  const compareModalOpen = useObservable(
    selectionService.compareModalOpen$,
    selectionService.getCompareModalOpen()
  );
  const versionsTick = useObservable(selectionService.versionsChange$, '');

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    false,
    [instanceService]
  );

  const snapshot = useObservable(
    () => (unit ? unit.snapshotChanged$ : of(null)),
    unit ? unit.getSnapshot() : null,
    false,
    [unit]
  );

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [selectedVersionId, setSelectedVersionId] = useState<string>('');
  const [uploadedState, setUploadedState] = useState<{
    label: string;
    result: IPdfComparisonResult;
    comparedUnit: IPdfUnitData;
  } | null>(null);
  const [filterTab, setFilterTab] = useState<PdfCompareFilterTab>('all');
  const [busy, setBusy] = useState(false);
  const [errorMessage, setErrorMessage] = useState('');

  const isOpen = forceOpen ?? compareModalOpen;
  const currentSnapshot = snapshot ?? unit?.getSnapshot() ?? null;
  void versionsTick;

  const savedVersions = useMemo(() => {
    if (!unit || !currentSnapshot) return [];
    return collectAvailableVersions(selectionService, unit.getUnitId(), currentSnapshot);
  }, [selectionService, unit, currentSnapshot, versionsTick]);

  const effectiveVersion = useMemo(() => {
    if (savedVersions.length === 0) return null;
    if (selectedVersionId) {
      return savedVersions.find((v) => v.id === selectedVersionId) ?? savedVersions[0];
    }
    return savedVersions[0];
  }, [savedVersions, selectedVersionId]);

  const activeComparison = useMemo<{
    sourceLabel: string;
    result: IPdfComparisonResult | null;
    comparedUnit: IPdfUnitData | null;
  }>(() => {
    if (!currentSnapshot) {
      return { sourceLabel: '', result: null, comparedUnit: null };
    }
    if (uploadedState) {
      return {
        sourceLabel: `上传文件: ${uploadedState.label}`,
        result: uploadedState.result,
        comparedUnit: uploadedState.comparedUnit,
      };
    }
    if (initialCompareUnit) {
      return {
        sourceLabel: `对比快照: ${initialCompareUnit.name || initialCompareUnit.id}`,
        result: comparePdfUnits(initialCompareUnit, currentSnapshot),
        comparedUnit: initialCompareUnit,
      };
    }
    if (effectiveVersion?.snapshot) {
      return {
        sourceLabel: `历史版本: ${effectiveVersion.label}`,
        result: comparePdfUnits(effectiveVersion.snapshot, currentSnapshot),
        comparedUnit: effectiveVersion.snapshot,
      };
    }
    return { sourceLabel: '', result: null, comparedUnit: null };
  }, [currentSnapshot, uploadedState, initialCompareUnit, effectiveVersion]);

  const summary = useMemo(
    () => summarizePdfComparisonResult(activeComparison.result),
    [activeComparison.result]
  );
  const allRows = useMemo(
    () => buildUnifiedDiffRows(activeComparison.result),
    [activeComparison.result]
  );
  const textRows = useMemo(() => allRows.filter((r) => r.kind === 'text'), [allRows]);
  const elementRows = useMemo(() => allRows.filter((r) => r.kind === 'element'), [allRows]);
  const visibleRows = useMemo(
    () =>
      filterTab === 'text' ? textRows : filterTab === 'element' ? elementRows : allRows,
    [filterTab, allRows, textRows, elementRows]
  );

  if (!isOpen || !currentSnapshot || !unit) {
    return null;
  }

  const handleClose = () => {
    setErrorMessage('');
    selectionService.setCompareModalOpen(false);
    onClose?.();
  };

  const handleUploadFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusy(true);
    setErrorMessage('');
    try {
      const ab = await file.arrayBuffer();
      const parsed = await parseUploadedCompareSource(
        file.name,
        new Uint8Array(ab),
        currentSnapshot
      );
      setUploadedState(parsed);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : '对比文件解析失败');
    } finally {
      setBusy(false);
      e.target.value = '';
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="PDF 文档版本差异比对"
      data-testid="pdf-compare-modal"
      onPointerDown={(e) => {
        if (e.target === e.currentTarget) handleClose();
      }}
      style={{
        position: 'fixed',
        inset: 0,
        background: 'rgba(27, 28, 31, 0.44)',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        zIndex: 1260,
      }}
    >
      <div
        onPointerDown={(e) => e.stopPropagation()}
        style={{
          width: 600,
          maxWidth: 'calc(100vw - 32px)',
          maxHeight: 'calc(100vh - 48px)',
          background: '#FFFFFF',
          border: '1px solid #E3E5EA',
          borderRadius: 8,
          boxShadow: '0 14px 36px rgba(27, 28, 31, 0.2)',
          padding: '16px 20px',
          display: 'flex',
          flexDirection: 'column',
          gap: 12,
          color: '#1B1C1F',
        }}
      >
        {/* Modal Header */}
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
          <div style={{ display: 'inline-flex', alignItems: 'center', gap: 7, fontSize: 14, fontWeight: 600 }}>
            <UiCompareDiffIcon style={{ color: '#2C53F1' }} />
            <span>文档版本比对 ({currentSnapshot.name})</span>
          </div>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            onClick={handleClose}
            aria-label="关闭比对窗口"
          >
            ×
          </button>
        </div>

        {/* Baseline Source Selector: Saved Versions + Upload .pdf / .json */}
        <div
          style={{
            display: 'flex',
            flexWrap: 'wrap',
            alignItems: 'center',
            gap: 8,
            padding: '10px 12px',
            background: '#F9FAFB',
            border: '1px solid #E3E5EA',
            borderRadius: 6,
          }}
        >
          {savedVersions.length > 0 && (
            <label
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
                fontSize: 12,
                color: '#31363F',
                flex: 1,
                minWidth: 200,
              }}
            >
              <span>历史版本:</span>
              <select
                data-testid="pdf-compare-version-select"
                value={effectiveVersion?.id ?? ''}
                onChange={(e) => {
                  setUploadedState(null);
                  setSelectedVersionId(e.target.value);
                }}
                style={{
                  flex: 1,
                  height: 30,
                  fontSize: 12,
                  padding: '0 8px',
                  border: '1px solid #D5D8DF',
                  borderRadius: 5,
                  background: '#FFFFFF',
                  color: '#1B1C1F',
                }}
              >
                {savedVersions.map((ver) => (
                  <option key={ver.id} value={ver.id}>
                    {ver.label} {ver.summary ? `(${ver.summary})` : ''}
                  </option>
                ))}
              </select>
            </label>
          )}

          <input
            ref={fileInputRef}
            type="file"
            data-testid="pdf-compare-file-input"
            accept=".pdf,.json,application/pdf,application/json"
            onChange={handleUploadFile}
            style={{ display: 'none' }}
          />
          <button
            type="button"
            data-testid="pdf-compare-upload-btn"
            className="univer-pdf-mini-btn is-soft-primary"
            disabled={busy}
            onClick={() => fileInputRef.current?.click()}
            style={{
              height: 30,
              padding: '0 12px',
              display: 'inline-flex',
              alignItems: 'center',
              gap: 5,
            }}
          >
            <UiFilePdfIcon style={{ width: 13, height: 13 }} />
            <span>{busy ? '正在解析比对...' : '上传对比文件 (.pdf / .json)'}</span>
          </button>
        </div>

        {activeComparison.sourceLabel && (
          <div style={{ fontSize: 11.5, color: '#4E5565', display: 'flex', justifyContent: 'space-between' }}>
            <span>当前对比基准：{activeComparison.sourceLabel}</span>
            {activeComparison.result && (
              <span>
                页数：{activeComparison.result.pageCountBefore} 页 -&gt; {activeComparison.result.pageCountAfter} 页
              </span>
            )}
          </div>
        )}

        {errorMessage && (
          <div
            data-testid="pdf-compare-error"
            style={{
              fontSize: 11.5,
              color: '#DC2626',
              background: '#FEF2F2',
              border: '1px solid #FECACA',
              padding: '6px 10px',
              borderRadius: 5,
            }}
          >
            {errorMessage}
          </div>
        )}

        {/* Summary Counts: 新增 / 删除 / 修改 */}
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: 8 }}>
          <div
            data-testid="pdf-compare-summary-added"
            style={{
              padding: '8px 10px',
              borderRadius: 6,
              background: '#F0FDF4',
              border: '1px solid #BBF7D0',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
            }}
          >
            <span style={{ fontSize: 12, color: '#166534', fontWeight: 500 }}>新增</span>
            <strong style={{ fontSize: 15, color: '#16A34A' }}>{summary.added}</strong>
          </div>
          <div
            data-testid="pdf-compare-summary-removed"
            style={{
              padding: '8px 10px',
              borderRadius: 6,
              background: '#FEF2F2',
              border: '1px solid #FECACA',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
            }}
          >
            <span style={{ fontSize: 12, color: '#991B1B', fontWeight: 500 }}>删除</span>
            <strong style={{ fontSize: 15, color: '#DC2626' }}>{summary.removed}</strong>
          </div>
          <div
            data-testid="pdf-compare-summary-modified"
            style={{
              padding: '8px 10px',
              borderRadius: 6,
              background: '#F3F5FF',
              border: '1px solid #D2DAFA',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
            }}
          >
            <span style={{ fontSize: 12, color: '#1E40AF', fontWeight: 500 }}>修改</span>
            <strong style={{ fontSize: 15, color: '#2C53F1' }}>{summary.modified}</strong>
          </div>
        </div>

        {/* Filter Tabs: 全部 / 文本差异 / 布局元素差异 */}
        <div style={{ display: 'flex', gap: 6, borderBottom: '1px solid #E3E5EA', paddingBottom: 8 }}>
          {(
            [
              { id: 'all', label: `全部 (${allRows.length})` },
              { id: 'text', label: `文本差异 (${textRows.length})` },
              { id: 'element', label: `布局元素差异 (${elementRows.length})` },
            ] as const
          ).map((tab) => {
            const active = filterTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                data-testid={`pdf-compare-tab-${tab.id}`}
                onClick={() => setFilterTab(tab.id)}
                style={{
                  padding: '5px 12px',
                  fontSize: 12,
                  fontWeight: active ? 600 : 500,
                  borderRadius: 5,
                  border: active ? '1.5px solid #2C53F1' : '1px solid #E3E5EA',
                  background: active ? '#F3F5FF' : '#FFFFFF',
                  color: active ? '#2C53F1' : '#4E5565',
                  cursor: 'pointer',
                }}
              >
                {tab.label}
              </button>
            );
          })}
        </div>

        {/* Diff Items List */}
        <div
          data-testid="pdf-compare-diff-list"
          style={{
            display: 'flex',
            flexDirection: 'column',
            gap: 6,
            maxHeight: 260,
            overflowY: 'auto',
            paddingRight: 2,
          }}
        >
          {!activeComparison.result ? (
            <div
              style={{
                padding: '24px 12px',
                textAlign: 'center',
                fontSize: 12,
                color: '#7D8698',
                background: '#F9FAFB',
                borderRadius: 6,
                border: '1px dashed #D5D8DF',
              }}
            >
              请先保存历史版本快照或上传 .pdf / .json 文件以启动逐页差异比对
            </div>
          ) : activeComparison.result.identical ? (
            <div
              data-testid="pdf-compare-identical-badge"
              style={{
                padding: '20px 12px',
                textAlign: 'center',
                fontSize: 12.5,
                fontWeight: 500,
                color: '#16A34A',
                background: '#F0FDF4',
                borderRadius: 6,
                border: '1px solid #BBF7D0',
              }}
            >
              两份文档页面内容与版式元素完全一致，无差异项
            </div>
          ) : visibleRows.length === 0 ? (
            <div style={{ padding: '16px 12px', textAlign: 'center', fontSize: 12, color: '#7D8698' }}>
              当前筛选分类下无差异项
            </div>
          ) : (
            visibleRows.map((row, idx) => (
              <button
                key={row.key}
                type="button"
                data-testid={`pdf-compare-diff-item-${idx}`}
                onClick={() => {
                  jumpPdfDiffItemToCanvas(
                    selectionService,
                    currentSnapshot,
                    row,
                    activeComparison.comparedUnit
                  );
                }}
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  gap: 8,
                  padding: '7px 10px',
                  borderRadius: 5,
                  border: '1px solid #E3E5EA',
                  background: '#FFFFFF',
                  cursor: 'pointer',
                  textAlign: 'left',
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: 8, minWidth: 0, flex: 1 }}>
                  <span
                    style={{
                      padding: '2px 6px',
                      borderRadius: 4,
                      fontSize: 10.5,
                      fontWeight: 600,
                      color: '#FFFFFF',
                      background: row.color,
                      flexShrink: 0,
                    }}
                  >
                    {statusBadgeLabel(row.status)}
                  </span>
                  <span
                    style={{
                      fontSize: 11,
                      color: '#7D8698',
                      flexShrink: 0,
                    }}
                  >
                    第 {row.pageIndex + 1} 页
                  </span>
                  <span
                    style={{
                      fontSize: 12,
                      color: '#1B1C1F',
                      overflow: 'hidden',
                      textOverflow: 'ellipsis',
                      whiteSpace: 'nowrap',
                    }}
                    title={row.summary}
                  >
                    {row.summary}
                  </span>
                </div>
                <span style={{ fontSize: 11, color: '#2C53F1', flexShrink: 0 }}>定位高亮</span>
              </button>
            ))
          )}
        </div>

        {/* Footer */}
        <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            style={{ height: 32, padding: '0 16px', fontSize: 12 }}
            onClick={handleClose}
          >
            关闭
          </button>
        </div>
      </div>
    </div>
  );
};
