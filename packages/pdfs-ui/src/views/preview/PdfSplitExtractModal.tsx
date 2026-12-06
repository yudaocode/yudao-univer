import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  formatPdfPageIndicesLabel,
  IPdfIoService,
  IPdfSelectionService,
  parsePdfPageRangeSpec,
  type PdfUnitModel,
  ReplacePdfSnapshotCommand,
  splitPdfBytesByRanges,
  splitPdfUnitByRanges,
} from '@yudaocode/univer-pdfs';
import React, { useMemo, useState } from 'react';
import { of } from 'rxjs';
import { UiDownloadIcon, UiFilePdfIcon, UiSplitMergeIcon } from '../../icons/pdf-icons';
import { IPdfsUIFeatureService } from '../../services/pdfs-ui-feature.service';

export type PdfSplitModalMode = 'range' | 'everyN';

export interface IPdfSplitPreviewItem {
  index: number;
  label: string;
  pageCount: number;
  pageIndices: number[];
}

export interface IPdfSplitPlanPreview {
  valid: boolean;
  error?: string;
  fileCount: number;
  items: IPdfSplitPreviewItem[];
}

export function computePdfSplitPlanPreview(
  mode: PdfSplitModalMode,
  rangeSpec: string,
  everyNPages: number,
  totalPages: number
): IPdfSplitPlanPreview {
  if (totalPages <= 0) {
    return { valid: false, error: '当前文档暂无可拆分页面', fileCount: 0, items: [] };
  }
  try {
    const groups =
      mode === 'everyN'
        ? parsePdfPageRangeSpec('', totalPages, {
            everyNPages: Math.max(1, Math.floor(Number(everyNPages) || 1)),
          })
        : parsePdfPageRangeSpec(rangeSpec, totalPages);

    if (groups.length === 0) {
      return { valid: false, error: '未匹配到有效页码范围', fileCount: 0, items: [] };
    }

    const items: IPdfSplitPreviewItem[] = groups.map((pageIndices, idx) => ({
      index: idx + 1,
      label: formatPdfPageIndicesLabel(pageIndices),
      pageCount: pageIndices.length,
      pageIndices,
    }));

    return {
      valid: true,
      fileCount: items.length,
      items,
    };
  } catch (err) {
    return {
      valid: false,
      error: err instanceof Error ? err.message : '页码区间格式有误',
      fileCount: 0,
      items: [],
    };
  }
}

function triggerBrowserFileDownload(bytes: Uint8Array, fileName: string): void {
  if (
    typeof document === 'undefined' ||
    typeof URL === 'undefined' ||
    typeof URL.createObjectURL !== 'function'
  ) {
    return;
  }
  const blob = new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' });
  const blobUrl = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = blobUrl;
  anchor.download = fileName;
  anchor.style.display = 'none';
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(blobUrl), 10_000);
}

export interface IPdfSplitExtractModalProps {
  forceOpen?: boolean;
  onClose?: () => void;
}

export const PdfSplitExtractModal: React.FC<IPdfSplitExtractModalProps> = ({
  forceOpen,
  onClose,
}) => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const ioService = useDependency(IPdfIoService);
  const featureService = useDependency(IPdfsUIFeatureService);

  const splitModalOpen = useObservable(
    selectionService.splitModalOpen$,
    selectionService.getSplitModalOpen()
  );
  const editorEnabled = useObservable(
    featureService.editorEnabled$,
    featureService.isEditorEnabled()
  );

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

  const [mode, setMode] = useState<PdfSplitModalMode>('range');
  const [rangeSpec, setRangeSpec] = useState<string>('');
  const [everyN, setEveryN] = useState<number>(2);
  const [busy, setBusy] = useState(false);
  const [statusMessage, setStatusMessage] = useState<string>('');

  const isOpen = forceOpen ?? splitModalOpen;
  const currentSnapshot = snapshot ?? unit?.getSnapshot() ?? null;
  const totalPages = currentSnapshot?.document.pageOrder.length ?? 0;

  const effectiveRangeSpec =
    rangeSpec ||
    (totalPages >= 4 ? `1-2, 3-${totalPages}` : totalPages >= 2 ? `1, 2-${totalPages}` : '1');

  const preview = useMemo(
    () => computePdfSplitPlanPreview(mode, effectiveRangeSpec, everyN, totalPages),
    [mode, effectiveRangeSpec, everyN, totalPages]
  );

  if (!isOpen || !currentSnapshot || !unit) {
    return null;
  }

  const handleClose = () => {
    setStatusMessage('');
    selectionService.setSplitModalOpen(false);
    onClose?.();
  };

  const handleExtractIntoWorkspace = () => {
    if (!preview.valid || preview.items.length === 0 || !editorEnabled) return;
    const mergedOneBased = preview.items.map((item) => item.label).join('+');
    const parts = splitPdfUnitByRanges(currentSnapshot, [mergedOneBased]);
    if (parts.length === 0) return;

    const extracted = {
      ...parts[0].unit,
      id: unit.getUnitId(),
    };
    commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
      unitId: unit.getUnitId(),
      snapshot: extracted,
    });
    handleClose();
  };

  const handleDownloadSplitFiles = async () => {
    if (!preview.valid || preview.items.length === 0) return;
    setBusy(true);
    setStatusMessage('');
    try {
      const fullPdfBytes = await ioService.exportPdf({
        unitId: unit.getUnitId(),
        snapshot: currentSnapshot,
        data: currentSnapshot.metadata?.sampleData,
      });

      const splitParts =
        mode === 'everyN'
          ? await splitPdfBytesByRanges(fullPdfBytes, [], {
              everyNPages: Math.max(1, Math.floor(Number(everyN) || 1)),
            })
          : await splitPdfBytesByRanges(fullPdfBytes, [effectiveRangeSpec]);

      const safeBaseName =
        (currentSnapshot.name || 'document').replace(/[\\/:*?"<>|]+/g, '_').trim() || 'document';

      for (const part of splitParts) {
        triggerBrowserFileDownload(part.bytes, `${safeBaseName}-P${part.label}.pdf`);
      }
      setStatusMessage(`已生成并导出 ${splitParts.length} 个独立 PDF 文件`);
    } catch (err) {
      setStatusMessage(err instanceof Error ? err.message : '拆分导出 PDF 失败');
    } finally {
      setBusy(false);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="PDF 页面拆分与提取"
      data-testid="pdf-split-extract-modal"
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
        zIndex: 1250,
      }}
    >
      <div
        onPointerDown={(e) => e.stopPropagation()}
        style={{
          width: 520,
          maxWidth: 'calc(100vw - 32px)',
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
        {/* Header */}
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
          <div style={{ display: 'inline-flex', alignItems: 'center', gap: 7, fontSize: 14, fontWeight: 600 }}>
            <UiSplitMergeIcon style={{ color: '#2C53F1' }} />
            <span>页面拆分与提取 ({currentSnapshot.name} · 共 {totalPages} 页)</span>
          </div>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            onClick={handleClose}
            aria-label="关闭拆分窗口"
          >
            ×
          </button>
        </div>

        {/* Mode Radio Tabs */}
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
          <button
            type="button"
            data-testid="pdf-split-mode-range"
            onClick={() => setMode('range')}
            style={{
              padding: '8px 10px',
              borderRadius: 6,
              border: mode === 'range' ? '1.5px solid #2C53F1' : '1px solid #E3E5EA',
              background: mode === 'range' ? '#F3F5FF' : '#F9FAFB',
              color: mode === 'range' ? '#2C53F1' : '#31363F',
              fontSize: 12,
              fontWeight: mode === 'range' ? 600 : 500,
              cursor: 'pointer',
              textAlign: 'left',
            }}
          >
            按页码区间拆分 (如 1-2, 3-5)
          </button>
          <button
            type="button"
            data-testid="pdf-split-mode-everyn"
            onClick={() => setMode('everyN')}
            style={{
              padding: '8px 10px',
              borderRadius: 6,
              border: mode === 'everyN' ? '1.5px solid #2C53F1' : '1px solid #E3E5EA',
              background: mode === 'everyN' ? '#F3F5FF' : '#F9FAFB',
              color: mode === 'everyN' ? '#2C53F1' : '#31363F',
              fontSize: 12,
              fontWeight: mode === 'everyN' ? 600 : 500,
              cursor: 'pointer',
              textAlign: 'left',
            }}
          >
            每 N 页拆分为独立文件
          </button>
        </div>

        {/* Range Input or Every-N Input */}
        {mode === 'range' ? (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
            <label style={{ fontSize: 11.5, color: '#4E5565', fontWeight: 500 }}>
              输入页码区间（逗号分隔多个独立文件，加号合并非连续页，如 <code>1-2, 3-5</code> 或 <code>1+3, 2+4</code>）
            </label>
            <input
              type="text"
              data-testid="pdf-split-range-input"
              value={effectiveRangeSpec}
              placeholder="例如 1-2, 3-5 或 odd / even"
              onChange={(e) => setRangeSpec(e.target.value)}
              style={{
                height: 32,
                padding: '0 10px',
                fontSize: 12.5,
                border: '1px solid #D5D8DF',
                borderRadius: 5,
                color: '#1B1C1F',
                background: '#FFFFFF',
              }}
            />
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                onClick={() => setRangeSpec('single')}
              >
                逐页单份拆分
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                onClick={() => setRangeSpec('odd')}
              >
                仅提取奇数页 (odd)
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                onClick={() => setRangeSpec('even')}
              >
                仅提取偶数页 (even)
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                onClick={() => setRangeSpec('all')}
              >
                全部页面
              </button>
            </div>
          </div>
        ) : (
          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <span style={{ fontSize: 12, color: '#31363F' }}>每</span>
            <input
              type="number"
              data-testid="pdf-split-every-n-input"
              min={1}
              max={Math.max(1, totalPages)}
              value={everyN}
              onChange={(e) => setEveryN(Math.max(1, Number(e.target.value) || 1))}
              style={{
                width: 76,
                height: 30,
                padding: '0 8px',
                fontSize: 12.5,
                border: '1px solid #D5D8DF',
                borderRadius: 5,
                color: '#1B1C1F',
                background: '#FFFFFF',
              }}
            />
            <span style={{ fontSize: 12, color: '#31363F' }}>页自动拆分为一个独立 PDF 文件</span>
          </div>
        )}

        {/* Preview Summary */}
        <div
          data-testid="pdf-split-preview-summary"
          style={{
            padding: '10px 12px',
            background: '#F9FAFB',
            border: '1px solid #E3E5EA',
            borderRadius: 6,
            display: 'flex',
            flexDirection: 'column',
            gap: 6,
            maxHeight: 156,
            overflowY: 'auto',
          }}
        >
          {preview.valid ? (
            <>
              <div style={{ fontSize: 12, fontWeight: 600, color: '#1B1C1F' }}>
                预计生成 <span style={{ color: '#2C53F1' }}>{preview.fileCount}</span> 个独立 PDF 文件
              </div>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
                {preview.items.map((item) => (
                  <span
                    key={item.index}
                    style={{
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: 4,
                      padding: '3px 8px',
                      borderRadius: 4,
                      background: '#FFFFFF',
                      border: '1px solid #D2DAFA',
                      fontSize: 11,
                      color: '#31363F',
                    }}
                  >
                    <UiFilePdfIcon style={{ width: 12, height: 12, color: '#2C53F1' }} />
                    <span>
                      第 {item.index} 份 · P{item.label} ({item.pageCount} 页)
                    </span>
                  </span>
                ))}
              </div>
            </>
          ) : (
            <div style={{ fontSize: 11.5, color: '#DC2626' }}>{preview.error}</div>
          )}
        </div>

        {statusMessage && (
          <div
            style={{
              fontSize: 11.5,
              color: '#2C53F1',
              background: '#F3F5FF',
              padding: '5px 8px',
              borderRadius: 4,
            }}
          >
            {statusMessage}
          </div>
        )}

        {/* Actions */}
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            style={{ height: 32, padding: '0 14px', fontSize: 12 }}
            onClick={handleClose}
          >
            取消
          </button>

          <div style={{ display: 'inline-flex', alignItems: 'center', gap: 8 }}>
            {editorEnabled && (
              <button
                type="button"
                data-testid="pdf-split-extract-workspace-btn"
                className="univer-pdf-mini-btn"
                disabled={!preview.valid || busy}
                onClick={handleExtractIntoWorkspace}
                style={{
                  height: 32,
                  padding: '0 12px',
                  fontSize: 12,
                  borderColor: '#2C53F1',
                  color: '#2C53F1',
                  background: '#F3F5FF',
                }}
              >
                提取至当前工作区
              </button>
            )}
            <button
              type="button"
              data-testid="pdf-split-download-btn"
              disabled={!preview.valid || busy}
              onClick={handleDownloadSplitFiles}
              style={{
                height: 32,
                padding: '0 14px',
                fontSize: 12,
                fontWeight: 600,
                color: '#FFFFFF',
                background: preview.valid && !busy ? '#2C53F1' : '#7D8698',
                border: 'none',
                borderRadius: 5,
                cursor: preview.valid && !busy ? 'pointer' : 'not-allowed',
                display: 'inline-flex',
                alignItems: 'center',
                gap: 5,
              }}
            >
              <UiDownloadIcon style={{ width: 13, height: 13, color: '#FFFFFF' }} />
              <span>{busy ? '正在拆分导出...' : '下载拆分 PDF 文件'}</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
