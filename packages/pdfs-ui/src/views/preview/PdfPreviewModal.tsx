import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  decryptPdfBytes,
  exportBatchPdfBytes,
  exportCalibrationGridPdfBytes,
  exportFormDataToXfdf,
  exportSignedPdfWithAuditSeal,
  fromPdfmeTemplate,
  importFormDataFromXfdf,
  ImportPdfSourceCommand,
  inspectPdfEncryption,
  inspectPdfExportCapabilities,
  type IPdfExportOptions,
  type IPdfImportOutcomeReport,
  type IPdfIoCapabilities,
  IPdfIoService,
  IPdfSelectionService,
  isPdfSecurityActive,
  mergePdfBytes,
  type PdfCjkTextMode,
  type PdfUnitModel,
  ReplacePdfSnapshotCommand,
  sanitizePdfUnit,
  splitPdfBytes,
  toPdfmeTemplate,
  UNIVER_PDF_SCHEMA,
} from '@yudaocode/univer-pdfs';
import React, { useEffect, useRef, useState } from 'react';
import {
  UiBrowserIcon,
  UiDownloadIcon,
  UiFilePdfIcon,
  UiPrinterIcon,
  UiRulerGridIcon,
  UiSaveIcon,
  UiServerIcon,
  UiShieldLockIcon,
  UiShieldSealIcon,
  UiSplitMergeIcon,
} from '../../icons/pdf-icons';
import { PrintPdfOperation } from '../../operations/pdf-ui.operation';
import {
  clampPdfModalTab,
  IPdfsUIFeatureService,
  type PdfModalTabMode,
} from '../../services/pdfs-ui-feature.service';
import { inspectSourcePdfPages, renderSourcePdfPageToCanvas } from '../canvas/pdf-bg-renderer';

export interface IPdfModalIoErrorState {
  operation: 'import' | 'export' | 'preview';
  message: string;
  failedTarget: 'browser' | 'server';
  fallbackTarget: 'browser' | 'server';
  requiresPassword?: boolean;
}

export function resolveInitialModalIoTarget(
  caps: IPdfIoCapabilities,
  tab: PdfModalTabMode = 'preview'
): 'browser' | 'server' {
  if (caps.defaultIoTarget === 'server') return 'server';
  if (caps.defaultIoTarget === 'browser') return 'browser';
  const op = tab === 'import' ? 'import' : 'export';
  return caps.formats?.[op]?.pdf?.defaultTarget ?? caps.recommendedDefaultTarget;
}

function resolveFallbackTarget(
  err: any,
  attemptedTarget: 'browser' | 'server'
): 'browser' | 'server' {
  if (err?.suggestedFallback === 'browser' || err?.suggestedFallback === 'server') {
    return err.suggestedFallback;
  }
  return attemptedTarget === 'server' ? 'browser' : 'server';
}

export interface IStagedImportSeqRef {
  current: number;
}

export async function executeGuardedStagedImport(params: {
  file: File;
  unitId: string;
  target: 'browser' | 'server';
  password?: string;
  ioService: IPdfIoService;
  importReqSeqRef: IStagedImportSeqRef;
  importAbortRef?: { current: AbortController | null };
  onStart?: () => void;
  onSuccess: (report: IPdfImportOutcomeReport) => void;
  onError: (errState: IPdfModalIoErrorState) => void;
  onSettled?: () => void;
}): Promise<IPdfImportOutcomeReport | null> {
  params.importAbortRef?.current?.abort();
  const reqSeq = ++params.importReqSeqRef.current;
  const controller = typeof AbortController === 'function' ? new AbortController() : null;
  if (params.importAbortRef) {
    params.importAbortRef.current = controller;
  }
  params.onStart?.();
  try {
    const report = await params.ioService.importPdfWithReport(params.file, {
      unitId: params.unitId,
      target: params.target,
      ...(params.password ? { password: params.password } : {}),
      ...(controller ? { signal: controller.signal } : {}),
    });
    if (reqSeq !== params.importReqSeqRef.current || controller?.signal.aborted) {
      return null;
    }
    params.onSuccess(report);
    return report;
  } catch (err: any) {
    if (
      reqSeq !== params.importReqSeqRef.current ||
      controller?.signal.aborted ||
      err?.name === 'AbortError'
    ) {
      return null;
    }
    const fallbackTarget = resolveFallbackTarget(err, params.target);
    const msg = err?.message || String(err);
    const errCode = String(err?.code || '');
    const requiresPassword =
      errCode === 'ENCRYPTED_PDF_PASSWORD_REQUIRED' ||
      errCode === 'PDF_PASSWORD_REQUIRED' ||
      errCode === 'PDF_INVALID_PASSWORD' ||
      /password|密码/i.test(msg);
    params.onError({
      operation: 'import',
      message: `PDF 导入解析失败: ${msg}`,
      failedTarget: params.target,
      fallbackTarget,
      ...(requiresPassword ? { requiresPassword: true } : {}),
    });
    return null;
  } finally {
    if (reqSeq === params.importReqSeqRef.current) {
      if (params.importAbortRef && params.importAbortRef.current === controller) {
        params.importAbortRef.current = null;
      }
      params.onSettled?.();
    }
  }
}

export function applyStagedPdfImportToUnit(
  commandService: ICommandService,
  unitId: string,
  staged: IPdfImportOutcomeReport
): { applied: boolean; error?: IPdfModalIoErrorState } {
  const applied =
    staged.outcome.mode === 'overlay'
      ? commandService.syncExecuteCommand(ImportPdfSourceCommand.id, {
          unitId,
          sourceDocumentRef: staged.outcome.sourceDocumentRef,
          pageSizes: staged.outcome.pageSizes,
        })
      : commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
          unitId,
          snapshot: staged.snapshot,
        });

  if (!applied) {
    return {
      applied: false,
      error: {
        operation: 'import',
        message: '应用导入快照到设计器失败：命令执行返回 false，当前文档未被修改。',
        failedTarget: staged.executedBy,
        fallbackTarget: staged.executedBy === 'server' ? 'browser' : 'server',
      },
    };
  }
  return { applied: true };
}

function uint8ToDataUri(bytes: Uint8Array): string {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  if (typeof btoa === 'function') {
    return `data:application/pdf;base64,${btoa(binary)}`;
  }
  return `data:application/pdf;base64,${Buffer.from(bytes).toString('base64')}`;
}

function triggerBlobDownload(bytes: Uint8Array, fileName: string): void {
  if (typeof document === 'undefined' || typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') {
    return;
  }
  const blob = new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

const PdfRenderedPagesViewer: React.FC<{
  pdfBytes: Uint8Array | null;
  previewPassword?: string;
  hasError?: boolean;
}> = ({ pdfBytes, previewPassword, hasError }) => {
  const [dataUri, setDataUri] = useState<string>('');
  const [pageSizes, setPageSizes] = useState<Array<{ width: number; height: number }>>([]);
  const canvasRefs = useRef<Array<HTMLCanvasElement | null>>([]);

  useEffect(() => {
    let cancelled = false;
    if (!pdfBytes) {
      setDataUri('');
      setPageSizes([]);
      return;
    }
    (async () => {
      let renderableBytes = pdfBytes;
      if (inspectPdfEncryption(pdfBytes).encrypted) {
        try {
          renderableBytes = await decryptPdfBytes(pdfBytes, previewPassword || '');
        } catch {
          renderableBytes = pdfBytes;
        }
      }
      if (cancelled) return;
      const uri = uint8ToDataUri(renderableBytes);
      setDataUri(uri);
      inspectSourcePdfPages(uri)
        .then((sizes) => {
          if (!cancelled) setPageSizes(sizes);
        })
        .catch(() => {
          if (!cancelled) setPageSizes([]);
        });
    })();
    return () => {
      cancelled = true;
    };
  }, [pdfBytes, previewPassword]);

  useEffect(() => {
    if (!dataUri || pageSizes.length === 0) return;
    pageSizes.forEach((sz, idx) => {
      const canvas = canvasRefs.current[idx];
      if (!canvas) return;
      const targetW = Math.min(580, sz.width * 0.92);
      const targetH = (targetW / sz.width) * sz.height;
      renderSourcePdfPageToCanvas(canvas, dataUri, idx + 1, targetW, targetH).catch(() => {});
    });
  }, [dataUri, pageSizes]);

  if (!pdfBytes || pageSizes.length === 0) {
    return (
      <div className="univer-pdf-empty-stage">
        {hasError
          ? '当前通道未生成 PDF 预览，请查看左侧提示或切换通道重试'
          : '正在编译高清 PDF 页面...'}
      </div>
    );
  }

  return (
    <div
      style={{
        width: '100%',
        height: '100%',
        overflowY: 'auto',
        padding: '20px 24px',
        boxSizing: 'border-box',
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        gap: 18,
      }}
    >
      {pageSizes.map((_, idx) => (
        <div
          key={idx}
          style={{
            background: '#FFFFFF',
            boxShadow: '0 2px 12px rgba(27, 28, 31, 0.1), 0 0 0 1px #E3E5EA',
            borderRadius: 2,
            lineHeight: 0,
          }}
        >
          <canvas
            ref={(el) => {
              canvasRefs.current[idx] = el;
            }}
          />
        </div>
      ))}
    </div>
  );
};

export interface IPdfUnifiedIoSectionProps {
  ioTarget: 'browser' | 'server';
  browserAvailable: boolean;
  serverAvailable: boolean;
  snapSizeKb: string;
  editorEnabled: boolean;
  showImportSection?: boolean;
  importing: boolean;
  rendering: boolean;
  selectedFileName?: string;
  pendingImport: IPdfImportOutcomeReport | null;
  ioError: IPdfModalIoErrorState | null;
  importPassword?: string;
  fileInputRef: React.RefObject<HTMLInputElement | null>;
  onSelectTarget: (target: 'browser' | 'server') => void;
  onFileInputChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
  onPickFileClick: () => void;
  onConfirmImport: () => void;
  onCancelImport: () => void;
  onSwitchAndRetry: () => void;
  onImportPasswordChange?: (password: string) => void;
  onUnlockAndRetry?: () => void;
}

export const PdfUnifiedIoSection: React.FC<IPdfUnifiedIoSectionProps> = ({
  ioTarget,
  browserAvailable,
  serverAvailable,
  snapSizeKb,
  editorEnabled,
  showImportSection = true,
  importing,
  rendering,
  selectedFileName,
  pendingImport,
  ioError,
  importPassword = '',
  fileInputRef,
  onSelectTarget,
  onFileInputChange,
  onPickFileClick,
  onConfirmImport,
  onCancelImport,
  onSwitchAndRetry,
  onImportPasswordChange,
  onUnlockAndRetry,
}) => {
  const stagedPageCount = pendingImport
    ? pendingImport.outcome.mode === 'overlay'
      ? pendingImport.outcome.pageSizes.length ||
        pendingImport.outcome.sourceDocumentRef.pageCount ||
        pendingImport.snapshot.document.pageOrder.length
      : pendingImport.snapshot.document.pageOrder.length
    : 0;

  return (
    <>
      <div
        style={{
          padding: '7px 9px',
          background: '#FFFFFF',
          border: '1px solid #E3E5EA',
          borderRadius: 6,
          display: 'flex',
          flexDirection: 'column',
          gap: 6,
        }}
      >
        <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 11 }}>
          <span style={{ fontWeight: 600, color: '#1B1C1F' }}>导入导出执行通道（按次选择）</span>
          <span style={{ color: '#7D8698' }}>快照 {snapSizeKb} KB</span>
        </div>
        <div className="univer-pdf-segmented">
          <button
            type="button"
            data-testid="yudao-io-target-browser"
            aria-pressed={ioTarget === 'browser'}
            className={`univer-pdf-segmented-item ${ioTarget === 'browser' ? 'is-active' : ''}`}
            onClick={() => onSelectTarget('browser')}
          >
            <UiBrowserIcon />
            <span>浏览器处理</span>
            <span className={`univer-pdf-io-badge ${browserAvailable ? 'is-ready' : 'is-unconfigured'}`}>
              {browserAvailable ? '可用' : '未接入'}
            </span>
          </button>
          <button
            type="button"
            data-testid="yudao-io-target-server"
            aria-pressed={ioTarget === 'server'}
            className={`univer-pdf-segmented-item ${ioTarget === 'server' ? 'is-active' : ''}`}
            onClick={() => onSelectTarget('server')}
          >
            <UiServerIcon />
            <span>服务端处理</span>
            <span className={`univer-pdf-io-badge ${serverAvailable ? 'is-ready' : 'is-unconfigured'}`}>
              {serverAvailable ? '可用' : '未接入'}
            </span>
          </button>
        </div>
      </div>

      {editorEnabled && showImportSection && (
        <div className="univer-pdf-io-import-box">
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6 }}>
            <span style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>PDF / 模板分阶段导入</span>
            {selectedFileName && !pendingImport && (
              <span
                style={{
                  fontSize: 10.5,
                  color: '#4E5565',
                  overflow: 'hidden',
                  textOverflow: 'ellipsis',
                  whiteSpace: 'nowrap',
                  maxWidth: 140,
                }}
                title={selectedFileName}
              >
                {selectedFileName}
              </span>
            )}
          </div>
          <input
            ref={fileInputRef as React.RefObject<HTMLInputElement>}
            type="file"
            accept="application/pdf,.pdf,.json"
            data-testid="yudao-io-file-input"
            style={{ display: 'none' }}
            onChange={onFileInputChange}
          />
          <button
            type="button"
            data-testid="yudao-io-pick-file"
            className="univer-pdf-mini-btn is-soft-primary"
            style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 5 }}
            disabled={importing || rendering}
            onClick={onPickFileClick}
          >
            <UiFilePdfIcon />
            <span>{importing ? '正在解析导入文件...' : '选择 PDF 导入'}</span>
          </button>

          {pendingImport && (
            <div className="univer-pdf-io-staged-card" data-testid="yudao-io-staged-result">
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6 }}>
                <span
                  style={{
                    fontSize: 11.5,
                    fontWeight: 600,
                    color: '#1B1C1F',
                    overflow: 'hidden',
                    textOverflow: 'ellipsis',
                    whiteSpace: 'nowrap',
                  }}
                  title={pendingImport.fileName || selectedFileName || 'imported.pdf'}
                >
                  {pendingImport.fileName || selectedFileName || 'imported.pdf'}
                </span>
                <span className="univer-pdf-io-badge is-ready">
                  {pendingImport.executedBy === 'server' ? '服务端处理' : '浏览器处理'}
                </span>
              </div>
              <div style={{ fontSize: 11, color: '#4E5565' }}>
                共 {stagedPageCount} 页 · 模式：{pendingImport.outcome.mode === 'overlay' ? '底图叠加' : '完整快照'}（尚未修改当前设计器）
              </div>
              <div
                data-testid="yudao-io-warnings"
                className={`univer-pdf-io-warnings-box ${pendingImport.warnings.length === 0 ? 'is-clean' : ''}`}
              >
                {pendingImport.warnings.length > 0 ? (
                  pendingImport.warnings.map((w, idx) => (
                    <div key={`${w.code}-${idx}`} data-warning-code={w.code}>
                      • {w.message}
                    </div>
                  ))
                ) : (
                  <span>兼容性检查通过（0 项告警）</span>
                )}
              </div>
              <div className="univer-pdf-btn-row" style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                <button
                  type="button"
                  data-testid="yudao-io-confirm-import"
                  className="univer-pdf-mini-btn is-primary"
                  onClick={onConfirmImport}
                >
                  确认应用到设计器
                </button>
                <button
                  type="button"
                  data-testid="yudao-io-cancel-import"
                  className="univer-pdf-mini-btn"
                  onClick={onCancelImport}
                >
                  取消本次导入
                </button>
              </div>
            </div>
          )}
        </div>
      )}

      {ioError && (
        <div className="univer-pdf-io-error-banner" data-testid="yudao-io-error-banner" role="alert">
          <div>{ioError.message}</div>
          {ioError.requiresPassword && onImportPasswordChange && onUnlockAndRetry && (
            <div
              data-testid="yudao-io-password-prompt"
              style={{ display: 'flex', gap: 6, alignItems: 'center', marginTop: 4 }}
            >
              <input
                type="password"
                data-testid="yudao-io-password-input"
                placeholder="输入加密 PDF 密码解锁..."
                value={importPassword}
                onChange={(e) => onImportPasswordChange(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && importPassword) {
                    e.preventDefault();
                    onUnlockAndRetry();
                  }
                }}
                style={{
                  flex: 1,
                  border: '1px solid #D5D8DF',
                  borderRadius: 4,
                  padding: '4px 7px',
                  fontSize: 11.5,
                  color: '#1B1C1F',
                  background: '#FFFFFF',
                }}
              />
              <button
                type="button"
                data-testid="yudao-io-password-submit"
                className="univer-pdf-mini-btn is-primary"
                disabled={importing || !importPassword}
                onClick={onUnlockAndRetry}
              >
                解锁并导入
              </button>
            </div>
          )}
          <button
            type="button"
            data-testid="yudao-io-switch-retry"
            className="univer-pdf-mini-btn is-soft-primary"
            disabled={importing || rendering}
            onClick={onSwitchAndRetry}
          >
            {`切换为「${ioError.fallbackTarget === 'browser' ? '浏览器处理' : '服务端处理'}」重试`}
          </button>
        </div>
      )}
    </>
  );
};

export const PdfPreviewModal: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const ioService = useDependency(IPdfIoService);
  const featureService = useDependency(IPdfsUIFeatureService);
  const features = useObservable(featureService.features$, featureService.getFeatures());
  const editorEnabled = useObservable(featureService.editorEnabled$, featureService.isEditorEnabled());
  const ioModal = useObservable(featureService.ioModal$, featureService.getIoModalConfig());
  const ioAdapter = useObservable(ioService.adapter$, ioService.getAdapter());

  const open = useObservable(selectionService.previewOpen$, false);
  const modalTab = useObservable(featureService.modalTab$, featureService.getModalTab());
  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    false,
    [instanceService]
  );

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const importReqSeqRef = useRef<number>(0);
  const importAbortRef = useRef<AbortController | null>(null);
  const [sampleJsonText, setSampleJsonText] = useState('{}');
  const [pdfBytesState, setPdfBytesState] = useState<Uint8Array | null>(null);
  const [rendering, setRendering] = useState(false);
  const [importing, setImporting] = useState(false);
  const [selectedImportFile, setSelectedImportFile] = useState<File | null>(null);
  const [importPassword, setImportPassword] = useState('');
  const [pendingImport, setPendingImport] = useState<IPdfImportOutcomeReport | null>(null);
  const [ioError, setIoError] = useState<IPdfModalIoErrorState | null>(null);
  const [jsonFormat, setJsonFormat] = useState<'univer' | 'pdfme'>('univer');
  const [jsonEditorValue, setJsonEditorValue] = useState('');
  const [statusTip, setStatusTip] = useState('');
  const [watermarkText, setWatermarkText] = useState('');
  const [excludeBasePdf, setExcludeBasePdf] = useState(false);
  const [ioTarget, setIoTarget] = useState<'browser' | 'server'>(() =>
    resolveInitialModalIoTarget(ioService.getIoCapabilities(), featureService.getModalTab())
  );
  const [interactiveForm, setInteractiveForm] = useState(false);
  const [cjkTextMode, setCjkTextMode] = useState<PdfCjkTextMode>('raster-hd');
  const [customFontBytes, setCustomFontBytes] = useState<Uint8Array | undefined>(undefined);
  const [customFontName, setCustomFontName] = useState('');
  const [printerOffsetXMm, setPrinterOffsetXMm] = useState<number>(0);
  const [printerOffsetYMm, setPrinterOffsetYMm] = useState<number>(0);
  const [enableAuditSeal, setEnableAuditSeal] = useState<boolean>(false);
  const [auditSigner, setAuditSigner] = useState<string>('Univer PDF Audit Seal');
  const [pdfACompliant, setPdfACompliant] = useState<boolean>(false);
  const [accessibilityTagged, setAccessibilityTagged] = useState<boolean>(false);
  const [splitStartPage, setSplitStartPage] = useState<number>(1);
  const [splitEndPage, setSplitEndPage] = useState<number>(1);

  const compileCurrentPdfBytes = async (
    customDataText?: string,
    overrideWm?: string,
    overrideStripBg?: boolean,
    overrideTarget?: 'browser' | 'server',
    overrideExportOpts?: Partial<IPdfExportOptions>,
    overrideSeal?: boolean
  ): Promise<{ bytes: Uint8Array; tip: string; target: 'browser' | 'server' }> => {
    if (!unit) {
      throw new Error('当前没有活动 PDF 文档实例');
    }
    const effectiveTarget = overrideTarget ?? ioTarget;
    const useSeal = overrideSeal ?? enableAuditSeal;
    const exportOptions: IPdfExportOptions = {
      interactiveForm: overrideExportOpts?.interactiveForm ?? interactiveForm,
      cjkTextMode: overrideExportOpts?.cjkTextMode ?? cjkTextMode,
      customFontBytes: overrideExportOpts?.customFontBytes ?? customFontBytes,
      printerOffsetXMm: overrideExportOpts?.printerOffsetXMm ?? printerOffsetXMm,
      printerOffsetYMm: overrideExportOpts?.printerOffsetYMm ?? printerOffsetYMm,
      pdfACompliant: overrideExportOpts?.pdfACompliant ?? pdfACompliant,
      accessibilityTagged: overrideExportOpts?.accessibilityTagged ?? accessibilityTagged,
    };

    const parsedData = JSON.parse(customDataText ?? sampleJsonText);
    const rawSnap = unit.save();
    const snapWithPrintOpts = {
      ...rawSnap,
      metadata: {
        ...(rawSnap.metadata ?? {}),
        watermarkText: overrideWm ?? watermarkText,
        excludeBasePdfOnExport: overrideStripBg ?? excludeBasePdf,
      },
    };

    if (useSeal && !Array.isArray(parsedData) && effectiveTarget === 'browser') {
      const sealed = await exportSignedPdfWithAuditSeal(snapWithPrintOpts, parsedData, {
        signer: auditSigner.trim() || 'Univer PDF Audit Seal',
        reason: 'Document Export Verification',
        exportOptions,
      });
      return {
        bytes: sealed.pdfBytes,
        tip: `已生成 SHA-256 防篡改签章 PDF！摘要: ${sealed.digestHex.slice(0, 24)}...`,
        target: effectiveTarget,
      };
    }

    if (Array.isArray(parsedData) && effectiveTarget === 'browser') {
      const bytes = await exportBatchPdfBytes(snapWithPrintOpts, parsedData, exportOptions);
      return {
        bytes,
        tip: `已通过浏览器本地引擎批量合并渲染 ${parsedData.length} 条业务单据为连续多页 PDF！`,
        target: effectiveTarget,
      };
    }

    const bytes = await ioService.exportPdf({
      unitId: unit.getUnitId(),
      snapshot: snapWithPrintOpts,
      data: parsedData,
      options: exportOptions,
      target: effectiveTarget,
    });
    const modeBadges = [
      exportOptions.interactiveForm ? 'AcroForm交互域' : null,
      exportOptions.cjkTextMode !== 'raster-hd' ? `CJK:${exportOptions.cjkTextMode}` : null,
      exportOptions.printerOffsetXMm || exportOptions.printerOffsetYMm
        ? `偏移(${exportOptions.printerOffsetXMm ?? 0},${exportOptions.printerOffsetYMm ?? 0}mm)`
        : null,
    ]
      .filter(Boolean)
      .join(' + ');

    return {
      bytes,
      tip: `已通过 ${effectiveTarget === 'server' ? `服务端 (${ioAdapter.name})` : '浏览器本地引擎'} 编译 PDF${modeBadges ? ` [${modeBadges}]` : ''}！`,
      target: effectiveTarget,
    };
  };

  const generatePreview = async (
    customDataText?: string,
    overrideWm?: string,
    overrideStripBg?: boolean,
    overrideTarget?: 'browser' | 'server',
    overrideExportOpts?: Partial<IPdfExportOptions>,
    overrideSeal?: boolean,
    preserveSuccessTip?: string
  ) => {
    if (!unit) return;
    const effectiveTarget = overrideTarget ?? ioTarget;
    setRendering(true);
    setIoError(null);
    if (!preserveSuccessTip) {
      setStatusTip('');
    }
    try {
      const compiled = await compileCurrentPdfBytes(
        customDataText,
        overrideWm,
        overrideStripBg,
        effectiveTarget,
        overrideExportOpts,
        overrideSeal
      );
      setPdfBytesState(compiled.bytes);
      setStatusTip(preserveSuccessTip ?? compiled.tip);
    } catch (err: any) {
      setPdfBytesState(null);
      const fallbackTarget = resolveFallbackTarget(err, effectiveTarget);
      const msg = err?.message || String(err);
      setIoError({
        operation: 'preview',
        message: `生成预览失败: ${msg}`,
        failedTarget: effectiveTarget,
        fallbackTarget,
      });
      setStatusTip('');
    } finally {
      setRendering(false);
    }
  };

  const handleExportAndDownload = async (overrideTarget?: 'browser' | 'server') => {
    if (!unit) return;
    const effectiveTarget = overrideTarget ?? ioTarget;
    setRendering(true);
    setIoError(null);
    setStatusTip('');
    try {
      const compiled = await compileCurrentPdfBytes(
        sampleJsonText,
        watermarkText,
        excludeBasePdf,
        effectiveTarget
      );
      setPdfBytesState(compiled.bytes);
      triggerBlobDownload(compiled.bytes, `${unit.getName() || 'document'}.pdf`);
      setStatusTip(compiled.tip);
    } catch (err: any) {
      setPdfBytesState(null);
      const fallbackTarget = resolveFallbackTarget(err, effectiveTarget);
      const msg = err?.message || String(err);
      setIoError({
        operation: 'export',
        message: `PDF 导出失败: ${msg}`,
        failedTarget: effectiveTarget,
        fallbackTarget,
      });
    } finally {
      setRendering(false);
    }
  };

  const runStagedImport = async (
    file: File,
    overrideTarget?: 'browser' | 'server',
    overridePassword?: string
  ) => {
    if (!unit) return;
    const effectiveTarget = overrideTarget ?? ioTarget;
    const effectivePassword = overridePassword ?? importPassword;
    await executeGuardedStagedImport({
      file,
      unitId: unit.getUnitId(),
      target: effectiveTarget,
      ...(effectivePassword ? { password: effectivePassword } : {}),
      ioService,
      importReqSeqRef,
      importAbortRef,
      onStart: () => {
        setImporting(true);
        setIoError(null);
        setPendingImport(null);
        setStatusTip('');
      },
      onSuccess: (report) => {
        setPendingImport(report);
      },
      onError: (errState) => {
        setPendingImport(null);
        setIoError(errState);
      },
      onSettled: () => {
        setImporting(false);
      },
    });
  };

  const handleImportFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setSelectedImportFile(file);
    void runStagedImport(file, ioTarget);
  };

  const handleConfirmStagedImport = () => {
    if (!unit || !pendingImport) return;
    const staged = pendingImport;
    const outcomeResult = applyStagedPdfImportToUnit(commandService, unit.getUnitId(), staged);
    if (!outcomeResult.applied) {
      setIoError(outcomeResult.error ?? null);
      setStatusTip('');
      return;
    }

    setPendingImport(null);
    setIoError(null);
    const updatedSnap = unit.save();
    const nextSampleJson = JSON.stringify(updatedSnap.metadata?.sampleData ?? {}, null, 2);
    setSampleJsonText(nextSampleJson);
    setJsonEditorValue(
      jsonFormat === 'univer'
        ? JSON.stringify(updatedSnap, null, 2)
        : JSON.stringify(toPdfmeTemplate(updatedSnap), null, 2)
    );

    const confirmTip = '已应用到当前设计器，请由宿主保存';
    setStatusTip(confirmTip);

    const caps = ioService.getIoCapabilities();
    const refreshTarget: 'browser' | 'server' =
      ioTarget === 'server' && !caps.formats.export.pdf.server ? 'browser' : ioTarget;
    void generatePreview(
      nextSampleJson,
      String(updatedSnap.metadata?.watermarkText ?? watermarkText),
      Boolean(updatedSnap.metadata?.excludeBasePdfOnExport ?? excludeBasePdf),
      refreshTarget,
      undefined,
      undefined,
      confirmTip
    );
  };

  const handleCancelStagedImport = () => {
    importReqSeqRef.current += 1;
    importAbortRef.current?.abort();
    importAbortRef.current = null;
    setImporting(false);
    setPendingImport(null);
    setIoError(null);
    setStatusTip('已取消本次导入，当前设计器内容未变更');
  };

  const handleSelectTarget = (nextTarget: 'browser' | 'server') => {
    setIoTarget(nextTarget);
    setIoError(null);
    setPdfBytesState(null);
    if (modalTab === 'preview' || modalTab === 'export') {
      void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, nextTarget);
    } else if (modalTab === 'import') {
      const caps = ioService.getIoCapabilities();
      if (
        (nextTarget === 'browser' && caps.formats.export.pdf.browser) ||
        (nextTarget === 'server' && caps.formats.export.pdf.server)
      ) {
        void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, nextTarget);
      }
    }
  };

  const handleSwitchAndRetry = async () => {
    if (!ioError) return;
    const nextTarget = ioError.fallbackTarget;
    const failedOp = ioError.operation;
    setIoTarget(nextTarget);
    setIoError(null);

    if (failedOp === 'import' && selectedImportFile) {
      await runStagedImport(selectedImportFile, nextTarget);
    } else if (failedOp === 'export') {
      await handleExportAndDownload(nextTarget);
    } else {
      await generatePreview(sampleJsonText, watermarkText, excludeBasePdf, nextTarget);
    }
  };

  useEffect(() => {
    return () => {
      importReqSeqRef.current += 1;
      importAbortRef.current?.abort();
      importAbortRef.current = null;
    };
  }, []);

  useEffect(() => {
    if (!open) {
      importReqSeqRef.current += 1;
      importAbortRef.current?.abort();
      importAbortRef.current = null;
      setImporting(false);
      setPendingImport(null);
      setSelectedImportFile(null);
      setImportPassword('');
      setIoError(null);
      return;
    }
    if (!unit) return;
    const snap = unit.save();
    const initialSampleText = JSON.stringify(snap.metadata?.sampleData ?? {}, null, 2);
    const initialWm = String(snap.metadata?.watermarkText ?? '');
    const initialStripBg = Boolean(snap.metadata?.excludeBasePdfOnExport);
    const initialPdfA = Boolean(snap.pdfACompliant ?? snap.metadata?.pdfACompliant);
    const initialPdfUa = Boolean(snap.accessibilityTagged ?? snap.metadata?.accessibilityTagged);
    const caps = ioService.getIoCapabilities();
    const activeTab = clampPdfModalTab(featureService.getModalTab(), ioModal);
    const initialTarget = resolveInitialModalIoTarget(caps, activeTab);

    setSampleJsonText(initialSampleText);
    setWatermarkText(initialWm);
    setExcludeBasePdf(initialStripBg);
    setPdfACompliant(initialPdfA);
    setAccessibilityTagged(initialPdfUa);
    setIoTarget(initialTarget);
    setIoError(null);
    setStatusTip('');

    if (activeTab === 'preview' || activeTab === 'export') {
      void generatePreview(initialSampleText, initialWm, initialStripBg, initialTarget, {
        pdfACompliant: initialPdfA,
        accessibilityTagged: initialPdfUa,
      });
    } else if (activeTab === 'import') {
      if (
        (initialTarget === 'browser' && caps.formats.export.pdf.browser) ||
        (initialTarget === 'server' && caps.formats.export.pdf.server)
      ) {
        void generatePreview(initialSampleText, initialWm, initialStripBg, initialTarget, {
          pdfACompliant: initialPdfA,
          accessibilityTagged: initialPdfUa,
        });
      } else {
        setPdfBytesState(null);
      }
    }
  }, [open, unit, ioService, ioAdapter]);

  useEffect(() => {
    if (!open || !unit) return;
    const snap = unit.save();
    setJsonEditorValue(
      jsonFormat === 'univer'
        ? JSON.stringify(snap, null, 2)
        : JSON.stringify(toPdfmeTemplate(snap), null, 2)
    );
  }, [open, unit, jsonFormat, modalTab]);

  const handleSilentPrint = async () => {
    if (!unit) return;
    setStatusTip('');
    try {
      const parsedData = JSON.parse(sampleJsonText || '{}');
      const result = await ioService.silentPrint({
        unitId: unit.getUnitId(),
        snapshot: unit.save(),
        target: ioTarget,
        options: {
          excludeBasePdf,
          printerOffsetXMm,
          printerOffsetYMm,
          data: Array.isArray(parsedData) ? parsedData[0] : parsedData,
          exportOptions: {
            interactiveForm,
            cjkTextMode,
            customFontBytes,
            printerOffsetXMm,
            printerOffsetYMm,
          },
        },
      });
      setStatusTip(
        `静默直打已下发！驱动: ${result.driver} · 任务号: ${result.jobId} (${(result.byteLength / 1024).toFixed(1)} KB)`
      );
    } catch (err: any) {
      setStatusTip(`静默直打未执行: ${err?.message || String(err)}`);
    }
  };

  if (!open || !unit) return null;

  const handleBrowserPrint = () => {
    commandService.executeCommand(PrintPdfOperation.id, {
      unitId: unit.getUnitId(),
      pdfBytes: pdfBytesState ?? undefined,
    });
  };

  const handleSplitRangeDownload = async () => {
    if (!pdfBytesState) return;
    setRendering(true);
    try {
      const [rangeBytes] = await splitPdfBytes(pdfBytesState, [
        { startPage: Math.max(1, splitStartPage), endPage: Math.max(1, splitEndPage) },
      ]);
      setPdfBytesState(rangeBytes);
      triggerBlobDownload(
        rangeBytes,
        `${unit.getName() || 'document'}-p${splitStartPage}-${splitEndPage}.pdf`
      );
      setStatusTip(`已按页码范围 [${splitStartPage}..${splitEndPage}] 拆分并下载独立 PDF！`);
    } catch (err: any) {
      setStatusTip(`拆分失败: ${err?.message || String(err)}`);
    } finally {
      setRendering(false);
    }
  };

  const handleMergePdfFiles = () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'application/pdf,.pdf';
    input.multiple = true;
    input.onchange = async () => {
      const files = Array.from(input.files ?? []);
      if (files.length === 0) return;
      setRendering(true);
      try {
        const externalBuffers = await Promise.all(
          files.map(async (f) => new Uint8Array(await f.arrayBuffer()))
        );
        const list = pdfBytesState ? [pdfBytesState, ...externalBuffers] : externalBuffers;
        const merged = await mergePdfBytes(list);
        setPdfBytesState(merged);
        triggerBlobDownload(merged, `${unit.getName() || 'document'}-merged.pdf`);
        setStatusTip(`已成功合并 ${list.length} 份 PDF 文档并下载！`);
      } catch (err: any) {
        setStatusTip(`合并失败: ${err?.message || String(err)}`);
      } finally {
        setRendering(false);
      }
    };
    input.click();
  };

  const splitMergeQuickBox = (
    <div
      style={{
        padding: '6px 8px',
        background: '#F9FAFB',
        border: '1px solid #E3E5EA',
        borderRadius: 6,
        display: 'flex',
        flexDirection: 'column',
        gap: 5,
      }}
    >
      <div style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, fontWeight: 600, color: '#1B1C1F' }}>
        <UiSplitMergeIcon style={{ color: '#4E5565' }} />
        <span>PDF 页码拆分与多文档合并</span>
      </div>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr auto', gap: 4, alignItems: 'center' }}>
        <input
          type="number"
          min={1}
          title="起始页 (1-based)"
          value={splitStartPage}
          onChange={(e) => setSplitStartPage(Math.max(1, Number(e.target.value) || 1))}
          style={{
            width: '100%',
            boxSizing: 'border-box',
            border: '1px solid #E3E5EA',
            borderRadius: 4,
            padding: '2px 5px',
            fontSize: 11,
            color: '#1B1C1F',
            background: '#FFFFFF',
          }}
        />
        <input
          type="number"
          min={1}
          title="结束页 (1-based)"
          value={splitEndPage}
          onChange={(e) => setSplitEndPage(Math.max(1, Number(e.target.value) || 1))}
          style={{
            width: '100%',
            boxSizing: 'border-box',
            border: '1px solid #E3E5EA',
            borderRadius: 4,
            padding: '2px 5px',
            fontSize: 11,
            color: '#1B1C1F',
            background: '#FFFFFF',
          }}
        />
        <button
          type="button"
          className="univer-pdf-mini-btn"
          disabled={!pdfBytesState || rendering}
          onClick={handleSplitRangeDownload}
        >
          拆分导出
        </button>
      </div>
      <button
        type="button"
        className="univer-pdf-mini-btn"
        style={{ width: '100%' }}
        disabled={rendering}
        onClick={handleMergePdfFiles}
      >
        + 选择多份 PDF 合并导出
      </button>
    </div>
  );

  const handleDownloadCalibrationGrid = async () => {
    setRendering(true);
    try {
      const calBytes = await exportCalibrationGridPdfBytes(unit.getDocument().pageSize);
      setPdfBytesState(calBytes);
      triggerBlobDownload(calBytes, `${unit.getName() || 'document'}-calibration-grid.pdf`);
      setStatusTip('已生成并下载 1mm / 5mm / 10mm 毫米校准测试尺 PDF！可套打至空白联读取偏移量。');
    } catch (err: any) {
      setStatusTip(`校准尺生成失败: ${err?.message || String(err)}`);
    } finally {
      setRendering(false);
    }
  };

  const handleSaveToHost = async () => {
    try {
      const ok = await ioService.saveToHost({
        unitId: unit.getUnitId(),
        snapshot: unit.save(),
      });
      setStatusTip(
        ok
          ? `已通过 IO 钩子 (${ioAdapter.name || 'custom'}) 保存至宿主后端！`
          : '当前未配置 onSave 后端保存钩子'
      );
    } catch (err: any) {
      setStatusTip(`宿主保存失败: ${err?.message || String(err)}`);
    }
  };

  const handleApplyImportedJson = () => {
    try {
      const parsed = JSON.parse(jsonEditorValue);
      const nextSnapshot =
        parsed?.schema === UNIVER_PDF_SCHEMA
          ? parsed
          : parsed?.schemas && Array.isArray(parsed.schemas)
            ? fromPdfmeTemplate(parsed, { id: unit.getUnitId(), name: unit.getName() })
            : null;

      if (!nextSnapshot) {
        setStatusTip('未识别的 JSON 格式：请提供 Univer IPdfUnitData 或 pdfme Template JSON');
        return;
      }
      const applied = commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
        unitId: unit.getUnitId(),
        snapshot: nextSnapshot,
      });
      if (!applied) {
        setStatusTip('应用模板 JSON 失败：ReplacePdfSnapshotCommand 执行返回 false');
        return;
      }
      setStatusTip('已成功应用模板 JSON（支持 Ctrl+Z 撤销）！');
    } catch (err: any) {
      setStatusTip(`JSON 解析错误: ${err?.message || String(err)}`);
    }
  };

  const isCustomBackendAdapter = Boolean(ioAdapter.exportPdf || ioAdapter.importPdf || ioAdapter.onSave);
  const ioCaps = ioService.getIoCapabilities();
  const pdfCapReport = inspectPdfExportCapabilities(unit.save());
  const snapSizeKb = (pdfCapReport.snapshotByteSize / 1024).toFixed(1);
  const effectiveModalTab = clampPdfModalTab(modalTab, ioModal);
  const isUnifiedIoTab = !(effectiveModalTab === 'json' && ioModal.tabs.includes('json'));
  const showImportControls = !ioModal.hasExplicitTabs
    ? ioModal.tabs.includes('import')
    : effectiveModalTab === 'import';
  const showExportControls = !ioModal.hasExplicitTabs
    ? ioModal.tabs.includes('export')
    : effectiveModalTab === 'export';
  const browserAvailable =
    effectiveModalTab === 'import'
      ? Boolean(ioCaps.formats.import.pdf?.browser)
      : Boolean(ioCaps.formats.export.pdf?.browser);
  const serverAvailable =
    effectiveModalTab === 'import'
      ? Boolean(ioCaps.formats.import.pdf?.server)
      : Boolean(ioCaps.formats.export.pdf?.server);

  const tabLabelFor = (tabKey: PdfModalTabMode): string => {
    switch (tabKey) {
      case 'preview':
        return 'PDF 预览';
      case 'import':
        return 'PDF 导入';
      case 'export':
        return 'PDF 导出';
      case 'json':
        return '{ } JSON 契约 (IPdfUnitData / pdfme 互转)';
    }
  };

  const currentUnitSnapshot = unit.getSnapshot();
  const activeSecurity = currentUnitSnapshot.security ?? currentUnitSnapshot.metadata?.security;
  const securityEnabled = isPdfSecurityActive(activeSecurity);
  const previewDecryptPassword = securityEnabled
    ? activeSecurity?.userPassword || activeSecurity?.ownerPassword || ''
    : '';

  const unifiedIoSection = (
    <PdfUnifiedIoSection
      ioTarget={ioTarget}
      browserAvailable={browserAvailable}
      serverAvailable={serverAvailable}
      snapSizeKb={snapSizeKb}
      editorEnabled={editorEnabled}
      showImportSection={showImportControls}
      importing={importing}
      rendering={rendering}
      selectedFileName={selectedImportFile?.name}
      pendingImport={pendingImport}
      ioError={ioError}
      importPassword={importPassword}
      fileInputRef={fileInputRef}
      onSelectTarget={handleSelectTarget}
      onFileInputChange={handleImportFileChange}
      onPickFileClick={() => fileInputRef.current?.click()}
      onConfirmImport={handleConfirmStagedImport}
      onCancelImport={handleCancelStagedImport}
      onSwitchAndRetry={() => void handleSwitchAndRetry()}
      onImportPasswordChange={setImportPassword}
      onUnlockAndRetry={() => {
        if (selectedImportFile) {
          void runStagedImport(selectedImportFile, ioTarget, importPassword);
        }
      }}
    />
  );

  return (
    <div className="univer-pdf-modal-backdrop" onClick={() => selectionService.setPreviewOpen(false)}>
      <div
        className="univer-pdf-modal-card"
        data-testid="yudao-io-modal"
        role="dialog"
        aria-modal="true"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="univer-pdf-modal-header">
          <div className="univer-pdf-modal-tabs">
            {!ioModal.hasExplicitTabs ? (
              <>
                <button
                  type="button"
                  data-testid="yudao-io-tab-preview"
                  className={`univer-pdf-modal-tab ${isUnifiedIoTab ? 'is-active' : ''}`}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}
                  onClick={() => featureService.setModalTab('preview')}
                >
                  <UiFilePdfIcon />
                  <span>PDF 导入 / 预览与导出</span>
                </button>
                {ioModal.tabs.includes('json') && (
                  <button
                    type="button"
                    data-testid="yudao-io-tab-json"
                    className={`univer-pdf-modal-tab ${effectiveModalTab === 'json' ? 'is-active' : ''}`}
                    onClick={() => featureService.setModalTab('json')}
                  >
                    {`{ } JSON 契约 (IPdfUnitData / pdfme 互转)`}
                  </button>
                )}
              </>
            ) : (
              ioModal.tabs.map((tabKey) => (
                <button
                  key={tabKey}
                  type="button"
                  data-testid={`yudao-io-tab-${tabKey}`}
                  className={`univer-pdf-modal-tab ${effectiveModalTab === tabKey ? 'is-active' : ''}`}
                  style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}
                  onClick={() => featureService.setModalTab(tabKey)}
                >
                  {tabKey !== 'json' && <UiFilePdfIcon />}
                  <span>{tabLabelFor(tabKey)}</span>
                </button>
              ))
            )}
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            {securityEnabled && (
              <span
                data-testid="pdf-preview-security-badge"
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: 4,
                  fontSize: 11,
                  padding: '3px 8px',
                  borderRadius: 999,
                  background: '#FFFBEB',
                  color: '#B45309',
                  border: '1px solid #FDE68A',
                  fontWeight: 500,
                }}
              >
                <UiShieldLockIcon style={{ width: 12, height: 12, color: '#B45309' }} />
                <span>
                  {`${activeSecurity?.keyLength ?? 128}-bit 加密${activeSecurity?.userPassword ? ' · 需打开密码' : ' · 权限保护'}`}
                </span>
              </span>
            )}
            {ioModal.showPipelineBadge && (
              <span
                data-testid="yudao-io-pipeline-badge"
                style={{
                  fontSize: 11,
                  padding: '3px 8px',
                  borderRadius: 999,
                  background: isCustomBackendAdapter ? '#F3F5FF' : '#EEEFF1',
                  color: isCustomBackendAdapter ? '#2C53F1' : '#4E5565',
                  border: `1px solid ${isCustomBackendAdapter ? '#D2DAFA' : '#E3E5EA'}`,
                  fontWeight: 500,
                }}
              >
                IO 管道: {ioAdapter.name || 'frontend-default'}
              </span>
            )}
            <button
              type="button"
              className="univer-pdf-modal-close"
              onClick={() => selectionService.setPreviewOpen(false)}
            >
              ×
            </button>
          </div>
        </div>

        {isUnifiedIoTab ? (
          <div className="univer-pdf-modal-body-split">
            {features.datasetBinding ? (
              <div className="univer-pdf-modal-side">
                {unifiedIoSection}
                <div className="univer-pdf-modal-label">测试数据集 JSON（实时填充动态文本、表格、二维码）</div>
                <textarea
                  className="univer-pdf-code-editor"
                  style={{ minHeight: 96 }}
                  value={sampleJsonText}
                  onChange={(e) => setSampleJsonText(e.target.value)}
                />
                <input
                  type="text"
                  placeholder="防伪斜向水印文字（如：内部单据 · 复印无效）"
                  value={watermarkText}
                  onChange={(e) => setWatermarkText(e.target.value)}
                  style={{
                    border: '1px solid #D5D8DF',
                    borderRadius: 6,
                    padding: '5px 8px',
                    fontSize: 11.5,
                    color: '#1B1C1F',
                    background: '#FFFFFF',
                  }}
                />
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11.5 }}>
                  <input
                    type="checkbox"
                    checked={excludeBasePdf}
                    onChange={(e) => {
                      setExcludeBasePdf(e.target.checked);
                      void generatePreview(sampleJsonText, watermarkText, e.target.checked);
                    }}
                  />
                  <span>针式套打模式：导出/打印自动剥离底图 PDF</span>
                </label>
                {features.acroForm && (
                  <label className="univer-pdf-checkbox-row" style={{ fontSize: 11.5 }}>
                    <input
                      type="checkbox"
                      checked={interactiveForm}
                      onChange={(e) => {
                        const checked = e.target.checked;
                        setInteractiveForm(checked);
                        void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
                          interactiveForm: checked,
                        });
                      }}
                    />
                    <span>交互式 AcroForm 表单域导出 (支持 PDF 阅读器填表)</span>
                  </label>
                )}
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11.5 }}>
                  <input
                    type="checkbox"
                    checked={pdfACompliant}
                    onChange={(e) => {
                      const checked = e.target.checked;
                      setPdfACompliant(checked);
                      void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
                        pdfACompliant: checked,
                      });
                    }}
                  />
                  <span>PDF/A-1b 长期归档合规 (/Metadata XMP + /OutputIntents)</span>
                </label>
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11.5 }}>
                  <input
                    type="checkbox"
                    checked={accessibilityTagged}
                    onChange={(e) => {
                      const checked = e.target.checked;
                      setAccessibilityTagged(checked);
                      void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
                        accessibilityTagged: checked,
                      });
                    }}
                  />
                  <span>PDF/UA 无障碍标签结构 (/StructTreeRoot + Alt-Text)</span>
                </label>
                {(features.acroForm || (features.sanitize && editorEnabled)) && (
                  <div className="univer-pdf-btn-row">
                    {features.acroForm && (
                      <button
                        type="button"
                        className="univer-pdf-mini-btn"
                        style={{ flex: 1 }}
                        onClick={() => {
                          const xml = exportFormDataToXfdf(unit.save());
                          const blob = new Blob([xml], { type: 'application/vnd.adobe.xfdf' });
                          const url = URL.createObjectURL(blob);
                          const a = document.createElement('a');
                          a.href = url;
                          a.download = `${unit.getName() || 'form-data'}.xfdf`;
                          a.click();
                          setTimeout(() => URL.revokeObjectURL(url), 1000);
                          setStatusTip('已导出 Adobe 标准 XFDF 表单数据文件');
                        }}
                      >
                        导出 XFDF
                      </button>
                    )}
                    {features.acroForm && editorEnabled && (
                      <button
                        type="button"
                        className="univer-pdf-mini-btn"
                        style={{ flex: 1 }}
                        onClick={() => {
                          const input = document.createElement('input');
                          input.type = 'file';
                          input.accept = '.xfdf,.xml';
                          input.onchange = async () => {
                            const file = input.files?.[0];
                            if (!file) return;
                            const xml = await file.text();
                            const next = importFormDataFromXfdf(unit.save(), xml);
                            commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                              unitId: unit.getUnitId(),
                              snapshot: next,
                            });
                            void generatePreview();
                            setStatusTip('已导入 XFDF 数据并刷新 PDF 预览');
                          };
                          input.click();
                        }}
                      >
                        导入 XFDF
                      </button>
                    )}
                    {features.sanitize && editorEnabled && (
                      <button
                        type="button"
                        className="univer-pdf-mini-btn"
                        onClick={() => {
                          const cleaned = sanitizePdfUnit(unit.save());
                          commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                            unitId: unit.getUnitId(),
                            snapshot: cleaned,
                          });
                          void generatePreview();
                          setStatusTip('已完成元数据与批注清理 (Sanitize)');
                        }}
                      >
                        脱敏清理
                      </button>
                    )}
                  </div>
                )}
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11.5 }}>
                  <input
                    type="checkbox"
                    checked={enableAuditSeal}
                    onChange={(e) => {
                      const checked = e.target.checked;
                      setEnableAuditSeal(checked);
                      void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, undefined, checked);
                    }}
                  />
                  <UiShieldSealIcon style={{ color: '#4E5565' }} />
                  <span>附加 SHA-256 防篡改签章摘要</span>
                </label>
                {enableAuditSeal && (
                  <input
                    type="text"
                    placeholder="签章责任人 / 机构名称"
                    value={auditSigner}
                    onChange={(e) => setAuditSigner(e.target.value)}
                    style={{
                      border: '1px solid #D5D8DF',
                      borderRadius: 6,
                      padding: '4px 8px',
                      fontSize: 11,
                      color: '#1B1C1F',
                      background: '#FFFFFF',
                    }}
                  />
                )}
                <div
                  style={{
                    padding: '6px 8px',
                    background: '#F9FAFB',
                    border: '1px solid #E3E5EA',
                    borderRadius: 6,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 5,
                  }}
                >
                  <div style={{ fontSize: 11, fontWeight: 600, color: '#1B1C1F' }}>针式硬件偏移补偿 X/Y (mm)</div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                    <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, color: '#4E5565' }}>
                      <span>X:</span>
                      <input
                        type="number"
                        step="0.5"
                        value={printerOffsetXMm}
                        onChange={(e) => {
                          const nextX = Number(e.target.value) || 0;
                          setPrinterOffsetXMm(nextX);
                          void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
                            printerOffsetXMm: nextX,
                          });
                        }}
                        style={{
                          width: '100%',
                          border: '1px solid #D5D8DF',
                          borderRadius: 4,
                          padding: '2px 5px',
                          fontSize: 11,
                          color: '#1B1C1F',
                          background: '#FFFFFF',
                        }}
                      />
                    </label>
                    <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, color: '#4E5565' }}>
                      <span>Y:</span>
                      <input
                        type="number"
                        step="0.5"
                        value={printerOffsetYMm}
                        onChange={(e) => {
                          const nextY = Number(e.target.value) || 0;
                          setPrinterOffsetYMm(nextY);
                          void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
                            printerOffsetYMm: nextY,
                          });
                        }}
                        style={{
                          width: '100%',
                          border: '1px solid #D5D8DF',
                          borderRadius: 4,
                          padding: '2px 5px',
                          fontSize: 11,
                          color: '#1B1C1F',
                          background: '#FFFFFF',
                        }}
                      />
                    </label>
                  </div>
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    disabled={rendering}
                    onClick={handleDownloadCalibrationGrid}
                  >
                    <UiRulerGridIcon />
                    <span>下载毫米校准测试尺 PDF</span>
                  </button>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                  <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5, color: '#31363F' }}>
                    <span>中文矢量可检索模式</span>
                    <select
                      value={cjkTextMode}
                      onChange={(e) => {
                        const mode = e.target.value as PdfCjkTextMode;
                        setCjkTextMode(mode);
                        void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
                          cjkTextMode: mode,
                        });
                      }}
                      style={{
                        border: '1px solid #D5D8DF',
                        borderRadius: 4,
                        padding: '2px 5px',
                        fontSize: 11,
                        color: '#1B1C1F',
                        background: '#FFFFFF',
                      }}
                    >
                      <option value="raster-hd">高清栅格模式 (3x DPI PNG)</option>
                      <option value="cid-vector">中文矢量可检索模式 (cid-vector 0KB)</option>
                      <option value="subset-ttf">TTF 字体子集矢量内嵌 (subset-ttf)</option>
                    </select>
                  </label>
                  {cjkTextMode === 'subset-ttf' && (
                    <button
                      type="button"
                      className="univer-pdf-mini-btn"
                      onClick={() => {
                        const input = document.createElement('input');
                        input.type = 'file';
                        input.accept = '.ttf';
                        input.onchange = async () => {
                          const file = input.files?.[0];
                          if (!file) return;
                          const bytes = new Uint8Array(await file.arrayBuffer());
                          setCustomFontBytes(bytes);
                          setCustomFontName(file.name);
                          void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
                            cjkTextMode: 'subset-ttf',
                            customFontBytes: bytes,
                          });
                        };
                        input.click();
                      }}
                    >
                      {customFontName ? `已载入字体: ${customFontName}` : '上传 .ttf 字体启用子集化内嵌'}
                    </button>
                  )}
                </div>
                {showExportControls && splitMergeQuickBox}
                <div className="univer-pdf-btn-row">
                  <button
                    type="button"
                    className="univer-pdf-mini-btn is-primary"
                    disabled={rendering}
                    onClick={() => void generatePreview()}
                  >
                    {rendering ? '渲染中...' : '重新生成 PDF'}
                  </button>
                  {showExportControls && (
                    <>
                      <button
                        type="button"
                        className="univer-pdf-mini-btn"
                        disabled={rendering}
                        onClick={() => {
                          const baseObj = unit.save().metadata?.sampleData ?? { orderNo: 'SO-2026-001' };
                          const batchArr = [1, 2, 3].map((n) => ({
                            ...baseObj,
                            orderNo: `BATCH-2026-00${n}`,
                            batchSeq: n,
                          }));
                          const txt = JSON.stringify(batchArr, null, 2);
                          setSampleJsonText(txt);
                          void generatePreview(txt);
                        }}
                      >
                        批量套打 (3单合并)
                      </button>
                      <button
                        type="button"
                        data-testid="yudao-io-export-download"
                        className="univer-pdf-mini-btn"
                        style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
                        disabled={rendering}
                        onClick={() => void handleExportAndDownload()}
                      >
                        <UiDownloadIcon />
                        <span>下载 PDF 文件</span>
                      </button>
                    </>
                  )}
                  {features.print && (
                    <button
                      type="button"
                      className="univer-pdf-mini-btn"
                      style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
                      disabled={rendering}
                      onClick={handleBrowserPrint}
                    >
                      <UiPrinterIcon />
                      <span>浏览器打印</span>
                    </button>
                  )}
                  {features.print && (
                    <button
                      type="button"
                      className="univer-pdf-mini-btn"
                      style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
                      disabled={rendering}
                      onClick={handleSilentPrint}
                    >
                      <UiPrinterIcon />
                      <span>静默直打 (Lodop/本地打印助手)</span>
                    </button>
                  )}
                  {ioAdapter.onSave && (
                    <button
                      type="button"
                      className="univer-pdf-mini-btn"
                      style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
                      onClick={handleSaveToHost}
                    >
                      <UiSaveIcon />
                      <span>保存至后端</span>
                    </button>
                  )}
                </div>
                {statusTip && <div className="univer-pdf-status-banner">{statusTip}</div>}
              </div>
            ) : (
              <div className="univer-pdf-modal-side" style={{ width: 320 }}>
                <div className="univer-pdf-modal-label">通用 PDF 导入与导出工作台</div>
                <div style={{ fontSize: 12, color: '#4E5565', lineHeight: 1.55 }}>
                  当前处于通用 PDF 文档/批注模式（未开启数据集绑定）。可选择浏览器或服务端通道完成 PDF 导入审核与导出下载。
                </div>
                {unifiedIoSection}
                {showExportControls && (
                  <>
                    <button
                      type="button"
                      data-testid="yudao-io-export-download"
                      className="univer-pdf-mini-btn is-primary"
                      style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                      disabled={rendering}
                      onClick={() => void handleExportAndDownload()}
                    >
                      <UiDownloadIcon />
                      <span>下载标准 PDF 文件</span>
                    </button>
                    <button
                      type="button"
                      className="univer-pdf-mini-btn"
                      style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                      disabled={rendering}
                      onClick={handleDownloadCalibrationGrid}
                    >
                      <UiRulerGridIcon />
                      <span>下载毫米校准测试尺 PDF</span>
                    </button>
                    <label className="univer-pdf-checkbox-row" style={{ fontSize: 11.5 }}>
                      <input
                        type="checkbox"
                        checked={enableAuditSeal}
                        onChange={(e) => {
                          const checked = e.target.checked;
                          setEnableAuditSeal(checked);
                          void generatePreview(
                            sampleJsonText,
                            watermarkText,
                            excludeBasePdf,
                            ioTarget,
                            undefined,
                            checked
                          );
                        }}
                      />
                      <UiShieldSealIcon style={{ color: '#4E5565' }} />
                      <span>附加 SHA-256 防篡改签章摘要</span>
                    </label>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                      <div style={{ fontSize: 11, fontWeight: 600, color: '#1B1C1F' }}>针式硬件偏移补偿 X/Y (mm)</div>
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                        <input
                          type="number"
                          step="0.5"
                          title="水平偏移 X (mm)"
                          value={printerOffsetXMm}
                          onChange={(e) => {
                            const nextX = Number(e.target.value) || 0;
                            setPrinterOffsetXMm(nextX);
                            void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
                              printerOffsetXMm: nextX,
                            });
                          }}
                          style={{
                            width: '100%',
                            boxSizing: 'border-box',
                            border: '1px solid #D5D8DF',
                            borderRadius: 4,
                            padding: '2px 4px',
                            fontSize: 11,
                            color: '#1B1C1F',
                            background: '#FFFFFF',
                          }}
                        />
                        <input
                          type="number"
                          step="0.5"
                          title="垂直偏移 Y (mm)"
                          value={printerOffsetYMm}
                          onChange={(e) => {
                            const nextY = Number(e.target.value) || 0;
                            setPrinterOffsetYMm(nextY);
                            void generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
                              printerOffsetYMm: nextY,
                            });
                          }}
                          style={{
                            width: '100%',
                            boxSizing: 'border-box',
                            border: '1px solid #D5D8DF',
                            borderRadius: 4,
                            padding: '2px 4px',
                            fontSize: 11,
                            color: '#1B1C1F',
                            background: '#FFFFFF',
                          }}
                        />
                      </div>
                    </div>
                    {splitMergeQuickBox}
                  </>
                )}
                {features.print && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    disabled={rendering}
                    onClick={handleBrowserPrint}
                  >
                    <UiPrinterIcon />
                    <span>浏览器打印</span>
                  </button>
                )}
                {features.print && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    disabled={rendering}
                    onClick={handleSilentPrint}
                  >
                    <UiPrinterIcon />
                    <span>静默直打 (Lodop/本地打印助手)</span>
                  </button>
                )}
                {ioAdapter.onSave && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={handleSaveToHost}
                  >
                    <UiSaveIcon />
                    <span>保存模板至宿主后端</span>
                  </button>
                )}
                {statusTip && <div className="univer-pdf-status-banner">{statusTip}</div>}
              </div>
            )}

            <div className="univer-pdf-modal-viewer">
              <PdfRenderedPagesViewer
                pdfBytes={pdfBytesState}
                previewPassword={previewDecryptPassword}
                hasError={Boolean(ioError)}
              />
            </div>
          </div>
        ) : (
          <div className="univer-pdf-modal-body-json">
            <div className="univer-pdf-json-toolbar">
              <div className="univer-pdf-segmented is-inline">
                <button
                  type="button"
                  className={`univer-pdf-segmented-item ${jsonFormat === 'univer' ? 'is-active' : ''}`}
                  onClick={() => setJsonFormat('univer')}
                >
                  Univer IPdfUnitData 标准契约
                </button>
                <button
                  type="button"
                  className={`univer-pdf-segmented-item ${jsonFormat === 'pdfme' ? 'is-active' : ''}`}
                  onClick={() => setJsonFormat('pdfme')}
                >
                  pdfme Template 兼容格式 (mm)
                </button>
              </div>
              <div className="univer-pdf-btn-row">
                <button
                  type="button"
                  className="univer-pdf-mini-btn"
                  onClick={() => {
                    navigator.clipboard?.writeText(jsonEditorValue);
                    setStatusTip('已复制到剪贴板！');
                  }}
                >
                  复制 JSON
                </button>
                {ioAdapter.onSave && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
                    onClick={handleSaveToHost}
                  >
                    <UiSaveIcon />
                    <span>保存至后端宿主</span>
                  </button>
                )}
                {editorEnabled && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn is-primary"
                    onClick={handleApplyImportedJson}
                  >
                    导入并应用编辑器中的 JSON
                  </button>
                )}
              </div>
            </div>
            {statusTip && <div className="univer-pdf-status-banner">{statusTip}</div>}
            <textarea
              className="univer-pdf-code-editor"
              value={jsonEditorValue}
              onChange={(e) => setJsonEditorValue(e.target.value)}
            />
          </div>
        )}
      </div>
    </div>
  );
};
