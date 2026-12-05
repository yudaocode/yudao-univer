import {
  type DocumentDataModel,
  ICommandService,
  type IDocumentData,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  autoCropCanvasToPngDataUrl,
  DOC_IO_CAPABILITY_FORMATS,
  type DocExportFormat,
  exportBatchDocPdfBytes,
  exportDocHtmlString,
  FillDocDatasetCommand,
  getDocumentStats,
  type IDocImportWarning,
  IDocIoService,
  IDocSdtService,
  type IDocSignatureStroke,
  inspectDocxExportCapabilities,
  renderSignatureStrokesToSvgDataUri,
  ReplaceDocUnitSnapshotCommand,
  validateDocForm,
} from '@yudaocode/univer-docs';
import React, { useEffect, useRef, useState } from 'react';
import { DOC_IMPORT_ACCEPT_EXTENSIONS } from '../../operations/docs-ui.operation';
import {
  type DocIoModalTabKey,
  type DocModalTabMode,
  IDocsUIFeatureService,
} from '../../services/docs-ui-feature.service';

const MODAL_PEN_COLORS = [
  { hex: '#1B1C1F', label: '墨黑' },
  { hex: '#2C53F1', label: '签字蓝' },
  { hex: '#DC2626', label: '朱砂红' },
] as const;

export interface IPendingImportState {
  snapshot: Partial<IDocumentData>;
  warnings: IDocImportWarning[];
  executedBy: 'browser' | 'server';
  fileName: string;
}

export interface IIoErrorState {
  operation: 'import' | 'export';
  failedTarget: 'browser' | 'server';
  message: string;
  exportFormat?: DocExportFormat;
}

export async function runGuardedStagedImport(params: {
  file: File;
  unitId: string;
  activeTarget: 'browser' | 'server';
  ioService: IDocIoService;
  importReqSeqRef: { current: number };
  importAbortRef: { current: AbortController | null };
  onStaged: (pending: IPendingImportState) => void;
  onError: (errState: IIoErrorState) => void;
}): Promise<void> {
  const {
    file,
    unitId,
    activeTarget,
    ioService,
    importReqSeqRef,
    importAbortRef,
    onStaged,
    onError,
  } = params;
  importAbortRef.current?.abort();
  const abortController = new AbortController();
  importAbortRef.current = abortController;
  const reqSeq = ++importReqSeqRef.current;

  try {
    const outcome = await ioService.importDocWithReport(file, {
      unitId,
      target: activeTarget,
      signal: abortController.signal,
    });
    if (reqSeq !== importReqSeqRef.current || abortController.signal.aborted) {
      return;
    }
    const stagedSnap = outcome.snapshot ?? outcome.documentData;
    onStaged({
      snapshot: stagedSnap,
      warnings: outcome.warnings,
      executedBy: outcome.executedBy,
      fileName: outcome.fileName || file.name,
    });
  } catch (err: any) {
    if (
      reqSeq !== importReqSeqRef.current ||
      abortController.signal.aborted ||
      err?.name === 'AbortError'
    ) {
      return;
    }
    const message = err?.message || String(err);
    onError({
      operation: 'import',
      failedTarget: activeTarget,
      message,
    });
  }
}

export function confirmStagedDocImport(params: {
  commandService: { syncExecuteCommand: (id: string, params?: any) => boolean };
  unitId: string;
  pendingImport: IPendingImportState;
}): { ok: true; statusTip: string } | { ok: false; ioError: IIoErrorState; statusTip: string } {
  const { commandService, unitId, pendingImport } = params;
  if (!pendingImport.snapshot?.body) {
    const missingBodyMsg = '导入快照缺少有效正文结构（body），无法覆盖当前设计器文档';
    return {
      ok: false,
      ioError: {
        operation: 'import',
        failedTarget: pendingImport.executedBy,
        message: missingBodyMsg,
      },
      statusTip: `导入应用失败: ${missingBodyMsg}`,
    };
  }
  const applied = commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
    unitId,
    snapshot: pendingImport.snapshot,
  });
  if (!applied) {
    const applyErrMsg = '应用导入快照到当前设计器失败（文档处于只读模式或快照结构不合法）';
    return {
      ok: false,
      ioError: {
        operation: 'import',
        failedTarget: pendingImport.executedBy,
        message: applyErrMsg,
      },
      statusTip: `导入应用失败: ${applyErrMsg}`,
    };
  }
  return {
    ok: true,
    statusTip: '已应用到当前设计器，请由宿主保存',
  };
}

function inferExtFromFileName(fileName: string): string {
  const m = fileName.trim().toLowerCase().match(/\.([^.]+)$/);
  if (!m) return 'docx';
  if (m[1] === 'markdown') return 'md';
  if (m[1] === 'htm') return 'html';
  return m[1];
}

function repaintModalSignatureCanvas(
  canvas: HTMLCanvasElement | null,
  strokes: IDocSignatureStroke[]
): void {
  const ctx = canvas?.getContext('2d');
  if (!canvas || !ctx) return;
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  for (const s of strokes) {
    if (s.points.length === 0) continue;
    ctx.strokeStyle = s.color;
    ctx.lineWidth = s.lineWidth;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(s.points[0].x, s.points[0].y);
    for (let i = 1; i < s.points.length; i++) {
      ctx.lineTo(s.points[i].x, s.points[i].y);
    }
    if (s.points.length === 1) {
      ctx.lineTo(s.points[0].x + 0.1, s.points[0].y + 0.1);
    }
    ctx.stroke();
  }
}

export const DocPreviewAndIoModal: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const ioService = useDependency(IDocIoService);
  const sdtService = useDependency(IDocSdtService);
  const featureService = useDependency(IDocsUIFeatureService);

  const open = useObservable(featureService.modalOpen$, featureService.isModalOpen());
  const tab = useObservable(featureService.modalTab$, featureService.getModalTab());
  const features = useObservable(featureService.features$, featureService.getFeatures());
  const ioModalConfig = useObservable(
    featureService.ioModal$,
    featureService.getIoModalConfig()
  );
  const ioAdapter = useObservable(ioService.adapter$, ioService.getAdapter());

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    false,
    [instanceService]
  );

  const [datasetText, setDatasetText] = useState('{}');
  const [previewHtml, setPreviewHtml] = useState('');
  const [jsonEditorText, setJsonEditorText] = useState('');
  const [statusTip, setStatusTip] = useState('');
  const [watermarkText, setWatermarkText] = useState('');
  const [redHeaderTitle, setRedHeaderTitle] = useState('');
  const [straddleSealText, setStraddleSealText] = useState('');
  const [showLineNumbers, setShowLineNumbers] = useState(false);
  const [printFieldsOnly, setPrintFieldsOnly] = useState(false);
  const [signatureDataUrl, setSignatureDataUrl] = useState('');
  const [sigStrokes, setSigStrokes] = useState<IDocSignatureStroke[]>([]);
  const [sigPenColor, setSigPenColor] = useState('#1B1C1F');
  const [isDrawingSig, setIsDrawingSig] = useState(false);
  const [ioTarget, setIoTarget] = useState<'browser' | 'server'>('browser');
  const [exportFormat, setExportFormat] = useState<DocExportFormat>('docx');
  const [skipDatasetOnExport, setSkipDatasetOnExport] = useState(false);
  const [selectedImportFile, setSelectedImportFile] = useState<File | null>(null);
  const [pendingImport, setPendingImport] = useState<IPendingImportState | null>(null);
  const [ioError, setIoError] = useState<IIoErrorState | null>(null);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const sigCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const iframeRef = useRef<HTMLIFrameElement | null>(null);
  const importReqSeqRef = useRef<number>(0);
  const importAbortRef = useRef<AbortController | null>(null);

  useEffect(() => {
    if (!open) {
      importReqSeqRef.current += 1;
      importAbortRef.current?.abort();
      importAbortRef.current = null;
      return;
    }
    if (!unit) return;
    const snap = unit.getSnapshot();
    const meta = sdtService.getTemplateMetadata(unit.getUnitId());
    const initialData = meta.sampleData ?? {};
    setDatasetText(JSON.stringify(initialData, null, 2));
    setPreviewHtml(
      exportDocHtmlString(snap, features.datasetBinding ? initialData : undefined, {
        watermarkText,
        redHeaderTitle,
      })
    );
    setJsonEditorText(JSON.stringify(snap, null, 2));

    const caps = ioService.getIoCapabilities();
    const activeOp = tab === 'import' ? 'import' : 'export';
    const activeFmt = tab === 'import' ? 'docx' : exportFormat;
    const resolvedDefault =
      caps.defaultIoTarget === 'browser'
        ? 'browser'
        : caps.defaultIoTarget === 'server'
          ? 'server'
          : (caps.formats[activeOp]?.[activeFmt]?.defaultTarget ?? caps.recommendedDefaultTarget);
    setIoTarget(resolvedDefault);
    setPendingImport(null);
    setIoError(null);
    setStatusTip('');
  }, [open, unit, features.datasetBinding, sdtService, ioService, ioAdapter]);

  if (!open || !unit || !features.builtinPreviewModal) return null;

  const snapshot = unit.getSnapshot();
  const validation = validateDocForm(snapshot);
  const ioCaps = ioService.getIoCapabilities();
  const exportCapReport = inspectDocxExportCapabilities(snapshot);
  const snapSizeKb = (exportCapReport.snapshotByteSize / 1024).toFixed(1);
  const isCustomBackendAdapter = Boolean(
    ioAdapter.exportDoc || ioAdapter.importDoc || ioAdapter.onSave
  );

  const hasCompactTabs = Boolean(ioModalConfig?.tabs && ioModalConfig.tabs.length > 0);
  const visibleTabs: DocIoModalTabKey[] = hasCompactTabs
    ? ioModalConfig!.tabs!
    : [
        'import',
        'preview',
        ...(features.sdtControls ? (['form'] as const) : []),
        'json',
      ];
  const effectiveTab: DocModalTabMode = visibleTabs.includes(tab as DocIoModalTabKey)
    ? tab
    : tab === 'preview' && visibleTabs.includes('export')
      ? 'export'
      : tab === 'preview' && visibleTabs.includes('print')
        ? 'print'
        : ((visibleTabs[0] ?? 'preview') as DocModalTabMode);
  const showPipelineBadge = ioModalConfig?.showPipelineBadge !== false;

  const activeCapabilityOp: 'import' | 'export' =
    effectiveTab === 'import' ? 'import' : 'export';
  const activeFormatMatrix = ioCaps.formats[activeCapabilityOp];
  const browserSupportedFormats = DOC_IO_CAPABILITY_FORMATS.filter(
    (fmt) => activeFormatMatrix[fmt]?.browser
  );
  const serverSupportedFormats = DOC_IO_CAPABILITY_FORMATS.filter(
    (fmt) => activeFormatMatrix[fmt]?.server
  );

  const refreshHtmlPreview = (overrides?: {
    wm?: string;
    red?: string;
    seal?: string;
    lineNo?: boolean;
    fieldsOnly?: boolean;
    sig?: string;
  }) => {
    try {
      const parsedRaw = features.datasetBinding ? JSON.parse(datasetText) : undefined;
      const singleData = Array.isArray(parsedRaw) ? parsedRaw[0] : parsedRaw;
      setPreviewHtml(
        exportDocHtmlString(unit.getSnapshot(), singleData, {
          watermarkText: overrides?.wm ?? watermarkText,
          redHeaderTitle: overrides?.red ?? redHeaderTitle,
          straddleSealText: overrides?.seal ?? straddleSealText,
          showLineNumbers: overrides?.lineNo ?? showLineNumbers,
          printFieldsOnly: overrides?.fieldsOnly ?? printFieldsOnly,
          signatureImageDataUrl: overrides?.sig ?? signatureDataUrl,
        })
      );
      setStatusTip('已刷新动态套打预览');
    } catch (err: any) {
      setStatusTip(`数据集 JSON 解析失败: ${err?.message || String(err)}`);
    }
  };

  const handleApplyDatasetToEditor = () => {
    try {
      const parsedRaw = JSON.parse(datasetText);
      const parsed = Array.isArray(parsedRaw) ? parsedRaw[0] ?? {} : parsedRaw;
      commandService.syncExecuteCommand(FillDocDatasetCommand.id, {
        unitId: unit.getUnitId(),
        data: parsed,
      });
      setStatusTip('已将数据集填充至当前编辑器文档（支持 Ctrl+Z 撤销）');
      setPreviewHtml(exportDocHtmlString(unit.getSnapshot(), undefined, { printFieldsOnly }));
    } catch (err: any) {
      setStatusTip(`填充失败: ${err?.message || String(err)}`);
    }
  };

  const triggerBlobDownload = (bytes: Uint8Array, mime: string, downloadName: string) => {
    if (
      typeof document !== 'undefined' &&
      typeof URL !== 'undefined' &&
      typeof URL.createObjectURL === 'function'
    ) {
      const ab = bytes.buffer.slice(
        bytes.byteOffset,
        bytes.byteOffset + bytes.byteLength
      ) as ArrayBuffer;
      const blob = new Blob([ab], { type: mime });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = downloadName;
      a.click();
      setTimeout(() => {
        try {
          URL.revokeObjectURL(url);
        } catch {
          // ignore
        }
      }, 1000);
    }
  };

  const runExport = async (
    format: DocExportFormat,
    targetOverride?: 'browser' | 'server'
  ): Promise<void> => {
    const activeTarget = targetOverride ?? ioTarget;
    setIoError(null);
    try {
      const parsedRaw =
        features.datasetBinding && !skipDatasetOnExport ? JSON.parse(datasetText) : undefined;
      const parsedData = Array.isArray(parsedRaw) ? parsedRaw[0] : parsedRaw;
      const bytes = await ioService.exportDoc({
        unitId: unit.getUnitId(),
        snapshot: unit.getSnapshot(),
        format,
        data: parsedData,
        pdfOptions:
          format === 'pdf' || format === 'html' || format === 'docx'
            ? {
                redHeaderText: redHeaderTitle || undefined,
                watermarkText: watermarkText || undefined,
                straddleSealText: straddleSealText || undefined,
                signatureImageDataUrl: signatureDataUrl || undefined,
                showLineNumbers,
                printFieldsOnly,
              }
            : undefined,
        target: activeTarget,
      });
      const mime =
        format === 'docx'
          ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
          : format === 'pdf'
            ? 'application/pdf'
            : format === 'rtf' || format === 'doc'
              ? 'application/rtf'
              : format === 'odt'
                ? 'application/vnd.oasis.opendocument.text'
                : format === 'md'
                  ? 'text/markdown;charset=utf-8'
                  : format === 'txt'
                    ? 'text/plain;charset=utf-8'
                    : format === 'json'
                      ? 'application/json;charset=utf-8'
                      : 'text/html;charset=utf-8';
      triggerBlobDownload(bytes, mime, `${snapshot.title || 'document'}.${format}`);
      const channelLabel =
        activeTarget === 'server' ? `服务端处理 (${ioAdapter.name})` : '浏览器处理';
      setStatusTip(`已通过 ${channelLabel} 导出 .${format} 文件`);
    } catch (err: any) {
      const message = err?.message || String(err);
      setIoError({
        operation: 'export',
        failedTarget: activeTarget,
        message,
        exportFormat: format,
      });
      setStatusTip(`导出失败: ${message}`);
    }
  };

  const handleBatchExportPdf = () => {
    try {
      let records: Array<Record<string, unknown>> = [{}];
      if (features.datasetBinding && datasetText.trim()) {
        const parsed = JSON.parse(datasetText);
        if (Array.isArray(parsed)) {
          records = parsed.length > 0 ? parsed : [{}];
        } else if (parsed && typeof parsed === 'object' && Array.isArray((parsed as any).records)) {
          records = (parsed as any).records;
        } else if (parsed && typeof parsed === 'object') {
          records = [parsed as Record<string, unknown>];
        }
      }
      const pdfBytes = exportBatchDocPdfBytes(unit.getSnapshot(), records, {
        redHeaderText: redHeaderTitle || undefined,
        watermarkText: watermarkText || undefined,
        straddleSealText: straddleSealText || undefined,
        signatureImageDataUrl: signatureDataUrl || undefined,
        showLineNumbers,
        printFieldsOnly,
      });
      triggerBlobDownload(
        pdfBytes,
        'application/pdf',
        `${snapshot.title || 'document'}_batch_${records.length}.pdf`
      );
      setStatusTip(`已批量套打合并导出 ${records.length} 份记录为单份连续 PDF`);
    } catch (err: any) {
      setStatusTip(`批量合并导出 PDF 失败: ${err?.message || String(err)}`);
    }
  };

  const runImportFile = async (
    file: File,
    targetOverride?: 'browser' | 'server'
  ): Promise<void> => {
    const activeTarget = targetOverride ?? ioTarget;
    setSelectedImportFile(file);
    setIoError(null);
    setPendingImport(null);
    await runGuardedStagedImport({
      file,
      unitId: unit.getUnitId(),
      activeTarget,
      ioService,
      importReqSeqRef,
      importAbortRef,
      onStaged: (staged) => {
        setPendingImport(staged);
        if (staged.snapshot.body) {
          setPreviewHtml(
            exportDocHtmlString(staged.snapshot as IDocumentData, undefined, { printFieldsOnly })
          );
        }
        setStatusTip(
          `已完成「${staged.fileName}」预解析（尚未覆盖当前设计器文档，请确认后应用）`
        );
      },
      onError: (errState) => {
        setIoError(errState);
        setStatusTip(`导入失败: ${errState.message}`);
      },
    });
  };

  const handleFileInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (ioCaps.defaultIoTarget === 'auto') {
      const ext = inferExtFromFileName(file.name);
      const fmtDef = ioCaps.formats.import[ext]?.defaultTarget;
      if (fmtDef && fmtDef !== ioTarget) {
        setIoTarget(fmtDef);
        void runImportFile(file, fmtDef);
        return;
      }
    }
    void runImportFile(file, ioTarget);
  };

  const handleConfirmStagedImport = () => {
    if (!pendingImport) return;
    const result = confirmStagedDocImport({
      commandService,
      unitId: unit.getUnitId(),
      pendingImport,
    });
    if (!result.ok) {
      setIoError(result.ioError);
      setStatusTip(result.statusTip);
      return;
    }
    setPendingImport(null);
    setIoError(null);
    setJsonEditorText(JSON.stringify(unit.getSnapshot(), null, 2));
    setPreviewHtml(exportDocHtmlString(unit.getSnapshot(), undefined, { printFieldsOnly }));
    setStatusTip(result.statusTip);
  };

  const handleCancelStagedImport = () => {
    importReqSeqRef.current += 1;
    importAbortRef.current?.abort();
    importAbortRef.current = null;
    setPendingImport(null);
    setPreviewHtml(exportDocHtmlString(unit.getSnapshot(), undefined, { printFieldsOnly }));
    setStatusTip('已取消本次导入，当前设计器文档未做修改');
  };

  const handleSwitchTargetAndRetry = () => {
    if (!ioError) return;
    const nextTarget: 'browser' | 'server' =
      ioError.failedTarget === 'browser' ? 'server' : 'browser';
    setIoTarget(nextTarget);
    setIoError(null);
    if (ioError.operation === 'import' && selectedImportFile) {
      void runImportFile(selectedImportFile, nextTarget);
    } else if (ioError.operation === 'export') {
      void runExport(ioError.exportFormat ?? exportFormat, nextTarget);
    }
  };

  const handleSaveToHost = async () => {
    try {
      const ok = await ioService.saveToHost({
        unitId: unit.getUnitId(),
        snapshot: unit.getSnapshot(),
      });
      setStatusTip(
        ok
          ? `已通过后端保存钩子 (${ioAdapter.name || 'custom'}) 持久化文档模板！`
          : '当前未配置 onSave 宿主保存钩子'
      );
    } catch (err: any) {
      setStatusTip(`保存失败: ${err?.message || String(err)}`);
    }
  };

  const stagedStats = pendingImport?.snapshot?.body
    ? getDocumentStats(pendingImport.snapshot as IDocumentData)
    : null;

  const renderIoControlCard = (opts?: { hideFilePicker?: boolean }) => (
    <div
      style={{
        padding: '8px 10px',
        background: '#ffffff',
        border: '1px solid #e3e5ea',
        borderRadius: 8,
        display: 'flex',
        flexDirection: 'column',
        gap: 6,
      }}
    >
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5 }}>
        <span style={{ fontWeight: 600, color: '#1b1c1f' }}>
          导入/导出处理通道（默认: {ioCaps.defaultIoTarget}）
        </span>
        <span style={{ fontSize: 10.5, color: '#7d8698' }}>快照 {snapSizeKb} KB</span>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
        <button
          type="button"
          data-testid="yudao-io-target-browser"
          className={`yudao-doc-segmented-btn ${ioTarget === 'browser' ? 'is-active' : ''}`}
          style={{
            display: 'flex',
            flexDirection: 'column',
            alignItems: 'flex-start',
            gap: 3,
            padding: '6px 8px',
            border: `1px solid ${ioTarget === 'browser' ? '#2c53f1' : '#e3e5ea'}`,
            borderRadius: 6,
            background: ioTarget === 'browser' ? '#f3f5ff' : '#f9fafb',
            textAlign: 'left',
          }}
          onClick={() => setIoTarget('browser')}
        >
          <span style={{ fontWeight: 600, fontSize: 11.5, color: '#1b1c1f' }}>浏览器处理</span>
          <span style={{ fontSize: 9.5, color: '#4e5565', lineHeight: 1.3 }}>
            {browserSupportedFormats.length > 0
              ? browserSupportedFormats.join(' / ')
              : '未启用本地格式'}
          </span>
        </button>

        <button
          type="button"
          data-testid="yudao-io-target-server"
          className={`yudao-doc-segmented-btn ${ioTarget === 'server' ? 'is-active' : ''}`}
          style={{
            display: 'flex',
            flexDirection: 'column',
            alignItems: 'flex-start',
            gap: 3,
            padding: '6px 8px',
            border: `1px solid ${ioTarget === 'server' ? '#2c53f1' : '#e3e5ea'}`,
            borderRadius: 6,
            background: ioTarget === 'server' ? '#f3f5ff' : '#f9fafb',
            textAlign: 'left',
          }}
          onClick={() => setIoTarget('server')}
        >
          <span style={{ fontWeight: 600, fontSize: 11.5, color: '#1b1c1f' }}>服务端处理</span>
          <span style={{ fontSize: 9.5, color: '#4e5565', lineHeight: 1.3 }}>
            {serverSupportedFormats.length > 0
              ? serverSupportedFormats.join(' / ')
              : '未接入'}
          </span>
        </button>
      </div>

      {!opts?.hideFilePicker && (
        <>
          <input
            ref={fileInputRef}
            type="file"
            data-testid="yudao-io-file-input"
            accept={DOC_IMPORT_ACCEPT_EXTENSIONS}
            style={{ display: 'none' }}
            onChange={handleFileInputChange}
          />

          <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <button
              type="button"
              data-testid="yudao-io-pick-file"
              className="yudao-doc-mini-btn"
              style={{ flex: 1 }}
              onClick={() => {
                if (fileInputRef.current) {
                  fileInputRef.current.value = '';
                  fileInputRef.current.click();
                }
              }}
            >
              选择文件预导入
            </button>
            {selectedImportFile && !pendingImport && (
              <span
                style={{
                  fontSize: 10.5,
                  color: '#4e5565',
                  maxWidth: 130,
                  overflow: 'hidden',
                  textOverflow: 'ellipsis',
                  whiteSpace: 'nowrap',
                }}
                title={selectedImportFile.name}
              >
                {selectedImportFile.name}
              </span>
            )}
          </div>
        </>
      )}

      {pendingImport && (
        <div
          data-testid="yudao-io-staged-result"
          style={{
            padding: '8px',
            borderRadius: 6,
            background: '#f3f5ff',
            border: '1px solid #d2dafa',
            display: 'flex',
            flexDirection: 'column',
            gap: 6,
            fontSize: 11,
            color: '#1b1c1f',
          }}
        >
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
            <strong style={{ wordBreak: 'break-all' }}>{pendingImport.fileName}</strong>
            <span
              style={{
                fontSize: 10,
                padding: '1px 6px',
                borderRadius: 999,
                background: '#ffffff',
                border: '1px solid #d2dafa',
                color: '#2c53f1',
                flexShrink: 0,
              }}
            >
              {pendingImport.executedBy === 'server' ? '服务端处理' : '浏览器处理'}
            </span>
          </div>
          {stagedStats && (
            <div style={{ fontSize: 10.5, color: '#4e5565' }}>
              段落 {stagedStats.paragraphCount} · 表格 {stagedStats.tableCount} · 控件{' '}
              {stagedStats.sdtTotalCount}
            </div>
          )}
          <ul
            data-testid="yudao-io-warnings"
            style={{
              margin: 0,
              paddingLeft: pendingImport.warnings.length > 0 ? 16 : 0,
              listStyle: pendingImport.warnings.length > 0 ? 'disc' : 'none',
              fontSize: 10.5,
              color: '#4e5565',
            }}
          >
            {pendingImport.warnings.length === 0 ? (
              <li>无格式降级告警</li>
            ) : (
              pendingImport.warnings.map((w, idx) => (
                <li key={`${w.code}-${idx}`}>{w.message}</li>
              ))
            )}
          </ul>
          <div style={{ display: 'flex', gap: 6 }}>
            <button
              type="button"
              data-testid="yudao-io-confirm-import"
              className="yudao-doc-mini-btn is-primary"
              style={{ flex: 1 }}
              onClick={handleConfirmStagedImport}
            >
              确认应用到设计器
            </button>
            <button
              type="button"
              data-testid="yudao-io-cancel-import"
              className="yudao-doc-mini-btn"
              onClick={handleCancelStagedImport}
            >
              取消本次导入
            </button>
          </div>
        </div>
      )}

      {ioError && (
        <div
          data-testid="yudao-io-error-banner"
          style={{
            padding: '7px 8px',
            borderRadius: 6,
            background: '#fef2f2',
            border: '1px solid #fecaca',
            color: '#b91c1c',
            fontSize: 11,
            display: 'flex',
            flexDirection: 'column',
            gap: 6,
          }}
        >
          <div style={{ lineHeight: 1.4 }}>{ioError.message}</div>
          <button
            type="button"
            data-testid="yudao-io-switch-retry"
            className="yudao-doc-mini-btn"
            onClick={handleSwitchTargetAndRetry}
          >
            {`切换为「${ioError.failedTarget === 'browser' ? '服务端处理' : '浏览器处理'}」重试`}
          </button>
        </div>
      )}

      {features.datasetBinding && ioTarget === 'browser' && (
        <label style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 11, color: '#31363f', cursor: 'pointer' }}>
          <input
            type="checkbox"
            checked={skipDatasetOnExport}
            onChange={(e) => setSkipDatasetOnExport(e.target.checked)}
          />
          <span>仅编码当前快照（不重复执行数据集填数）</span>
        </label>
      )}
    </div>
  );

  const tabLabels: Record<DocIoModalTabKey, string> = {
    import: '文档导入',
    export: '文档导出',
    print: '打印预览',
    preview: '套打预览与导出',
    form: '结构化表单校验与取值',
    json: '{ } Univer IDocumentData 契约',
  };

  const isSplitPaneTab =
    effectiveTab === 'import' ||
    effectiveTab === 'export' ||
    effectiveTab === 'print' ||
    effectiveTab === 'preview';
  const showPrintSettingsSection =
    !hasCompactTabs || effectiveTab === 'print' || effectiveTab === 'preview';
  const showExportActionsSection =
    !hasCompactTabs ||
    effectiveTab === 'export' ||
    effectiveTab === 'print' ||
    effectiveTab === 'preview';

  return (
    <div className="yudao-doc-modal-backdrop" onClick={() => featureService.closeModal()}>
      <div
        className="yudao-doc-modal-card"
        data-testid="yudao-io-modal"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="yudao-doc-modal-header">
          <div className="yudao-doc-modal-tabs">
            {visibleTabs.map((tabKey) => (
              <button
                key={tabKey}
                type="button"
                data-testid={`yudao-io-tab-${tabKey}`}
                className={`yudao-doc-modal-tab ${effectiveTab === tabKey ? 'is-active' : ''}`}
                onClick={() => featureService.setModalTab(tabKey)}
              >
                {tabLabels[tabKey]}
              </button>
            ))}
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            {showPipelineBadge && (
              <span
                data-testid="yudao-io-pipeline-badge"
                style={{
                  fontSize: 11,
                  padding: '3px 8px',
                  borderRadius: 999,
                  background: isCustomBackendAdapter ? '#f3f5ff' : '#eeeff1',
                  color: isCustomBackendAdapter ? '#2c53f1' : '#4e5565',
                  border: `1px solid ${isCustomBackendAdapter ? '#d2dafa' : '#e3e5ea'}`,
                  fontWeight: 500,
                }}
              >
                IO 管道: {ioAdapter.name || 'frontend-default'}
              </span>
            )}
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => featureService.closeModal()}
            >
              关闭
            </button>
          </div>
        </div>

        {isSplitPaneTab ? (
          <div style={{ flex: 1, minHeight: 0, display: 'flex' }}>
            <div
              style={{
                width: features.datasetBinding ? 356 : 290,
                borderRight: '1px solid #e3e5ea',
                padding: 14,
                display: 'flex',
                flexDirection: 'column',
                gap: 8,
                background: '#f9fafb',
                overflowY: 'auto',
              }}
            >
              {effectiveTab === 'import' && renderIoControlCard()}
              {hasCompactTabs && effectiveTab === 'export' && renderIoControlCard({ hideFilePicker: true })}

              {features.datasetBinding ? (
                <>
                  <div style={{ fontSize: 12, fontWeight: 600, color: '#1b1c1f' }}>
                    业务数据集 JSON（支持单条对象或批量数组 [...]）
                  </div>
                  <textarea
                    className="yudao-doc-code-area"
                    value={datasetText}
                    onChange={(e) => setDatasetText(e.target.value)}
                  />
                  <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                    <button type="button" className="yudao-doc-mini-btn" onClick={() => refreshHtmlPreview()}>
                      刷新右侧预览
                    </button>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn"
                      onClick={handleApplyDatasetToEditor}
                    >
                      填充至主文档
                    </button>
                  </div>
                </>
              ) : (
                <div style={{ fontSize: 12, color: '#4e5565', lineHeight: 1.6 }}>
                  支持按次选择浏览器本地引擎或服务端接口导入/导出标准 <code>.docx</code>、<code>.pdf</code>、<code>.html</code>、<code>.md</code> 等文档格式。
                </div>
              )}

              {showPrintSettingsSection && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6, paddingTop: 4, borderTop: '1px solid #e3e5ea' }}>
                <input
                  type="text"
                  placeholder="公文红头版头（如：集团红头文件）"
                  value={redHeaderTitle}
                  onChange={(e) => {
                    setRedHeaderTitle(e.target.value);
                    refreshHtmlPreview({ red: e.target.value });
                  }}
                  style={{
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    padding: '5px 8px',
                    fontSize: 11.5,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                />
                <input
                  type="text"
                  placeholder="防伪斜向平铺水印（如：内部机密）"
                  value={watermarkText}
                  onChange={(e) => {
                    setWatermarkText(e.target.value);
                    refreshHtmlPreview({ wm: e.target.value });
                  }}
                  style={{
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    padding: '5px 8px',
                    fontSize: 11.5,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                />
                <input
                  type="text"
                  placeholder="跨页骑缝章主体（如：公司合同专用章）"
                  value={straddleSealText}
                  onChange={(e) => {
                    setStraddleSealText(e.target.value);
                    refreshHtmlPreview({ seal: e.target.value });
                  }}
                  style={{
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    padding: '5px 8px',
                    fontSize: 11.5,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                />
                <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5, color: '#31363f', cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={showLineNumbers}
                    onChange={(e) => {
                      setShowLineNumbers(e.target.checked);
                      refreshHtmlPreview({ lineNo: e.target.checked });
                    }}
                  />
                  <span>显示法务左侧行号 (Line Numbers)</span>
                </label>

                <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5, color: '#31363f', cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={printFieldsOnly}
                    onChange={(e) => {
                      setPrintFieldsOnly(e.target.checked);
                      refreshHtmlPreview({ fieldsOnly: e.target.checked });
                    }}
                  />
                  <span>仅套打填空值 (隐藏固定正文)</span>
                </label>

                <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11 }}>
                    <span style={{ fontWeight: 600, color: '#31363f' }}>落款手写签名板</span>
                    <div style={{ display: 'flex', gap: 4 }}>
                      <button
                        type="button"
                        className="yudao-doc-mini-btn"
                        style={{ padding: '1px 6px', fontSize: 10.5 }}
                        disabled={sigStrokes.length === 0}
                        onClick={() => {
                          const next = sigStrokes.slice(0, -1);
                          setSigStrokes(next);
                          repaintModalSignatureCanvas(sigCanvasRef.current, next);
                          const nextUrl =
                            next.length === 0
                              ? ''
                              : (sigCanvasRef.current
                                  ? autoCropCanvasToPngDataUrl(sigCanvasRef.current)
                                  : '') ||
                                renderSignatureStrokesToSvgDataUri(next)?.dataUri ||
                                '';
                          setSignatureDataUrl(nextUrl);
                          refreshHtmlPreview({ sig: nextUrl });
                        }}
                      >
                        撤销
                      </button>
                      <button
                        type="button"
                        className="yudao-doc-mini-btn"
                        style={{ padding: '1px 6px', fontSize: 10.5 }}
                        onClick={() => {
                          setSigStrokes([]);
                          repaintModalSignatureCanvas(sigCanvasRef.current, []);
                          setSignatureDataUrl('');
                          refreshHtmlPreview({ sig: '' });
                        }}
                      >
                        清空签名
                      </button>
                    </div>
                  </div>
                  <div style={{ display: 'flex', gap: 4 }}>
                    {MODAL_PEN_COLORS.map((pen) => (
                      <button
                        key={pen.hex}
                        type="button"
                        className={`yudao-doc-mini-btn ${sigPenColor === pen.hex ? 'is-soft-primary' : ''}`}
                        style={{ padding: '1px 6px', fontSize: 10.5 }}
                        onClick={() => setSigPenColor(pen.hex)}
                      >
                        <span
                          style={{
                            display: 'inline-block',
                            width: 7,
                            height: 7,
                            borderRadius: 999,
                            background: pen.hex,
                            marginRight: 4,
                          }}
                        />
                        {pen.label}
                      </button>
                    ))}
                  </div>
                  <canvas
                    ref={sigCanvasRef}
                    width={260}
                    height={64}
                    style={{
                      border: '1px dashed #e3e5ea',
                      borderRadius: 6,
                      background: '#ffffff',
                      cursor: 'crosshair',
                      touchAction: 'none',
                    }}
                    onPointerDown={(e) => {
                      const cvs = sigCanvasRef.current;
                      if (!cvs) return;
                      const rect = cvs.getBoundingClientRect();
                      const pt = { x: e.clientX - rect.left, y: e.clientY - rect.top };
                      const next: IDocSignatureStroke[] = [
                        ...sigStrokes,
                        { points: [pt], color: sigPenColor, lineWidth: 2.2 },
                      ];
                      setSigStrokes(next);
                      setIsDrawingSig(true);
                      repaintModalSignatureCanvas(cvs, next);
                    }}
                    onPointerMove={(e) => {
                      if (!isDrawingSig) return;
                      const cvs = sigCanvasRef.current;
                      if (!cvs || sigStrokes.length === 0) return;
                      const rect = cvs.getBoundingClientRect();
                      const pt = { x: e.clientX - rect.left, y: e.clientY - rect.top };
                      const next = [...sigStrokes];
                      const last = next[next.length - 1];
                      next[next.length - 1] = { ...last, points: [...last.points, pt] };
                      setSigStrokes(next);
                      repaintModalSignatureCanvas(cvs, next);
                    }}
                    onPointerUp={() => {
                      if (!isDrawingSig) return;
                      setIsDrawingSig(false);
                      const cropped =
                        (sigCanvasRef.current
                          ? autoCropCanvasToPngDataUrl(sigCanvasRef.current)
                          : '') ||
                        renderSignatureStrokesToSvgDataUri(sigStrokes)?.dataUri ||
                        '';
                      setSignatureDataUrl(cropped);
                      refreshHtmlPreview({ sig: cropped });
                    }}
                    onPointerLeave={() => {
                      if (!isDrawingSig) return;
                      setIsDrawingSig(false);
                      const cropped =
                        (sigCanvasRef.current
                          ? autoCropCanvasToPngDataUrl(sigCanvasRef.current)
                          : '') ||
                        renderSignatureStrokesToSvgDataUri(sigStrokes)?.dataUri ||
                        '';
                      setSignatureDataUrl(cropped);
                      refreshHtmlPreview({ sig: cropped });
                    }}
                  />
                </div>
              </div>
              )}

              {!hasCompactTabs && effectiveTab !== 'import' && renderIoControlCard()}
              {hasCompactTabs && effectiveTab === 'preview' && renderIoControlCard()}

              {showExportActionsSection && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6, marginTop: 2 }}>
                <div style={{ display: 'flex', gap: 6 }}>
                  <select
                    data-testid="yudao-io-export-format"
                    value={exportFormat}
                    onChange={(e) => setExportFormat(e.target.value as DocExportFormat)}
                    style={{
                      width: 110,
                      fontSize: 11.5,
                      padding: '4px 6px',
                      border: '1px solid #e3e5ea',
                      borderRadius: 6,
                      color: '#1b1c1f',
                      background: '#ffffff',
                    }}
                  >
                    <option value="docx">.docx (Word)</option>
                    <option value="pdf">.pdf (PDF)</option>
                    <option value="html">.html (HTML)</option>
                    <option value="md">.md (Markdown)</option>
                    <option value="rtf">.rtf (RTF)</option>
                    <option value="odt">.odt (ODT)</option>
                    <option value="doc">.doc (兼容)</option>
                    <option value="txt">.txt (纯文本)</option>
                    <option value="json">.json (快照)</option>
                  </select>
                  <button
                    type="button"
                    data-testid="yudao-io-export-download"
                    className="yudao-doc-mini-btn is-primary yudao-doc-export-btn"
                    style={{ flex: 1 }}
                    onClick={() => void runExport(exportFormat)}
                  >
                    {`导出下载 (.${exportFormat})`}
                  </button>
                </div>

                <button
                  type="button"
                  className="yudao-doc-mini-btn yudao-doc-export-btn"
                  onClick={() => void runExport('pdf')}
                >
                  导出正式骑缝章 PDF
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn yudao-doc-export-btn"
                  onClick={handleBatchExportPdf}
                >
                  批量套打合并导出 PDF
                </button>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                  <button
                    type="button"
                    className="yudao-doc-mini-btn yudao-doc-export-btn"
                    onClick={() => void runExport('html')}
                  >
                    导出 (.html)
                  </button>
                  <button
                    type="button"
                    className="yudao-doc-mini-btn yudao-doc-export-btn"
                    onClick={() => void runExport('md')}
                  >
                    导出 Markdown (.md)
                  </button>
                  <button
                    type="button"
                    data-testid="yudao-io-print-btn"
                    className="yudao-doc-mini-btn yudao-doc-export-btn"
                    style={{ gridColumn: '1 / -1' }}
                    onClick={() => {
                      iframeRef.current?.contentWindow?.focus();
                      iframeRef.current?.contentWindow?.print();
                    }}
                  >
                    A4 矢量打印
                  </button>
                </div>
                {ioAdapter.onSave && (
                  <button
                    type="button"
                    className="yudao-doc-mini-btn yudao-doc-export-btn"
                    onClick={handleSaveToHost}
                  >
                    保存模板至宿主后端
                  </button>
                )}
              </div>
              )}

              {statusTip && (
                <div
                  data-testid="yudao-io-status-tip"
                  style={{
                    fontSize: 11.5,
                    color: '#2c53f1',
                    background: '#f3f5ff',
                    border: '1px solid #d2dafa',
                    padding: '6px 8px',
                    borderRadius: 6,
                  }}
                >
                  {statusTip}
                </div>
              )}
            </div>

            <div style={{ flex: 1, background: '#eeeff1', padding: 20, overflow: 'auto' }}>
              <iframe
                ref={iframeRef}
                title="Word Document Preview"
                srcDoc={previewHtml}
                style={{
                  width: '100%',
                  height: '100%',
                  border: '1px solid #e3e5ea',
                  background: '#ffffff',
                  borderRadius: 4,
                  boxShadow: '0 4px 16px rgba(27, 28, 31, 0.08)',
                }}
              />
            </div>
          </div>
        ) : effectiveTab === 'form' ? (
          <div style={{ flex: 1, minHeight: 0, padding: 18, display: 'flex', gap: 16 }}>
            <div style={{ width: 320, display: 'flex', flexDirection: 'column', gap: 10 }}>
              <div
                style={{
                  padding: '12px 14px',
                  borderRadius: 8,
                  background: validation.valid ? '#f3f5ff' : '#f9fafb',
                  border: `1px solid ${validation.valid ? '#d2dafa' : '#e3e5ea'}`,
                  color: validation.valid ? '#2c53f1' : '#1b1c1f',
                  fontWeight: 600,
                  fontSize: 12.5,
                }}
              >
                {validation.valid
                  ? '所有必填结构化控件均已合规填写完毕'
                  : `存在 ${validation.issues.length} 个结构化控件待填写或格式未通过`}
              </div>
              {validation.issues.map((it) => (
                <div
                  key={it.controlId}
                  style={{
                    padding: '8px 10px',
                    borderRadius: 6,
                    background: '#f9fafb',
                    border: '1px solid #e3e5ea',
                    borderLeft: '2px solid #d93025',
                    color: '#31363f',
                    fontSize: 12,
                  }}
                >
                  • {it.message} (<code>{it.tag}</code>)
                </div>
              ))}
            </div>
            <div style={{ flex: 1, display: 'flex', flexDirection: 'column', gap: 8 }}>
              <div style={{ fontSize: 12.5, fontWeight: 600, color: '#1b1c1f' }}>
                提取的结构化表单键值 JSON (<code>getFormValues()</code>)：
              </div>
              <textarea
                readOnly
                className="yudao-doc-code-area"
                value={JSON.stringify(validation.values, null, 2)}
              />
            </div>
          </div>
        ) : (
          <div style={{ flex: 1, minHeight: 0, padding: 16, display: 'flex', flexDirection: 'column', gap: 10 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: 12.5, fontWeight: 600, color: '#1b1c1f' }}>
                Univer 标准 <code>IDocumentData</code> JSON（含原生 <code>CustomRangeType.SDT</code>）
              </span>
              <div style={{ display: 'flex', gap: 8 }}>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    navigator.clipboard?.writeText(jsonEditorText);
                    setStatusTip('已复制 JSON 到剪贴板！');
                  }}
                >
                  复制 JSON
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn is-primary"
                  onClick={() => {
                    try {
                      const parsed = JSON.parse(jsonEditorText);
                      const ok = commandService.syncExecuteCommand(
                        ReplaceDocUnitSnapshotCommand.id,
                        {
                          unitId: unit.getUnitId(),
                          snapshot: parsed,
                        }
                      );
                      if (!ok) {
                        setStatusTip(
                          '应用 JSON 快照失败：快照结构不合法或当前文档处于只读模式'
                        );
                        return;
                      }
                      setStatusTip('已应用 JSON 快照（支持 Ctrl+Z 撤销）！');
                    } catch (err: any) {
                      setStatusTip(`JSON 格式有误: ${err?.message || String(err)}`);
                    }
                  }}
                >
                  应用编辑器中的 JSON
                </button>
              </div>
            </div>
            {statusTip && <div style={{ fontSize: 12, color: '#2c53f1' }}>{statusTip}</div>}
            <textarea
              className="yudao-doc-code-area"
              value={jsonEditorText}
              onChange={(e) => setJsonEditorText(e.target.value)}
            />
          </div>
        )}
      </div>
    </div>
  );
};
