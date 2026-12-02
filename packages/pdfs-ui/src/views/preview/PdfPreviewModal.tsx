import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  exportBatchPdfBytes,
  exportCalibrationGridPdfBytes,
  exportFormDataToXfdf,
  exportSignedPdfWithAuditSeal,
  fromPdfmeTemplate,
  importFormDataFromXfdf,
  inspectPdfExportCapabilities,
  type IPdfExportOptions,
  IPdfIoService,
  IPdfSelectionService,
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
  UiShieldSealIcon,
  UiSplitMergeIcon,
} from '../../icons/pdf-icons';
import { PrintPdfOperation } from '../../operations/pdf-ui.operation';
import { IPdfsUIFeatureService } from '../../services/pdfs-ui-feature.service';
import { inspectSourcePdfPages, renderSourcePdfPageToCanvas } from '../canvas/pdf-bg-renderer';

function uint8ToDataUri(bytes: Uint8Array): string {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return `data:application/pdf;base64,${btoa(binary)}`;
}

const PdfRenderedPagesViewer: React.FC<{ pdfBytes: Uint8Array | null }> = ({ pdfBytes }) => {
  const [dataUri, setDataUri] = useState<string>('');
  const [pageSizes, setPageSizes] = useState<Array<{ width: number; height: number }>>([]);
  const canvasRefs = useRef<Array<HTMLCanvasElement | null>>([]);

  useEffect(() => {
    if (!pdfBytes) {
      setDataUri('');
      setPageSizes([]);
      return;
    }
    const uri = uint8ToDataUri(pdfBytes);
    setDataUri(uri);
    inspectSourcePdfPages(uri)
      .then((sizes) => setPageSizes(sizes))
      .catch(() => setPageSizes([]));
  }, [pdfBytes]);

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
    return <div className="univer-pdf-empty-stage">正在编译高清 PDF 页面...</div>;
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

export const PdfPreviewModal: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const ioService = useDependency(IPdfIoService);
  const featureService = useDependency(IPdfsUIFeatureService);
  const features = useObservable(featureService.features$, featureService.getFeatures());
  const editorEnabled = useObservable(featureService.editorEnabled$, featureService.isEditorEnabled());
  const ioAdapter = useObservable(ioService.adapter$, ioService.getAdapter());

  const open = useObservable(selectionService.previewOpen$, false);
  const modalTab = useObservable(featureService.modalTab$, featureService.getModalTab());
  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    false,
    [instanceService]
  );

  const [sampleJsonText, setSampleJsonText] = useState('{}');
  const [pdfBytesState, setPdfBytesState] = useState<Uint8Array | null>(null);
  const [rendering, setRendering] = useState(false);
  const [jsonFormat, setJsonFormat] = useState<'univer' | 'pdfme'>('univer');
  const [jsonEditorValue, setJsonEditorValue] = useState('');
  const [statusTip, setStatusTip] = useState('');
  const [watermarkText, setWatermarkText] = useState('');
  const [excludeBasePdf, setExcludeBasePdf] = useState(false);
  const [ioTarget, setIoTarget] = useState<'browser' | 'server'>('browser');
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

  useEffect(() => {
    if (!open || !unit) return;
    const snap = unit.save();
    setSampleJsonText(JSON.stringify(snap.metadata?.sampleData ?? {}, null, 2));
    setWatermarkText(String(snap.metadata?.watermarkText ?? ''));
    setExcludeBasePdf(Boolean(snap.metadata?.excludeBasePdfOnExport));
    setPdfACompliant(Boolean(snap.pdfACompliant ?? snap.metadata?.pdfACompliant));
    setAccessibilityTagged(Boolean(snap.accessibilityTagged ?? snap.metadata?.accessibilityTagged));
    setIoTarget(ioService.getIoCapabilities().recommendedDefaultTarget);
    setJsonEditorValue(
      jsonFormat === 'univer'
        ? JSON.stringify(snap, null, 2)
        : JSON.stringify(toPdfmeTemplate(snap), null, 2)
    );
    setStatusTip('');
  }, [open, unit, jsonFormat, ioService, ioAdapter]);

  const generatePreview = async (
    customDataText?: string,
    overrideWm?: string,
    overrideStripBg?: boolean,
    overrideTarget?: 'browser' | 'server',
    overrideExportOpts?: Partial<IPdfExportOptions>,
    overrideSeal?: boolean
  ) => {
    if (!unit) return;
    setRendering(true);
    setStatusTip('');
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
    try {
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
        setPdfBytesState(sealed.pdfBytes);
        setStatusTip(`已生成 SHA-256 防篡改签章 PDF！摘要: ${sealed.digestHex.slice(0, 24)}...`);
      } else if (Array.isArray(parsedData) && effectiveTarget === 'browser') {
        const bytes = await exportBatchPdfBytes(snapWithPrintOpts, parsedData, exportOptions);
        setPdfBytesState(bytes);
        setStatusTip(`已通过浏览器本地引擎批量合并渲染 ${parsedData.length} 条业务单据为连续多页 PDF！`);
      } else {
        const bytes = await ioService.exportPdf({
          unitId: unit.getUnitId(),
          snapshot: snapWithPrintOpts,
          data: parsedData,
          options: exportOptions,
          target: effectiveTarget,
        });
        setPdfBytesState(bytes);
        const modeBadges = [
          exportOptions.interactiveForm ? 'AcroForm交互域' : null,
          exportOptions.cjkTextMode !== 'raster-hd' ? `CJK:${exportOptions.cjkTextMode}` : null,
          exportOptions.printerOffsetXMm || exportOptions.printerOffsetYMm
            ? `偏移(${exportOptions.printerOffsetXMm ?? 0},${exportOptions.printerOffsetYMm ?? 0}mm)`
            : null,
        ]
          .filter(Boolean)
          .join(' + ');
        setStatusTip(
          `已通过 ${effectiveTarget === 'server' ? `服务端 (${ioAdapter.name})` : '浏览器本地引擎'} 编译 PDF${modeBadges ? ` [${modeBadges}]` : ''}！`
        );
      }
    } catch (err: any) {
      const hint =
        err?.suggestedFallback === 'server'
          ? '（未静默降级，可切换为「服务端处理」重试）'
          : '';
      setStatusTip(`生成失败: ${err?.message || String(err)}${hint}`);
    } finally {
      setRendering(false);
    }
  };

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

  useEffect(() => {
    if (open && modalTab === 'preview' && unit) {
      const snap = unit.save();
      generatePreview(JSON.stringify(snap.metadata?.sampleData ?? {}, null, 2));
    }
  }, [open, modalTab, unit, ioAdapter]);

  if (!open || !unit) return null;

  const handleDownloadPdf = () => {
    if (!pdfBytesState) return;
    const blob = new Blob([pdfBytesState.buffer as ArrayBuffer], { type: 'application/pdf' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${unit.getName() || 'document'}.pdf`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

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
      const blob = new Blob([rangeBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${unit.getName() || 'document'}-p${splitStartPage}-${splitEndPage}.pdf`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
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
        const blob = new Blob([merged.buffer as ArrayBuffer], { type: 'application/pdf' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `${unit.getName() || 'document'}-merged.pdf`;
        a.click();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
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
      const blob = new Blob([calBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${unit.getName() || 'document'}-calibration-grid.pdf`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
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
      setStatusTip(ok ? `已通过 IO 钩子 (${ioAdapter.name || 'custom'}) 保存至宿主后端！` : '当前未配置 onSave 后端保存钩子');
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
      commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, { snapshot: nextSnapshot });
      setStatusTip('已成功应用模板 JSON（支持 Ctrl+Z 撤销）！');
    } catch (err: any) {
      setStatusTip(`JSON 解析错误: ${err?.message || String(err)}`);
    }
  };

  const isCustomBackendAdapter = Boolean(ioAdapter.exportPdf || ioAdapter.importPdf || ioAdapter.onSave);
  const ioCaps = ioService.getIoCapabilities();
  const pdfCapReport = inspectPdfExportCapabilities(unit.save());
  const snapSizeKb = (pdfCapReport.snapshotByteSize / 1024).toFixed(1);

  return (
    <div className="univer-pdf-modal-backdrop" onClick={() => selectionService.setPreviewOpen(false)}>
      <div className="univer-pdf-modal-card" onClick={(e) => e.stopPropagation()}>
        <div className="univer-pdf-modal-header">
          <div className="univer-pdf-modal-tabs">
            <button
              type="button"
              className={`univer-pdf-modal-tab ${modalTab === 'preview' ? 'is-active' : ''}`}
              style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}
              onClick={() => featureService.setModalTab('preview')}
            >
              <UiFilePdfIcon />
              <span>PDF 动态渲染预览 & 下载</span>
            </button>
            <button
              type="button"
              className={`univer-pdf-modal-tab ${modalTab === 'json' ? 'is-active' : ''}`}
              onClick={() => featureService.setModalTab('json')}
            >
              {`{ } JSON 契约 (IPdfUnitData / pdfme 互转)`}
            </button>
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <span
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
            <button
              type="button"
              className="univer-pdf-modal-close"
              onClick={() => selectionService.setPreviewOpen(false)}
            >
              ×
            </button>
          </div>
        </div>

        {modalTab === 'preview' ? (
          <div className="univer-pdf-modal-body-split">
            {features.datasetBinding ? (
              <div className="univer-pdf-modal-side">
                <div className="univer-pdf-modal-label">测试数据集 JSON（实时填充动态文本、表格、二维码）</div>
                <textarea
                  className="univer-pdf-code-editor"
                  value={sampleJsonText}
                  onChange={(e) => setSampleJsonText(e.target.value)}
                />
                <input
                  type="text"
                  placeholder="防伪斜向水印文字（如：芋道票据 · 复印无效）"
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
                      generatePreview(sampleJsonText, watermarkText, e.target.checked);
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
                        generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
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
                      generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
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
                      generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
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
                            generatePreview();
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
                          generatePreview();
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
                      generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, undefined, checked);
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
                          generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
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
                          generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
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
                        generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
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
                          generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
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
                    <span style={{ fontWeight: 600, color: '#1B1C1F' }}>编译导出方式（按次选择）</span>
                    <span style={{ color: '#7D8698' }}>快照 {snapSizeKb} KB</span>
                  </div>
                  <div className="univer-pdf-segmented">
                    <button
                      type="button"
                      className={`univer-pdf-segmented-item ${ioTarget === 'browser' ? 'is-active' : ''}`}
                      onClick={() => {
                        setIoTarget('browser');
                        generatePreview(sampleJsonText, watermarkText, excludeBasePdf, 'browser');
                      }}
                    >
                      <UiBrowserIcon />
                      <span>浏览器处理</span>
                    </button>
                    <button
                      type="button"
                      className={`univer-pdf-segmented-item ${ioTarget === 'server' ? 'is-active' : ''}`}
                      onClick={() => {
                        setIoTarget('server');
                        generatePreview(sampleJsonText, watermarkText, excludeBasePdf, 'server');
                      }}
                    >
                      <UiServerIcon />
                      <span>服务端{ioCaps.server.exportPdf ? '' : ' (未接入)'}</span>
                    </button>
                  </div>
                </div>
                {splitMergeQuickBox}
                <div className="univer-pdf-btn-row">
                  <button
                    type="button"
                    className="univer-pdf-mini-btn is-primary"
                    disabled={rendering}
                    onClick={() => generatePreview()}
                  >
                    {rendering ? '渲染中...' : '重新生成 PDF'}
                  </button>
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
                      generatePreview(txt);
                    }}
                  >
                    批量套打 (3单合并)
                  </button>
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
                    disabled={!pdfBytesState}
                    onClick={handleDownloadPdf}
                  >
                    <UiDownloadIcon />
                    <span>下载 PDF 文件</span>
                  </button>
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
              <div className="univer-pdf-modal-side" style={{ width: 220 }}>
                <div className="univer-pdf-modal-label">通用 PDF 导出预览</div>
                <div style={{ fontSize: 12, color: '#4E5565', lineHeight: 1.6 }}>
                  当前处于纯净 PDF 文档/批注模式（未开启数据集绑定）。右侧为通过当前 IO 管道编译的标准 PDF 页面。
                </div>
                <button
                  type="button"
                  className="univer-pdf-mini-btn is-primary"
                  style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                  disabled={!pdfBytesState}
                  onClick={handleDownloadPdf}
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
                      generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, undefined, checked);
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
                        generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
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
                        generatePreview(sampleJsonText, watermarkText, excludeBasePdf, ioTarget, {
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
              <PdfRenderedPagesViewer pdfBytes={pdfBytesState} />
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
