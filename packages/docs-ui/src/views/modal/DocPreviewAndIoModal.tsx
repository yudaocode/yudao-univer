import {
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  autoCropCanvasToPngDataUrl,
  exportBatchDocPdfBytes,
  exportDocHtmlString,
  FillDocDatasetCommand,
  IDocIoService,
  IDocSdtService,
  type IDocSignatureStroke,
  inspectDocxExportCapabilities,
  renderSignatureStrokesToSvgDataUri,
  ReplaceDocUnitSnapshotCommand,
  validateDocForm,
} from '@yudaocode/univer-docs';
import React, { useEffect, useRef, useState } from 'react';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';

const MODAL_PEN_COLORS = [
  { hex: '#1B1C1F', label: '墨黑' },
  { hex: '#2C53F1', label: '签字蓝' },
  { hex: '#DC2626', label: '朱砂红' },
] as const;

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
  const [skipDatasetOnExport, setSkipDatasetOnExport] = useState(false);
  const [importWarnings, setImportWarnings] = useState<string[]>([]);
  const sigCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const iframeRef = useRef<HTMLIFrameElement | null>(null);

  useEffect(() => {
    if (!open || !unit) return;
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
    setIoTarget(ioService.getIoCapabilities().recommendedDefaultTarget);
    setImportWarnings([]);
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

  const handleDownload = async (format: 'docx' | 'html' | 'pdf' | 'rtf' | 'odt' | 'md') => {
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
        target: ioTarget,
      });
      const mime =
        format === 'docx'
          ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
          : format === 'pdf'
            ? 'application/pdf'
            : format === 'rtf'
              ? 'application/rtf'
              : format === 'odt'
                ? 'application/vnd.oasis.opendocument.text'
                : format === 'md'
                  ? 'text/markdown;charset=utf-8'
                  : 'text/html;charset=utf-8';
      const blob = new Blob([bytes.buffer as ArrayBuffer], { type: mime });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${snapshot.title || 'document'}.${format}`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      const channelLabel =
        ioTarget === 'server' ? `服务端 (${ioAdapter.name})` : '浏览器本地引擎';
      setStatusTip(`已通过 ${channelLabel} 导出 .${format} 文件`);
    } catch (err: any) {
      const hint =
        err?.suggestedFallback === 'server'
          ? '（未自动静默降级，可切换为「服务端处理」重试）'
          : '';
      setStatusTip(`导出失败: ${err?.message || String(err)}${hint}`);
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
      const blob = new Blob([pdfBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${snapshot.title || 'document'}_batch_${records.length}.pdf`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      setStatusTip(`已批量套打合并导出 ${records.length} 份记录为单份连续 PDF`);
    } catch (err: any) {
      setStatusTip(`批量合并导出 PDF 失败: ${err?.message || String(err)}`);
    }
  };

  const handleImportBySelectedTarget = () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.docx,.doc,.rtf,.odt,.xml,.md,.html,.txt,.json';
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return;
      setImportWarnings([]);
      try {
        const outcome = await ioService.importDocWithReport(file, {
          unitId: unit.getUnitId(),
          target: ioTarget,
        });
        if (outcome.documentData.body) {
          commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
            unitId: unit.getUnitId(),
            snapshot: outcome.documentData,
          });
        }
        setImportWarnings(outcome.warnings.map((w) => w.message));
        setJsonEditorText(JSON.stringify(unit.getSnapshot(), null, 2));
        setPreviewHtml(exportDocHtmlString(unit.getSnapshot(), undefined, { printFieldsOnly }));
        setStatusTip(
          `已通过 ${outcome.executedBy === 'server' ? '服务端处理' : '浏览器处理'} 导入「${file.name}」（未落库，点保存生效）`
        );
      } catch (err: any) {
        const hint =
          err?.suggestedFallback === 'server'
            ? '（未静默降级，建议改选「服务端处理」重试）'
            : '';
        setStatusTip(`导入失败: ${err?.message || String(err)}${hint}`);
      }
    };
    input.click();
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

  return (
    <div className="yudao-doc-modal-backdrop" onClick={() => featureService.closeModal()}>
      <div className="yudao-doc-modal-card" onClick={(e) => e.stopPropagation()}>
        <div className="yudao-doc-modal-header">
          <div className="yudao-doc-modal-tabs">
            <button
              type="button"
              className={`yudao-doc-modal-tab ${tab === 'preview' ? 'is-active' : ''}`}
              onClick={() => featureService.setModalTab('preview')}
            >
              套打预览与导出
            </button>
            {features.sdtControls && (
              <button
                type="button"
                className={`yudao-doc-modal-tab ${tab === 'form' ? 'is-active' : ''}`}
                onClick={() => featureService.setModalTab('form')}
              >
                结构化表单校验与取值
              </button>
            )}
            <button
              type="button"
              className={`yudao-doc-modal-tab ${tab === 'json' ? 'is-active' : ''}`}
              onClick={() => featureService.setModalTab('json')}
            >
              {`{ } Univer IDocumentData 契约`}
            </button>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <span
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
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => featureService.closeModal()}
            >
              关闭
            </button>
          </div>
        </div>

        {tab === 'preview' ? (
          <div style={{ flex: 1, minHeight: 0, display: 'flex' }}>
            <div
              style={{
                width: features.datasetBinding ? 340 : 230,
                borderRight: '1px solid #e3e5ea',
                padding: 14,
                display: 'flex',
                flexDirection: 'column',
                gap: 8,
                background: '#f9fafb',
              }}
            >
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
                  当前处于纯净 Word 编辑模式。可一键导出兼容 Microsoft Word / WPS 的标准 <code>.docx</code>{' '}
                  或独立 <code>.html</code> 文件。
                </div>
              )}

              <div style={{ display: 'flex', flexDirection: 'column', gap: 6, paddingTop: 4, borderTop: '1px solid #e3e5ea' }}>
                <input
                  type="text"
                  placeholder="公文红头版头（如：芋道集团文件）"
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
                  placeholder="跨页骑缝章主体（如：芋道科技合同章）"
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
                  <span style={{ fontWeight: 600, color: '#1b1c1f' }}>导入/导出处理方式（按次选择）</span>
                  <span style={{ fontSize: 10.5, color: '#7d8698' }}>快照 {snapSizeKb} KB</span>
                </div>
                <div className="yudao-doc-segmented">
                  <button
                    type="button"
                    className={`yudao-doc-segmented-btn ${ioTarget === 'browser' ? 'is-active' : ''}`}
                    onClick={() => setIoTarget('browser')}
                  >
                    浏览器处理
                  </button>
                  <button
                    type="button"
                    className={`yudao-doc-segmented-btn ${ioTarget === 'server' ? 'is-active' : ''}`}
                    onClick={() => setIoTarget('server')}
                  >
                    服务端{ioCaps.server.exportDoc || ioCaps.server.importDoc ? '' : ' (未接入)'}
                  </button>
                </div>
                {ioTarget === 'browser' ? (
                  exportCapReport.warnings.length > 0 ? (
                    <div
                      style={{
                        fontSize: 10.5,
                        color: '#4e5565',
                        background: '#f9fafb',
                        border: '1px solid #e3e5ea',
                        padding: '4px 6px',
                        borderRadius: 5,
                        lineHeight: 1.4,
                      }}
                    >
                      浏览器端提示：{exportCapReport.warnings.join('；')}
                    </div>
                  ) : (
                    <div style={{ fontSize: 10.5, color: '#4e5565', lineHeight: 1.4 }}>
                      浏览器本地处理：零上传，完整保留表格/SDT/脚注尾注/多栏/多页眉页脚/修订留痕与矢量骑缝章 PDF。
                    </div>
                  )
                ) : (
                  <div style={{ fontSize: 10.5, color: '#4e5565', lineHeight: 1.4 }}>
                    服务端处理：走后端 Apache POI / poi-tl 高保真读写（失败不静默转前端）。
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

              {importWarnings.length > 0 && (
                <div
                  style={{
                    fontSize: 10.5,
                    color: '#4e5565',
                    background: '#f9fafb',
                    border: '1px solid #e3e5ea',
                    padding: '5px 7px',
                    borderRadius: 6,
                    lineHeight: 1.4,
                  }}
                >
                  导入降级清单：{importWarnings.join('；')}
                </div>
              )}

              <div style={{ display: 'flex', flexDirection: 'column', gap: 6, marginTop: 2 }}>
                <button
                  type="button"
                  className="yudao-doc-mini-btn is-primary yudao-doc-export-btn"
                  onClick={() => handleDownload('docx')}
                >
                  导出 Word (.docx)
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn yudao-doc-export-btn"
                  onClick={() => handleDownload('pdf')}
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
                    onClick={handleImportBySelectedTarget}
                  >
                    按所选方式导入
                  </button>
                  <button
                    type="button"
                    className="yudao-doc-mini-btn yudao-doc-export-btn"
                    onClick={() => handleDownload('html')}
                  >
                    导出 (.html)
                  </button>
                  <button
                    type="button"
                    className="yudao-doc-mini-btn yudao-doc-export-btn"
                    onClick={() => handleDownload('md')}
                  >
                    导出 Markdown (.md)
                  </button>
                  <button
                    type="button"
                    className="yudao-doc-mini-btn yudao-doc-export-btn"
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

              {statusTip && (
                <div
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
        ) : tab === 'form' ? (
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
                      commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
                        unitId: unit.getUnitId(),
                        snapshot: parsed,
                      });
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
