import {
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  exportDocHtmlString,
  FillDocDatasetCommand,
  IDocIoService,
  IDocSdtService,
  inspectDocxExportCapabilities,
  ReplaceDocUnitSnapshotCommand,
  validateDocForm,
} from '@yudao/univer-docs';
import React, { useEffect, useRef, useState } from 'react';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';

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
  const [signatureDataUrl, setSignatureDataUrl] = useState('');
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

  if (!open || !unit) return null;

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
    sig?: string;
  }) => {
    try {
      const parsed = features.datasetBinding ? JSON.parse(datasetText) : undefined;
      setPreviewHtml(
        exportDocHtmlString(unit.getSnapshot(), parsed, {
          watermarkText: overrides?.wm ?? watermarkText,
          redHeaderTitle: overrides?.red ?? redHeaderTitle,
          straddleSealText: overrides?.seal ?? straddleSealText,
          showLineNumbers: overrides?.lineNo ?? showLineNumbers,
          signatureImageDataUrl: overrides?.sig ?? signatureDataUrl,
        })
      );
      setStatusTip('已刷新动态套打预览！');
    } catch (err: any) {
      setStatusTip(`数据集 JSON 解析失败: ${err?.message || String(err)}`);
    }
  };

  const handleApplyDatasetToEditor = () => {
    try {
      const parsed = JSON.parse(datasetText);
      commandService.syncExecuteCommand(FillDocDatasetCommand.id, {
        unitId: unit.getUnitId(),
        data: parsed,
      });
      setStatusTip('已将数据集填充至当前编辑器文档（支持 Ctrl+Z 撤销）！');
      setPreviewHtml(exportDocHtmlString(unit.getSnapshot()));
    } catch (err: any) {
      setStatusTip(`填充失败: ${err?.message || String(err)}`);
    }
  };

  const handleDownload = async (format: 'docx' | 'html' | 'pdf') => {
    try {
      const parsedData =
        features.datasetBinding && !skipDatasetOnExport ? JSON.parse(datasetText) : undefined;
      const bytes = await ioService.exportDoc({
        unitId: unit.getUnitId(),
        snapshot: unit.getSnapshot(),
        format,
        data: parsedData,
        pdfOptions:
          format === 'pdf'
            ? {
                redHeaderText: redHeaderTitle || undefined,
                watermarkText: watermarkText || undefined,
                straddleSealText: straddleSealText || undefined,
                showLineNumbers,
              }
            : undefined,
        target: ioTarget,
      });
      const mime =
        format === 'docx'
          ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
          : format === 'pdf'
            ? 'application/pdf'
            : 'text/html;charset=utf-8';
      const blob = new Blob([bytes.buffer as ArrayBuffer], { type: mime });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${snapshot.title || 'document'}.${format}`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      const channelLabel =
        ioTarget === 'server' ? `🖥 服务端 (${ioAdapter.name})` : '🌐 浏览器本地引擎';
      setStatusTip(`已通过 ${channelLabel} 导出 .${format} 文件！`);
    } catch (err: any) {
      const hint =
        err?.suggestedFallback === 'server'
          ? '（未自动静默降级，可切换为「🖥 服务端处理」重试）'
          : '';
      setStatusTip(`导出失败: ${err?.message || String(err)}${hint}`);
    }
  };

  const handleImportBySelectedTarget = () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.docx,.json,.txt,.html';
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
        setPreviewHtml(exportDocHtmlString(unit.getSnapshot()));
        setStatusTip(
          `已通过 ${outcome.executedBy === 'server' ? '🖥 服务端处理' : '🌐 浏览器处理'} 导入「${file.name}」（未落库，点保存生效）！`
        );
      } catch (err: any) {
        const hint =
          err?.suggestedFallback === 'server'
            ? '（未静默降级，建议改选「🖥 服务端处理」重试）'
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
              📄 套打预览 & Word (.docx) 导出
            </button>
            {features.sdtControls && (
              <button
                type="button"
                className={`yudao-doc-modal-tab ${tab === 'form' ? 'is-active' : ''}`}
                onClick={() => featureService.setModalTab('form')}
              >
                📋 结构化表单校验与取值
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
                background: isCustomBackendAdapter ? '#ecfdf5' : '#f1f5f9',
                color: isCustomBackendAdapter ? '#047857' : '#475569',
                border: `1px solid ${isCustomBackendAdapter ? '#6ee7b7' : '#cbd5e1'}`,
                fontWeight: 600,
              }}
            >
              IO 管道: {ioAdapter.name || 'frontend-default'}
            </span>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => featureService.closeModal()}
            >
              ✕
            </button>
          </div>
        </div>

        {tab === 'preview' ? (
          <div style={{ flex: 1, minHeight: 0, display: 'flex' }}>
            <div
              style={{
                width: features.datasetBinding ? 340 : 230,
                borderRight: '1px solid #e2e8f0',
                padding: 14,
                display: 'flex',
                flexDirection: 'column',
                gap: 8,
                background: '#f8fafc',
              }}
            >
              {features.datasetBinding ? (
                <>
                  <div style={{ fontSize: 12, fontWeight: 700, color: '#0f172a' }}>
                    业务数据集 JSON（支持绑定控件与 ${'{'}path{'}'} 替换）
                  </div>
                  <textarea
                    className="yudao-doc-code-area"
                    value={datasetText}
                    onChange={(e) => setDatasetText(e.target.value)}
                  />
                  <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                    <button type="button" className="yudao-doc-mini-btn" onClick={() => refreshHtmlPreview()}>
                      ↻ 刷新右侧预览
                    </button>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn"
                      onClick={handleApplyDatasetToEditor}
                    >
                      ⚡ 填充至主文档
                    </button>
                  </div>
                </>
              ) : (
                <div style={{ fontSize: 12, color: '#64748b', lineHeight: 1.6 }}>
                  当前处于纯净 Word 编辑模式。可一键导出兼容 Microsoft Word / WPS 的标准 <code>.docx</code>{' '}
                  或独立 <code>.html</code> 文件。
                </div>
              )}

              <div style={{ display: 'flex', flexDirection: 'column', gap: 6, paddingTop: 4, borderTop: '1px solid #e2e8f0' }}>
                <input
                  type="text"
                  placeholder="公文红头版头（如：芋道集团文件）"
                  value={redHeaderTitle}
                  onChange={(e) => {
                    setRedHeaderTitle(e.target.value);
                    refreshHtmlPreview({ red: e.target.value });
                  }}
                  style={{ border: '1px solid #cbd5e1', borderRadius: 6, padding: '5px 8px', fontSize: 11.5 }}
                />
                <input
                  type="text"
                  placeholder="防伪斜向平铺水印（如：内部机密）"
                  value={watermarkText}
                  onChange={(e) => {
                    setWatermarkText(e.target.value);
                    refreshHtmlPreview({ wm: e.target.value });
                  }}
                  style={{ border: '1px solid #cbd5e1', borderRadius: 6, padding: '5px 8px', fontSize: 11.5 }}
                />
                <input
                  type="text"
                  placeholder="跨页骑缝章主体（如：芋道科技合同章）"
                  value={straddleSealText}
                  onChange={(e) => {
                    setStraddleSealText(e.target.value);
                    refreshHtmlPreview({ seal: e.target.value });
                  }}
                  style={{ border: '1px solid #cbd5e1', borderRadius: 6, padding: '5px 8px', fontSize: 11.5 }}
                />
                <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5, cursor: 'pointer' }}>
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

                <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11 }}>
                    <span style={{ fontWeight: 600, color: '#334155' }}>✍ 落款手写签名板</span>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn"
                      style={{ padding: '1px 6px', fontSize: 10.5 }}
                      onClick={() => {
                        const cvs = sigCanvasRef.current;
                        if (cvs) {
                          const ctx = cvs.getContext('2d');
                          ctx?.clearRect(0, 0, cvs.width, cvs.height);
                        }
                        setSignatureDataUrl('');
                        refreshHtmlPreview({ sig: '' });
                      }}
                    >
                      清空签名
                    </button>
                  </div>
                  <canvas
                    ref={sigCanvasRef}
                    width={260}
                    height={64}
                    style={{
                      border: '1px dashed #94a3b8',
                      borderRadius: 6,
                      background: '#ffffff',
                      cursor: 'crosshair',
                      touchAction: 'none',
                    }}
                    onPointerDown={(e) => {
                      const cvs = sigCanvasRef.current;
                      const ctx = cvs?.getContext('2d');
                      if (!cvs || !ctx) return;
                      const rect = cvs.getBoundingClientRect();
                      ctx.strokeStyle = '#0f172a';
                      ctx.lineWidth = 2.2;
                      ctx.lineCap = 'round';
                      ctx.beginPath();
                      ctx.moveTo(e.clientX - rect.left, e.clientY - rect.top);
                      setIsDrawingSig(true);
                    }}
                    onPointerMove={(e) => {
                      if (!isDrawingSig) return;
                      const cvs = sigCanvasRef.current;
                      const ctx = cvs?.getContext('2d');
                      if (!cvs || !ctx) return;
                      const rect = cvs.getBoundingClientRect();
                      ctx.lineTo(e.clientX - rect.left, e.clientY - rect.top);
                      ctx.stroke();
                    }}
                    onPointerUp={() => {
                      if (!isDrawingSig) return;
                      setIsDrawingSig(false);
                      const url = sigCanvasRef.current?.toDataURL('image/png') || '';
                      setSignatureDataUrl(url);
                      refreshHtmlPreview({ sig: url });
                    }}
                  />
                </div>
              </div>

              <div
                style={{
                  padding: '8px 10px',
                  background: '#ffffff',
                  border: '1px solid #cbd5e1',
                  borderRadius: 8,
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 6,
                }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5 }}>
                  <span style={{ fontWeight: 700, color: '#0f172a' }}>导入/导出处理方式（按次选择）</span>
                  <span style={{ fontSize: 10.5, color: '#64748b' }}>快照 {snapSizeKb} KB</span>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 5 }}>
                  <button
                    type="button"
                    className={`yudao-doc-mini-btn ${ioTarget === 'browser' ? 'is-primary' : ''}`}
                    onClick={() => setIoTarget('browser')}
                  >
                    🌐 浏览器处理
                  </button>
                  <button
                    type="button"
                    className={`yudao-doc-mini-btn ${ioTarget === 'server' ? 'is-primary' : ''}`}
                    onClick={() => setIoTarget('server')}
                  >
                    🖥 服务端{ioCaps.server.exportDoc || ioCaps.server.importDoc ? '' : ' (未接入)'}
                  </button>
                </div>
                {ioTarget === 'browser' ? (
                  exportCapReport.warnings.length > 0 ? (
                    <div
                      style={{
                        fontSize: 10.5,
                        color: '#92400e',
                        background: '#fffbeb',
                        border: '1px solid #fde68a',
                        padding: '4px 6px',
                        borderRadius: 5,
                        lineHeight: 1.4,
                      }}
                    >
                      ⚠ 浏览器端提示：{exportCapReport.warnings.join('；')}
                    </div>
                  ) : (
                    <div style={{ fontSize: 10.5, color: '#047857' }}>
                      ✓ 浏览器本地处理：零上传，完整保留表格/SDT/脚注尾注/多栏/多页眉页脚/修订留痕与矢量骑缝章 PDF。
                    </div>
                  )
                ) : (
                  <div style={{ fontSize: 10.5, color: '#475569', lineHeight: 1.4 }}>
                    🖥 服务端处理：走后端 Apache POI / poi-tl 高保真读写（失败不静默转前端）。
                  </div>
                )}
                {features.datasetBinding && ioTarget === 'browser' && (
                  <label style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 11, color: '#334155', cursor: 'pointer' }}>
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
                    color: '#9a3412',
                    background: '#fff7ed',
                    border: '1px solid #fed7aa',
                    padding: '5px 7px',
                    borderRadius: 6,
                    lineHeight: 1.4,
                  }}
                >
                  📋 导入降级清单：{importWarnings.join('；')}
                </div>
              )}

              <div style={{ display: 'flex', flexDirection: 'column', gap: 6, marginTop: 2 }}>
                <button
                  type="button"
                  className="yudao-doc-mini-btn is-primary"
                  onClick={() => handleDownload('docx')}
                >
                  ⬇ 按所选方式导出 Word (.docx)
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  style={{
                    background: '#fef2f2',
                    color: '#b91c1c',
                    borderColor: '#fca5a5',
                    fontWeight: 700,
                  }}
                  onClick={() => handleDownload('pdf')}
                >
                  📕 导出正式骑缝章 PDF
                </button>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                  <button type="button" className="yudao-doc-mini-btn" onClick={handleImportBySelectedTarget}>
                    📂 按所选方式导入
                  </button>
                  <button
                    type="button"
                    className="yudao-doc-mini-btn"
                    onClick={() => handleDownload('html')}
                  >
                    ⬇ 导出 (.html)
                  </button>
                </div>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    iframeRef.current?.contentWindow?.focus();
                    iframeRef.current?.contentWindow?.print();
                  }}
                >
                  🖨 唤起 A4 矢量打印
                </button>
                {ioAdapter.onSave && (
                  <button type="button" className="yudao-doc-mini-btn" onClick={handleSaveToHost}>
                    💾 保存模板至宿主后端
                  </button>
                )}
              </div>

              {statusTip && (
                <div
                  style={{
                    fontSize: 11.5,
                    color: '#0369a1',
                    background: '#e0f2fe',
                    padding: '6px 8px',
                    borderRadius: 6,
                  }}
                >
                  {statusTip}
                </div>
              )}
            </div>

            <div style={{ flex: 1, background: '#cbd5e1', padding: 20, overflow: 'auto' }}>
              <iframe
                ref={iframeRef}
                title="Word Document Preview"
                srcDoc={previewHtml}
                style={{
                  width: '100%',
                  height: '100%',
                  border: 'none',
                  background: '#ffffff',
                  borderRadius: 4,
                  boxShadow: '0 8px 28px rgba(15, 23, 42, 0.22)',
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
                  background: validation.valid ? '#ecfdf5' : '#fef2f2',
                  border: `1px solid ${validation.valid ? '#6ee7b7' : '#fecaca'}`,
                  color: validation.valid ? '#065f46' : '#991b1b',
                  fontWeight: 700,
                  fontSize: 13,
                }}
              >
                {validation.valid
                  ? '✓ 所有必填结构化控件均已填写完毕！'
                  : `⚠ 存在 ${validation.issues.length} 个必填控件尚未填写`}
              </div>
              {validation.issues.map((it) => (
                <div
                  key={it.controlId}
                  style={{
                    padding: '8px 10px',
                    borderRadius: 6,
                    background: '#fff1f2',
                    color: '#be123c',
                    fontSize: 12,
                  }}
                >
                  • {it.message} (<code>{it.tag}</code>)
                </div>
              ))}
            </div>
            <div style={{ flex: 1, display: 'flex', flexDirection: 'column', gap: 8 }}>
              <div style={{ fontSize: 12.5, fontWeight: 700 }}>
                提取的结构化表单键值 JSON (类似 Canvas-Editor <code>getControlValue()</code>)：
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
              <span style={{ fontSize: 12.5, fontWeight: 700 }}>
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
            {statusTip && <div style={{ fontSize: 12, color: '#0369a1' }}>{statusTip}</div>}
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
