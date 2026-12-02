import { generateRandomId, ICommandService, IUniverInstanceService, LocaleService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddPdfElementCommand,
  AddPdfLayerCommand,
  AddPdfPageCommand,
  type IPdfAttachment,
  type IPdfDatasetField,
  IPdfIoService,
  type IPdfLayer,
  IPdfSelectionService,
  PdfElementType,
  type PdfPageRotation,
  type PdfUnitModel,
  RemovePdfLayerCommand,
  RemovePdfPageCommand,
  ReorderPdfPagesCommand,
  ReplacePdfSnapshotCommand,
  RotatePdfPageCommand,
  SetPdfAttachmentsCommand,
  UpdatePdfLayerCommand,
} from '@yudaocode/univer-pdfs';
import React, { useEffect, useRef, useState } from 'react';
import { of } from 'rxjs';
import {
  UiAiLayoutIcon,
  UiArrowLineIcon,
  UiCircleMarkIcon,
  UiDatabaseIcon,
  UiDateTimeIcon,
  UiEllipseIcon,
  UiHighlightAnnotIcon,
  UiLayersIcon,
  UiPaperclipIcon,
  UiPolygonIcon,
  UiRedactionIcon,
  UiRotateIcon,
  UiSignatureIcon,
  UiStickyNoteIcon,
} from '../../icons/pdf-icons';
import { SelectActivePdfPageOperation } from '../../operations/pdf-ui.operation';
import { IPdfsUIFeatureService, isPdfElementTypeAllowed } from '../../services/pdfs-ui-feature.service';
import { renderSourcePdfPageToCanvas } from '../canvas/pdf-bg-renderer';

const LazyBasePdfThumbnailCanvas: React.FC<{
  dataUri: string;
  sourcePageNumber: number;
  width: number;
  height: number;
}> = ({ dataUri, sourcePageNumber, width, height }) => {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [visible, setVisible] = useState(typeof IntersectionObserver === 'undefined');

  useEffect(() => {
    const el = canvasRef.current;
    if (!el || visible || typeof IntersectionObserver === 'undefined') return;
    const observer = new IntersectionObserver(
      (entries) => {
        if (entries.some((entry) => entry.isIntersecting)) {
          setVisible(true);
          observer.disconnect();
        }
      },
      { rootMargin: '120px' }
    );
    observer.observe(el);
    return () => observer.disconnect();
  }, [visible]);

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas || !visible || !dataUri) return;
    renderSourcePdfPageToCanvas(canvas, dataUri, sourcePageNumber, width, height).catch(() => {});
  }, [visible, dataUri, sourcePageNumber, width, height]);

  return (
    <canvas
      ref={canvasRef}
      style={{
        position: 'absolute',
        inset: 0,
        width: '100%',
        height: '100%',
        pointerEvents: 'none',
        display: 'block',
      }}
    />
  );
};

export const PdfLeftSidebar: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const ioService = useDependency(IPdfIoService);
  const localeService = useDependency(LocaleService);
  const featureService = useDependency(IPdfsUIFeatureService);

  const [tab, setTab] = useState<'pages' | 'datasets'>('pages');
  const [aiQuickPrompt, setAiQuickPrompt] = useState('240×140mm 顺丰面单/三联出库套打，含 DataMatrix 追溯码与红章');
  const features = useObservable(featureService.features$, featureService.getFeatures());
  const editorEnabled = useObservable(featureService.editorEnabled$, featureService.isEditorEnabled());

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

  const selState = useObservable(selectionService.state$, selectionService.getState());
  const viewportRatio = useObservable(selectionService.viewportRatio$, {
    top: 0,
    left: 0,
    width: 1,
    height: 0.72,
  });

  const currentSnapshot = snapshot ?? unit?.getSnapshot() ?? null;
  if (!currentSnapshot || !unit) return null;

  const pageOrder = currentSnapshot.document.pageOrder;
  const activePageId = selState.activePageId ?? pageOrder[0];
  const datasets = currentSnapshot.metadata?.datasets ?? [];
  const layers: IPdfLayer[] = currentSnapshot.layers ?? [];
  const attachments: IPdfAttachment[] =
    currentSnapshot.attachments ?? currentSnapshot.metadata?.attachments ?? [];
  const hiddenLayerSet = new Set(layers.filter((l) => l.visible === false).map((l) => l.id));

  const handleInsertField = (field: IPdfDatasetField) => {
    if (field.type === 'table') {
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        elementType: PdfElementType.TABLE,
        element: {
          name: field.label,
          bindingField: field.key,
          columns: field.columns?.map((c, idx) => ({
            id: `col-${idx + 1}`,
            header: c.header,
            field: c.field,
            widthRatio: c.widthRatio ?? 1,
            align: c.align ?? 'left',
          })),
        } as any,
      });
    } else if (field.type === 'qrcode') {
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        elementType: PdfElementType.QRCODE,
        element: {
          name: field.label,
          bindingField: field.key,
          content: `\${${field.key}}`,
        } as any,
      });
    } else if (field.type === 'barcode') {
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        elementType: PdfElementType.BARCODE,
        element: {
          name: field.label,
          bindingField: field.key,
          content: String(field.sampleValue || 'SN12345678'),
        } as any,
      });
    } else {
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        elementType: PdfElementType.TEXT,
        element: {
          name: field.label,
          bindingField: field.key,
          content: `${field.label}：\${${field.key}}`,
          transform: { left: 48, top: 64, width: 210, height: 26 },
        } as any,
      });
    }
  };

  const movePage = (idx: number, delta: number) => {
    const targetIdx = idx + delta;
    if (targetIdx < 0 || targetIdx >= pageOrder.length) return;
    const nextOrder = [...pageOrder];
    const [moved] = nextOrder.splice(idx, 1);
    nextOrder.splice(targetIdx, 0, moved);
    commandService.syncExecuteCommand(ReorderPdfPagesCommand.id, { pageOrder: nextOrder });
  };

  const effectiveTab = features.datasetBinding && editorEnabled ? tab : 'pages';

  return (
    <div className="univer-pdf-left-sidebar">
      {features.datasetBinding && editorEnabled ? (
        <div className="univer-pdf-left-tabs">
          <button
            type="button"
            className={`univer-pdf-left-tab ${effectiveTab === 'pages' ? 'is-active' : ''}`}
            onClick={() => setTab('pages')}
          >
            {localeService.t('pdfs.sidebar.pagesTab')} ({pageOrder.length})
          </button>
          <button
            type="button"
            className={`univer-pdf-left-tab ${effectiveTab === 'datasets' ? 'is-active' : ''}`}
            onClick={() => setTab('datasets')}
          >
            {localeService.t('pdfs.sidebar.datasetsTab')}
          </button>
        </div>
      ) : (
        <div className="univer-pdf-left-pure-header">
          <span>PDF {localeService.t('pdfs.sidebar.pagesTab')} ({pageOrder.length})</span>
        </div>
      )}

      {effectiveTab === 'pages' && (
        <div className="univer-pdf-thumb-list">
          {editorEnabled && (
            <div className="univer-pdf-thumb-toolbar" style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
              <button
                type="button"
                className="univer-pdf-mini-btn is-soft-primary"
                style={{ width: '100%' }}
                onClick={() => commandService.syncExecuteCommand(AddPdfPageCommand.id)}
              >
                + {localeService.t('pdfs.sidebar.addPage')}
              </button>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                {isPdfElementTypeAllowed(PdfElementType.ELLIPSE, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.ELLIPSE,
                      })
                    }
                  >
                    <UiEllipseIcon />
                    <span>椭圆</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.POLYGON, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.POLYGON,
                      })
                    }
                  >
                    <UiPolygonIcon />
                    <span>多边形</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.LINE, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.LINE,
                      })
                    }
                  >
                    <UiArrowLineIcon />
                    <span>箭头线</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.SVG, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.SVG,
                      })
                    }
                  >
                    + SVG 矢量
                  </button>
                )}
                {features.form && isPdfElementTypeAllowed(PdfElementType.CHECKBOX, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.CHECKBOX,
                      })
                    }
                  >
                    + 复选框
                  </button>
                )}
                {features.form && isPdfElementTypeAllowed(PdfElementType.RADIO_GROUP, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.RADIO_GROUP,
                      })
                    }
                  >
                    + 单选组
                  </button>
                )}
                {features.form && isPdfElementTypeAllowed(PdfElementType.SELECT, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.SELECT,
                      })
                    }
                  >
                    + 下拉框
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.CIRCLE_MARK, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.CIRCLE_MARK,
                      })
                    }
                  >
                    <UiCircleMarkIcon />
                    <span>圈选标记</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.DATE_TIME, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.DATE_TIME,
                      })
                    }
                  >
                    <UiDateTimeIcon />
                    <span>日期时间</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.SIGNATURE, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.SIGNATURE,
                      })
                    }
                  >
                    <UiSignatureIcon />
                    <span>手写签名</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.ANNOTATION, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4, gridColumn: 'span 2' }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.ANNOTATION,
                        element: {
                          name: '高亮/下划线批注',
                          annotationType: 'highlight',
                          color: '#facc15',
                          opacity: 0.38,
                          status: 'open',
                        } as any,
                      })
                    }
                  >
                    <UiHighlightAnnotIcon />
                    <span>+ 高亮/下划线批注</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.ANNOTATION, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.ANNOTATION,
                        element: {
                          name: '审阅便签',
                          annotationType: 'stickyNote',
                          color: '#2C53F1',
                          comment: '请复核此处条款内容',
                          status: 'open',
                        } as any,
                      })
                    }
                  >
                    <UiStickyNoteIcon />
                    <span>+ 审阅便签</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.REDACTION, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.REDACTION,
                        element: {
                          name: '脱敏涂黑',
                          fillColor: '#000000',
                          overlayLabel: '[CONFIDENTIAL]',
                        } as any,
                      })
                    }
                  >
                    <UiRedactionIcon />
                    <span>+ 脱敏涂黑</span>
                  </button>
                )}
              </div>
              {features.ai && (
                <div
                  style={{
                    marginTop: 4,
                    padding: '6px 7px',
                    background: '#F9FAFB',
                    border: '1px solid #E3E5EA',
                    borderRadius: 5,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 4,
                  }}
                >
                  <div
                    style={{
                      fontSize: 10.5,
                      fontWeight: 600,
                      color: '#1B1C1F',
                      display: 'flex',
                      alignItems: 'center',
                      gap: 4,
                    }}
                  >
                    <UiAiLayoutIcon style={{ color: '#4E5565' }} />
                    <span>AI 智能票据套打生成</span>
                  </div>
                  <input
                    type="text"
                    value={aiQuickPrompt}
                    onChange={(e) => setAiQuickPrompt(e.target.value)}
                    placeholder="输入票据尺寸与要素..."
                    style={{
                      width: '100%',
                      boxSizing: 'border-box',
                      fontSize: 10.5,
                      padding: '3px 5px',
                      border: '1px solid #D5D8DF',
                      borderRadius: 4,
                      color: '#1B1C1F',
                      background: '#FFFFFF',
                    }}
                  />
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ width: '100%' }}
                    onClick={async () => {
                      const generated = await ioService.generateTemplateByAi(aiQuickPrompt);
                      commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                        unitId: unit.getUnitId(),
                        snapshot: { ...generated, id: unit.getUnitId() },
                      });
                    }}
                  >
                    AI 生成套打版面
                  </button>
                </div>
              )}

              {/* Named PDF Layers (`/OCProperties`) Sub-section */}
              {features.layers && (
                <div
                  style={{
                    padding: '6px 7px',
                    background: '#F9FAFB',
                    border: '1px solid #E3E5EA',
                    borderRadius: 5,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 4,
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span style={{ fontSize: 10.5, fontWeight: 600, color: '#1B1C1F', display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                      <UiLayersIcon style={{ color: '#4E5565' }} />
                      <span>图层 (/OCG · {layers.length})</span>
                    </span>
                    <button
                      type="button"
                      className="univer-pdf-mini-btn"
                      style={{ padding: '1px 6px', fontSize: 10 }}
                      onClick={() =>
                        commandService.syncExecuteCommand(AddPdfLayerCommand.id, {
                          unitId: unit.getUnitId(),
                          layer: { name: `图层 ${layers.length + 1}`, visible: true, locked: false, printable: true },
                        })
                      }
                    >
                      + 图层
                    </button>
                  </div>
                  {layers.map((layer) => (
                    <div
                      key={layer.id}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: 3,
                        padding: '2px 4px',
                        background: '#FFFFFF',
                        border: '1px solid #E3E5EA',
                        borderRadius: 4,
                        fontSize: 10,
                      }}
                    >
                      <span
                        style={{
                          flex: 1,
                          overflow: 'hidden',
                          textOverflow: 'ellipsis',
                          whiteSpace: 'nowrap',
                          color: layer.visible === false ? '#7D8698' : '#1B1C1F',
                        }}
                        title={layer.name}
                      >
                        {layer.name}
                      </span>
                      <button
                        type="button"
                        className={`univer-pdf-mini-btn ${layer.visible !== false ? 'is-soft-primary' : ''}`}
                        style={{ padding: '1px 4px', fontSize: 9.5 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
                            unitId: unit.getUnitId(),
                            layerId: layer.id,
                            patch: { visible: layer.visible === false },
                          })
                        }
                      >
                        {layer.visible === false ? '隐' : '显'}
                      </button>
                      <button
                        type="button"
                        className={`univer-pdf-mini-btn ${layer.locked ? 'is-soft-primary' : ''}`}
                        style={{ padding: '1px 4px', fontSize: 9.5 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
                            unitId: unit.getUnitId(),
                            layerId: layer.id,
                            patch: { locked: !layer.locked },
                          })
                        }
                      >
                        {layer.locked ? '已锁' : '锁'}
                      </button>
                      <button
                        type="button"
                        className="univer-pdf-mini-btn is-danger"
                        style={{ padding: '1px 4px', fontSize: 9.5 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(RemovePdfLayerCommand.id, {
                            unitId: unit.getUnitId(),
                            layerId: layer.id,
                          })
                        }
                      >
                        ×
                      </button>
                    </div>
                  ))}
                </div>
              )}

              {/* Embedded File Attachments (`/EmbeddedFiles`) Sub-section */}
              {features.attachments && (
                <div
                  style={{
                    padding: '6px 7px',
                    background: '#F9FAFB',
                    border: '1px solid #E3E5EA',
                    borderRadius: 5,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 4,
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span style={{ fontSize: 10.5, fontWeight: 600, color: '#1B1C1F', display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                      <UiPaperclipIcon style={{ color: '#4E5565' }} />
                      <span>内嵌附件 ({attachments.length})</span>
                    </span>
                    <button
                      type="button"
                      className="univer-pdf-mini-btn"
                      style={{ padding: '1px 6px', fontSize: 10 }}
                      onClick={() => {
                        const input = document.createElement('input');
                        input.type = 'file';
                        input.onchange = () => {
                          const file = input.files?.[0];
                          if (!file) return;
                          const reader = new FileReader();
                          reader.onload = () => {
                            const dataUri = String(reader.result || '');
                            const comma = dataUri.indexOf(',');
                            const b64 = comma >= 0 ? dataUri.slice(comma + 1) : dataUri;
                            const nextAtts: IPdfAttachment[] = [
                              ...attachments,
                              {
                                id: `att-${generateRandomId(6)}`,
                                fileName: file.name,
                                mimeType: file.type || 'application/octet-stream',
                                dataBase64: b64,
                              },
                            ];
                            commandService.syncExecuteCommand(SetPdfAttachmentsCommand.id, {
                              unitId: unit.getUnitId(),
                              attachments: nextAtts,
                            });
                          };
                          reader.readAsDataURL(file);
                        };
                        input.click();
                      }}
                    >
                      + 附件
                    </button>
                  </div>
                  {attachments.map((att) => (
                    <div
                      key={att.id}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: 4,
                        padding: '2px 5px',
                        background: '#FFFFFF',
                        border: '1px solid #E3E5EA',
                        borderRadius: 4,
                        fontSize: 10,
                      }}
                    >
                      <span
                        style={{ flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', color: '#31363F' }}
                        title={att.fileName}
                      >
                        {att.fileName}
                      </span>
                      <button
                        type="button"
                        className="univer-pdf-mini-btn is-danger"
                        style={{ padding: '1px 4px', fontSize: 9.5 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(SetPdfAttachmentsCommand.id, {
                            unitId: unit.getUnitId(),
                            attachments: attachments.filter((a) => a.id !== att.id),
                          })
                        }
                      >
                        ×
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {pageOrder.map((pid, idx) => {
            const p = currentSnapshot.document.pages[pid];
            if (!p) return null;
            const pSize = p.pageSize ?? currentSnapshot.document.pageSize;
            const thumbWidth = 132;
            const scale = thumbWidth / pSize.width;
            const thumbHeight = Math.round(pSize.height * scale);
            const pageEls = unit.getPageElementsOrdered(pid);
            const isActive = pid === activePageId;

            return (
              <div
                key={pid}
                className={`univer-pdf-thumb-card ${isActive ? 'is-active' : ''}`}
                onClick={() => commandService.executeCommand(SelectActivePdfPageOperation.id, { pageId: pid })}
              >
                <div className="univer-pdf-thumb-header">
                  <span className="univer-pdf-thumb-index">
                    {idx + 1}. {p.title || `Page ${idx + 1}`}
                    {p.rotation ? ` (${p.rotation}°)` : ''}
                  </span>
                  {editorEnabled && (
                    <div className="univer-pdf-thumb-actions" onClick={(e) => e.stopPropagation()}>
                      {features.pageRotate && (
                        <button
                          type="button"
                          title="顺时针旋转 90°"
                          onClick={() => {
                            const nextRot = ((((p.rotation ?? 0) + 90) % 360) as PdfPageRotation);
                            commandService.syncExecuteCommand(RotatePdfPageCommand.id, {
                              pageId: pid,
                              rotation: nextRot,
                            });
                          }}
                        >
                          <UiRotateIcon />
                        </button>
                      )}
                      {idx > 0 && (
                        <button type="button" title="上移页面" onClick={() => movePage(idx, -1)}>
                          <svg viewBox="0 0 12 12" width="11" height="11" fill="none" stroke="currentColor" strokeWidth="1.6">
                            <path d="M6 9.5V2.5M3 5.5L6 2.5L9 5.5" strokeLinecap="round" strokeLinejoin="round" />
                          </svg>
                        </button>
                      )}
                      {idx < pageOrder.length - 1 && (
                        <button type="button" title="下移页面" onClick={() => movePage(idx, 1)}>
                          <svg viewBox="0 0 12 12" width="11" height="11" fill="none" stroke="currentColor" strokeWidth="1.6">
                            <path d="M6 2.5V9.5M3 6.5L6 9.5L9 6.5" strokeLinecap="round" strokeLinejoin="round" />
                          </svg>
                        </button>
                      )}
                      {pageOrder.length > 1 && (
                        <button
                          type="button"
                          title="删除页"
                          onClick={() => commandService.syncExecuteCommand(RemovePdfPageCommand.id, { pageId: pid })}
                        >
                          ×
                        </button>
                      )}
                    </div>
                  )}
                </div>

                <div
                  className="univer-pdf-thumb-preview"
                  style={{
                    width: thumbWidth,
                    height: thumbHeight,
                    backgroundColor: p.backgroundColor || '#FFFFFF',
                    transform: p.rotation ? `rotate(${p.rotation}deg)` : undefined,
                  }}
                >
                  {currentSnapshot.sourceDocumentRef?.dataUri && (
                    <LazyBasePdfThumbnailCanvas
                      dataUri={currentSnapshot.sourceDocumentRef.dataUri}
                      sourcePageNumber={p.sourcePageNumber ?? idx + 1}
                      width={thumbWidth}
                      height={thumbHeight}
                    />
                  )}
                  {pageEls.map((el) => {
                    if (el.hidden || (el.layerId && hiddenLayerSet.has(el.layerId))) return null;
                    return (
                      <div
                        key={el.id}
                        style={{
                          position: 'absolute',
                          left: el.transform.left * scale,
                          top: el.transform.top * scale,
                          width: Math.max(2, el.transform.width * scale),
                          height: Math.max(2, el.transform.height * scale),
                          backgroundColor:
                            el.type === PdfElementType.REDACTION
                              ? '#1B1C1F'
                              : el.type === PdfElementType.ANNOTATION
                                ? 'rgba(44, 83, 241, 0.18)'
                                : el.type === PdfElementType.TABLE
                                  ? 'rgba(44, 83, 241, 0.1)'
                                  : el.type === PdfElementType.QRCODE || el.type === PdfElementType.BARCODE
                                    ? 'rgba(49, 54, 63, 0.16)'
                                    : 'rgba(125, 134, 152, 0.14)',
                          border:
                            el.type === PdfElementType.REDACTION
                              ? '1px solid #1B1C1F'
                              : '1px solid rgba(125, 134, 152, 0.28)',
                          borderRadius: 1,
                        }}
                      />
                    );
                  })}

                  {/* Live Blue Viewport Indicator Box */}
                  {isActive && (
                    <div
                      className="univer-pdf-thumb-viewport-box"
                      style={{
                        left: `${viewportRatio.left * 100}%`,
                        top: `${viewportRatio.top * 100}%`,
                        width: `${viewportRatio.width * 100}%`,
                        height: `${viewportRatio.height * 100}%`,
                      }}
                    >
                      <span className="univer-pdf-thumb-viewport-dot" />
                    </div>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}

      {effectiveTab === 'datasets' && features.datasetBinding && (
        <div className="univer-pdf-dataset-panel">
          <div className="univer-pdf-dataset-tip">拖拽字段到画布或点击直接插入绑定组件</div>
          {datasets.length === 0 ? (
            <div className="univer-pdf-empty-note">当前文档暂未配置数据集 Schema</div>
          ) : (
            datasets.map((ds) => (
              <div key={ds.code} className="univer-pdf-dataset-group">
                <div className="univer-pdf-dataset-title">
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                    <UiDatabaseIcon />
                    <span>{ds.name}</span>
                  </span>
                  <code>{ds.code}</code>
                </div>
                <div className="univer-pdf-dataset-fields">
                  {ds.fields.map((f) => (
                    <div
                      key={f.key}
                      className="univer-pdf-dataset-field"
                      draggable
                      onDragStart={(e) => {
                        e.dataTransfer.setData('application/x-univer-pdf-field', JSON.stringify(f));
                        e.dataTransfer.effectAllowed = 'copy';
                      }}
                      onClick={() => handleInsertField(f)}
                      title={`点击或拖拽插入 \${${f.key}}`}
                    >
                      <span className="univer-pdf-field-tag">{f.type}</span>
                      <span className="univer-pdf-field-label">{f.label}</span>
                      <code className="univer-pdf-field-key">{f.key}</code>
                    </div>
                  ))}
                </div>
              </div>
            ))
          )}
        </div>
      )}
    </div>
  );
};
