import { ICommandService, IUniverInstanceService, LocaleService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddPdfElementCommand,
  AddPdfPageCommand,
  type IPdfDatasetField,
  IPdfIoService,
  IPdfSelectionService,
  PdfElementType,
  type PdfUnitModel,
  RemovePdfPageCommand,
  ReorderPdfPagesCommand,
  ReplacePdfSnapshotCommand,
} from '@yudao/univer-pdfs';
import React, { useState } from 'react';
import { of } from 'rxjs';
import { IPdfsUIFeatureService } from '../../services/pdfs-ui-feature.service';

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

  const effectiveTab = features.datasetBinding ? tab : 'pages';

  return (
    <div className="univer-pdf-left-sidebar">
      {features.datasetBinding ? (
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
          <div className="univer-pdf-thumb-toolbar" style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
            <button
              type="button"
              className="univer-pdf-mini-btn is-primary"
              style={{ width: '100%' }}
              onClick={() => commandService.syncExecuteCommand(AddPdfPageCommand.id)}
            >
              + {localeService.t('pdfs.sidebar.addPage')}
            </button>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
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
            </div>
            <div
              style={{
                marginTop: 4,
                padding: '6px 7px',
                background: '#f8fafc',
                border: '1px solid #e2e8f0',
                borderRadius: 5,
                display: 'flex',
                flexDirection: 'column',
                gap: 4,
              }}
            >
              <div style={{ fontSize: 10.5, fontWeight: 700, color: '#1e293b' }}>🤖 AI 智能票据套打生成</div>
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
                  border: '1px solid #cbd5e1',
                  borderRadius: 4,
                }}
              />
              <button
                type="button"
                className="univer-pdf-mini-btn is-primary"
                style={{ width: '100%' }}
                onClick={async () => {
                  const generated = await ioService.generateTemplateByAi(aiQuickPrompt);
                  commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                    unitId: unit.getUnitId(),
                    snapshot: { ...generated, id: unit.getUnitId() },
                  });
                }}
              >
                ✨ AI 生成套打版面
              </button>
            </div>
          </div>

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
                onClick={() => selectionService.setActivePage(pid)}
              >
                <div className="univer-pdf-thumb-header">
                  <span className="univer-pdf-thumb-index">
                    {idx + 1}. {p.title || `Page ${idx + 1}`}
                  </span>
                  <div className="univer-pdf-thumb-actions" onClick={(e) => e.stopPropagation()}>
                    {idx > 0 && (
                      <button type="button" title="上移" onClick={() => movePage(idx, -1)}>
                        ↑
                      </button>
                    )}
                    {idx < pageOrder.length - 1 && (
                      <button type="button" title="下移" onClick={() => movePage(idx, 1)}>
                        ↓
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
                </div>

                <div
                  className="univer-pdf-thumb-preview"
                  style={{
                    width: thumbWidth,
                    height: thumbHeight,
                    backgroundColor: p.backgroundColor || '#ffffff',
                  }}
                >
                  {pageEls.map((el) => {
                    if (el.hidden) return null;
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
                            el.type === PdfElementType.STAMP || el.type === PdfElementType.INK
                              ? 'rgba(220, 38, 38, 0.28)'
                              : el.type === PdfElementType.SHAPE && el.shapeType === 'highlight'
                                ? 'rgba(250, 204, 21, 0.55)'
                                : el.type === PdfElementType.TABLE
                                  ? 'rgba(39, 79, 238, 0.14)'
                                  : el.type === PdfElementType.QRCODE || el.type === PdfElementType.BARCODE
                                    ? 'rgba(15, 23, 42, 0.22)'
                                    : 'rgba(100, 116, 139, 0.16)',
                          border: '1px solid rgba(100, 116, 139, 0.35)',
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
                  <span>📦 {ds.name}</span>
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
