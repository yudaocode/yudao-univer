import { generateRandomId, ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AlignSelectedPdfElementsCommand,
  DeleteSelectedPdfElementsCommand,
  DuplicateSelectedPdfElementsCommand,
  extractPdfFormValues,
  IPdfIoService,
  type IPdfPageElement,
  IPdfSelectionService,
  type IPdfTableColumn,
  mmToPt,
  type PdfAlignMode,
  PDF_PAGE_PRESETS,
  PdfElementType,
  type PdfUnitModel,
  ptToMm,
  ReorderPdfLayerCommand,
  ReplacePdfSnapshotCommand,
  RestorePdfVersionCommand,
  SavePdfVersionCommand,
  SetPdfPageSizeCommand,
  UpdatePdfElementsCommand,
  UpdatePdfUnitPropsMutation,
} from '@yudao/univer-pdfs';
import React, { useState } from 'react';
import { of } from 'rxjs';
import { UploadBasePdfOperation } from '../../operations/pdf-ui.operation';
import { IPdfsUIFeatureService } from '../../services/pdfs-ui-feature.service';

export const PdfInspectorPanel: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const ioService = useDependency(IPdfIoService);
  const featureService = useDependency(IPdfsUIFeatureService);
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
  const displayUnit = useObservable(selectionService.displayUnit$, selectionService.getDisplayUnit());
  const versionsTick = useObservable(selectionService.versionsChange$, '');
  const [versionLabelInput, setVersionLabelInput] = useState('');
  const [aiPromptInput, setAiPromptInput] = useState(
    '生成 240×140mm 顺丰电子面单/三联采购出库套打模板，含 DataMatrix 追溯码、明细表与签收红章'
  );
  const [aiGenerating, setAiGenerating] = useState(false);

  const currentSnapshot = snapshot ?? unit?.getSnapshot() ?? null;
  if (!currentSnapshot || !unit) return null;
  void versionsTick;

  const activePageId = selState.activePageId ?? currentSnapshot.document.pageOrder[0];
  const selectedId = selState.selectedElementIds[0];
  const element = activePageId && selectedId ? unit.getElement(activePageId, selectedId) : undefined;

  const toUnitVal = (pt: number) => (displayUnit === 'mm' ? ptToMm(pt) : Math.round(pt * 100) / 100);
  const fromUnitVal = (val: number) => (displayUnit === 'mm' ? mmToPt(val) : val);

  const allDatasetFields = (currentSnapshot.metadata?.datasets ?? []).flatMap((ds) => ds.fields);

  const updateElement = (patch: Partial<IPdfPageElement>) => {
    if (!element) return;
    commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
      updates: [{ id: element.id, patch }],
    });
  };

  const runAlign = (mode: PdfAlignMode) => {
    commandService.syncExecuteCommand(AlignSelectedPdfElementsCommand.id, { mode });
  };

  // Document & Paper Inspector when no element is selected
  if (!element) {
    const pageSize = currentSnapshot.document.pageSize;
    const versions = selectionService.listVersionSnapshots(unit.getUnitId());
    const formValues = extractPdfFormValues(currentSnapshot);
    return (
      <div className="univer-pdf-inspector">
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">文档信息</div>
          <label className="univer-pdf-form-row">
            <span>文档名称</span>
            <input
              type="text"
              value={currentSnapshot.name}
              onChange={(e) => unit.setName(e.target.value)}
            />
          </label>
          <label className="univer-pdf-form-row">
            <span>显示单位</span>
            <select
              value={displayUnit}
              onChange={(e) => selectionService.setDisplayUnit(e.target.value as 'mm' | 'pt')}
            >
              <option value="mm">毫米 (mm)</option>
              <option value="pt">点 (pt, 1/72 inch)</option>
            </select>
          </label>
        </div>

        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">🤖 AI 智能票据套打生成</div>
          <textarea
            rows={3}
            value={aiPromptInput}
            onChange={(e) => setAiPromptInput(e.target.value)}
            placeholder="输入票据尺寸与版面需求，例如：生成 240×140mm 三联采购出库套打模板，含 DataMatrix 追溯码..."
            style={{
              width: '100%',
              boxSizing: 'border-box',
              fontSize: 11.5,
              padding: '5px 7px',
              border: '1px solid #cbd5e1',
              borderRadius: 5,
              resize: 'vertical',
            }}
          />
          <div className="univer-pdf-btn-row" style={{ flexWrap: 'wrap' }}>
            <button
              type="button"
              className="univer-pdf-mini-btn"
              onClick={() =>
                setAiPromptInput('生成 240×140mm 顺丰电子面单/三联采购出库套打模板，含 DataMatrix 追溯码、明细表与签收红章')
              }
            >
              240×140 套打单
            </button>
            <button
              type="button"
              className="univer-pdf-mini-btn"
              onClick={() => setAiPromptInput('生成 100×180mm 顺丰智慧物流电子面单，含 GS1-128 追溯条码与签收章')}
            >
              100×180 电子面单
            </button>
            <button
              type="button"
              className="univer-pdf-mini-btn"
              onClick={() => setAiPromptInput('生成 80mm 门店热敏收银小票，含 PDF417 二维条码与商品明细表')}
            >
              80mm 热敏小票
            </button>
          </div>
          <button
            type="button"
            className="univer-pdf-mini-btn is-primary"
            style={{ width: '100%' }}
            disabled={aiGenerating}
            onClick={async () => {
              setAiGenerating(true);
              try {
                const generated = await ioService.generateTemplateByAi(aiPromptInput);
                commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                  unitId: unit.getUnitId(),
                  snapshot: {
                    ...generated,
                    id: unit.getUnitId(),
                  },
                });
              } finally {
                setAiGenerating(false);
              }
            }}
          >
            {aiGenerating ? '正在智能排布毫米级版式...' : '✨ 一键生成毫米级套打模板'}
          </button>
        </div>

        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">🕒 历史版本时光机 ({versions.length})</div>
          <div className="univer-pdf-btn-row">
            <input
              type="text"
              placeholder="版本备注（如：财务核定版）"
              value={versionLabelInput}
              onChange={(e) => setVersionLabelInput(e.target.value)}
              style={{ flex: 1, fontSize: 11.5, padding: '4px 6px', border: '1px solid #cbd5e1', borderRadius: 4 }}
            />
            <button
              type="button"
              className="univer-pdf-mini-btn is-primary"
              onClick={() => {
                commandService.syncExecuteCommand(SavePdfVersionCommand.id, {
                  unitId: unit.getUnitId(),
                  label: versionLabelInput || undefined,
                });
                setVersionLabelInput('');
              }}
            >
              存版本
            </button>
          </div>
          {versions.slice(0, 4).map((ver) => (
            <div
              key={ver.id}
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                fontSize: 11,
                padding: '4px 6px',
                background: '#f8fafc',
                borderRadius: 4,
              }}
            >
              <div>
                <div style={{ fontWeight: 600 }}>{ver.label}</div>
                <div style={{ fontSize: 10, color: '#64748b' }}>{ver.summary}</div>
              </div>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(RestorePdfVersionCommand.id, {
                    unitId: unit.getUnitId(),
                    versionId: ver.id,
                  })
                }
              >
                回滚
              </button>
            </div>
          ))}
        </div>

        {Object.keys(formValues).length > 0 && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading">📝 交互式表单取值 (getFormValues)</div>
            <pre
              style={{
                margin: 0,
                maxHeight: 140,
                overflow: 'auto',
                background: '#0f172a',
                color: '#e2e8f0',
                padding: '6px 8px',
                borderRadius: 5,
                fontSize: 10.5,
              }}
            >
              {JSON.stringify(formValues, null, 2)}
            </pre>
          </div>
        )}

        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">纸张尺寸 ({displayUnit})</div>
          <label className="univer-pdf-form-row">
            <span>预设规格</span>
            <select
              value={pageSize.preset || 'CUSTOM'}
              onChange={(e) => {
                const key = e.target.value as keyof typeof PDF_PAGE_PRESETS;
                if (PDF_PAGE_PRESETS[key]) {
                  commandService.syncExecuteCommand(SetPdfPageSizeCommand.id, {
                    pageSize: PDF_PAGE_PRESETS[key],
                  });
                }
              }}
            >
              <option value="A4">A4 纵向 (210 × 297 mm)</option>
              <option value="A4_LANDSCAPE">A4 横向 (297 × 210 mm)</option>
              <option value="A5">A5 纵向 (148 × 210 mm)</option>
              <option value="INVOICE_240_140">240 × 140 mm 二等分针式票据</option>
              <option value="INVOICE_240_93">240 × 93 mm 三等分针式票据</option>
              <option value="LETTER">US Letter</option>
              <option value="RECEIPT_80MM">80mm 热敏票据</option>
              <option value="CUSTOM">自定义尺寸</option>
            </select>
          </label>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>宽度 ({displayUnit})</span>
              <input
                type="number"
                value={toUnitVal(pageSize.width)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetPdfPageSizeCommand.id, {
                    pageSize: {
                      width: Math.max(72, fromUnitVal(Number(e.target.value) || 0)),
                      height: pageSize.height,
                      preset: 'CUSTOM',
                    },
                  })
                }
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>高度 ({displayUnit})</span>
              <input
                type="number"
                value={toUnitVal(pageSize.height)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetPdfPageSizeCommand.id, {
                    pageSize: {
                      width: pageSize.width,
                      height: Math.max(72, fromUnitVal(Number(e.target.value) || 0)),
                      preset: 'CUSTOM',
                    },
                  })
                }
              />
            </label>
          </div>
        </div>

        {features.basePdfOverlay && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading">套打底图 PDF (sourceDocumentRef)</div>
            {currentSnapshot.sourceDocumentRef ? (
              <div className="univer-pdf-source-card">
                <div>📄 {currentSnapshot.sourceDocumentRef.fileName || 'Imported PDF'}</div>
                <div className="univer-pdf-btn-row">
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() => commandService.syncExecuteCommand(UploadBasePdfOperation.id)}
                  >
                    更换底图
                  </button>
                  <button
                    type="button"
                    className="univer-pdf-mini-btn is-danger"
                    onClick={() =>
                      commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
                        unitId: unit.getUnitId(),
                        patch: { sourceDocumentRef: null },
                      })
                    }
                  >
                    移除底图
                  </button>
                </div>
              </div>
            ) : (
              <button
                type="button"
                className="univer-pdf-mini-btn is-primary"
                style={{ width: '100%' }}
                onClick={() => commandService.syncExecuteCommand(UploadBasePdfOperation.id)}
              >
                上传已有 PDF 作为套打底稿
              </button>
            )}
          </div>
        )}
      </div>
    );
  }

  return (
    <div className="univer-pdf-inspector">
      {/* Quick Actions & 8-Way Alignment / Distribution */}
      <div className="univer-pdf-inspector-section">
        <div className="univer-pdf-inspector-heading">
          <span>
            元素：{element.type.toUpperCase()}
            {selState.selectedElementIds.length > 1 ? ` (多选 ${selState.selectedElementIds.length} 项)` : ''}
          </span>
          <code>{element.id}</code>
        </div>
        <div className="univer-pdf-btn-row">
          <button
            type="button"
            className="univer-pdf-mini-btn"
            onClick={() => commandService.syncExecuteCommand(ReorderPdfLayerCommand.id, { mode: 'front' })}
          >
            置顶
          </button>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            onClick={() => commandService.syncExecuteCommand(ReorderPdfLayerCommand.id, { mode: 'back' })}
          >
            置底
          </button>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            onClick={() => commandService.syncExecuteCommand(DuplicateSelectedPdfElementsCommand.id)}
          >
            复制
          </button>
          <button
            type="button"
            className="univer-pdf-mini-btn is-danger"
            onClick={() => commandService.syncExecuteCommand(DeleteSelectedPdfElementsCommand.id)}
          >
            删除
          </button>
        </div>

        <div className="univer-pdf-btn-row">
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('left')}>
            左对齐
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('center')}>
            水平居中
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('right')}>
            右对齐
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('top')}>
            顶对齐
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('middle')}>
            垂直居中
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('bottom')}>
            底对齐
          </button>
          {selState.selectedElementIds.length >= 3 && (
            <>
              <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('distribute-h')}>
                水平等距
              </button>
              <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('distribute-v')}>
                垂直等距
              </button>
            </>
          )}
        </div>
      </div>

      {/* Geometry & Rotation */}
      <div className="univer-pdf-inspector-section">
        <div className="univer-pdf-inspector-heading">坐标、尺寸 ({displayUnit}) 与旋转</div>
        <div className="univer-pdf-grid-2">
          <label className="univer-pdf-form-col">
            <span>X ({displayUnit})</span>
            <input
              type="number"
              step="0.5"
              value={toUnitVal(element.transform.left)}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, left: fromUnitVal(Number(e.target.value) || 0) },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>Y ({displayUnit})</span>
            <input
              type="number"
              step="0.5"
              value={toUnitVal(element.transform.top)}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, top: fromUnitVal(Number(e.target.value) || 0) },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>宽 W ({displayUnit})</span>
            <input
              type="number"
              step="0.5"
              value={toUnitVal(element.transform.width)}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, width: Math.max(10, fromUnitVal(Number(e.target.value) || 10)) },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>高 H ({displayUnit})</span>
            <input
              type="number"
              step="0.5"
              value={toUnitVal(element.transform.height)}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, height: Math.max(6, fromUnitVal(Number(e.target.value) || 6)) },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>旋转角度 (°)</span>
            <input
              type="number"
              step="5"
              value={element.transform.angle ?? 0}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, angle: Number(e.target.value) || 0 },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>不透明度 (0~1)</span>
            <input
              type="number"
              step="0.05"
              min="0.1"
              max="1"
              value={element.opacity ?? 1}
              onChange={(e) => updateElement({ opacity: Math.min(1, Math.max(0.1, Number(e.target.value) || 1)) })}
            />
          </label>
        </div>
        <label className="univer-pdf-checkbox-row">
          <input
            type="checkbox"
            checked={Boolean(element.locked)}
            onChange={(e) => updateElement({ locked: e.target.checked })}
          />
          <span>锁定位置与尺寸</span>
        </label>
      </div>

      {/* Dataset Field Binding (only shown when datasetBinding feature is enabled) */}
      {features.datasetBinding && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">数据集字段绑定 (bindingField)</div>
          {allDatasetFields.length > 0 && (
            <label className="univer-pdf-form-row">
              <span>快速选择</span>
              <select
                value={element.bindingField || ''}
                onChange={(e) => updateElement({ bindingField: e.target.value || undefined })}
              >
                <option value="">-- 不绑定字段 --</option>
                {allDatasetFields.map((f) => (
                  <option key={f.key} value={f.key}>
                    {f.label} ({f.key})
                  </option>
                ))}
              </select>
            </label>
          )}
          <label className="univer-pdf-form-row">
            <span>字段路径</span>
            <input
              type="text"
              placeholder="例如 order.orderNo 或 items"
              value={element.bindingField || ''}
              onChange={(e) => updateElement({ bindingField: e.target.value || undefined })}
            />
          </label>
        </div>
      )}

      {/* TEXT Inspector */}
      {element.type === PdfElementType.TEXT && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">文本内容与排版</div>
          <label className="univer-pdf-form-col">
            <span>文本内容（支持 {'${field}'} 表达式）</span>
            <textarea
              rows={3}
              value={element.content}
              onChange={(e) => updateElement({ content: e.target.value } as any)}
            />
          </label>
          <label className="univer-pdf-checkbox-row">
            <input
              type="checkbox"
              checked={Boolean(element.autoFitFontSize)}
              onChange={(e) => updateElement({ autoFitFontSize: e.target.checked } as any)}
            />
            <span>溢出自动缩小字号 (Auto-Fit Dynamic Font)</span>
          </label>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>字号 (pt)</span>
              <input
                type="number"
                min={6}
                max={96}
                value={element.style?.fontSize ?? 12}
                onChange={(e) =>
                  updateElement({ style: { ...element.style, fontSize: Number(e.target.value) || 12 } } as any)
                }
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>行高倍数</span>
              <input
                type="number"
                step="0.1"
                min={1}
                max={3}
                value={element.style?.lineHeight ?? 1.4}
                onChange={(e) =>
                  updateElement({ style: { ...element.style, lineHeight: Number(e.target.value) || 1.4 } } as any)
                }
              />
            </label>
          </div>
          <div className="univer-pdf-btn-row">
            <button
              type="button"
              className={`univer-pdf-mini-btn ${element.style?.fontWeight === 'bold' ? 'is-primary' : ''}`}
              onClick={() =>
                updateElement({
                  style: {
                    ...element.style,
                    fontWeight: element.style?.fontWeight === 'bold' ? 'normal' : 'bold',
                  },
                } as any)
              }
            >
              B 加粗
            </button>
            <button
              type="button"
              className={`univer-pdf-mini-btn ${element.style?.italic ? 'is-primary' : ''}`}
              onClick={() =>
                updateElement({ style: { ...element.style, italic: !element.style?.italic } } as any)
              }
            >
              I 斜体
            </button>
            <button
              type="button"
              className={`univer-pdf-mini-btn ${element.style?.underline ? 'is-primary' : ''}`}
              onClick={() =>
                updateElement({ style: { ...element.style, underline: !element.style?.underline } } as any)
              }
            >
              U 下划线
            </button>
          </div>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>水平对齐</span>
              <select
                value={element.style?.textAlign ?? 'left'}
                onChange={(e) =>
                  updateElement({ style: { ...element.style, textAlign: e.target.value as any } } as any)
                }
              >
                <option value="left">左对齐</option>
                <option value="center">居中</option>
                <option value="right">右对齐</option>
              </select>
            </label>
            <label className="univer-pdf-form-col">
              <span>垂直对齐</span>
              <select
                value={element.style?.verticalAlign ?? 'middle'}
                onChange={(e) =>
                  updateElement({ style: { ...element.style, verticalAlign: e.target.value as any } } as any)
                }
              >
                <option value="top">顶部</option>
                <option value="middle">居中</option>
                <option value="bottom">底部</option>
              </select>
            </label>
            <label className="univer-pdf-form-col">
              <span>文字颜色</span>
              <input
                type="color"
                value={element.style?.color || '#1f2329'}
                onChange={(e) => updateElement({ style: { ...element.style, color: e.target.value } } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>背景填充</span>
              <div style={{ display: 'flex', gap: 4 }}>
                <input
                  type="color"
                  value={element.style?.backgroundColor || '#ffffff'}
                  onChange={(e) =>
                    updateElement({ style: { ...element.style, backgroundColor: e.target.value } } as any)
                  }
                />
                <button
                  type="button"
                  className="univer-pdf-mini-btn"
                  onClick={() => updateElement({ style: { ...element.style, backgroundColor: undefined } } as any)}
                >
                  透明
                </button>
              </div>
            </label>
          </div>
        </div>
      )}

      {/* LIST Inspector */}
      {element.type === PdfElementType.LIST && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">项目列表配置</div>
          <label className="univer-pdf-form-row">
            <span>列表样式</span>
            <select
              value={element.listType}
              onChange={(e) => updateElement({ listType: e.target.value as any } as any)}
            >
              <option value="bullet">• 圆点无序列表</option>
              <option value="ordered">1. 数字有序列表</option>
              <option value="check">☑ 勾选清单列表</option>
            </select>
          </label>
          <label className="univer-pdf-form-col">
            <span>列表项（每行一条）</span>
            <textarea
              rows={4}
              value={element.items.join('\n')}
              onChange={(e) =>
                updateElement({ items: e.target.value.split('\n') } as any)
              }
            />
          </label>
        </div>
      )}

      {/* STAMP Inspector */}
      {element.type === PdfElementType.STAMP && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">电子签章配置</div>
          <label className="univer-pdf-form-row">
            <span>印章外框</span>
            <select
              value={element.stampShape || 'oval'}
              onChange={(e) => updateElement({ stampShape: e.target.value as any } as any)}
            >
              <option value="oval">椭圆公章 / 专用章</option>
              <option value="rect">方型财务核验章</option>
            </select>
          </label>
          <label className="univer-pdf-form-col">
            <span>主章文字</span>
            <input
              type="text"
              value={element.primaryText}
              onChange={(e) => updateElement({ primaryText: e.target.value } as any)}
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>副章文字</span>
            <input
              type="text"
              value={element.secondaryText || ''}
              onChange={(e) => updateElement({ secondaryText: e.target.value } as any)}
            />
          </label>
          <label className="univer-pdf-form-row">
            <span>印泥颜色</span>
            <input
              type="color"
              value={element.color || '#dc2626'}
              onChange={(e) => updateElement({ color: e.target.value } as any)}
            />
          </label>
        </div>
      )}

      {/* INK Inspector */}
      {element.type === PdfElementType.INK && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">手写签批笔迹</div>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>笔迹颜色</span>
              <input
                type="color"
                value={element.strokeColor || '#ef4444'}
                onChange={(e) => updateElement({ strokeColor: e.target.value } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>笔迹粗细 (pt)</span>
              <input
                type="number"
                step="0.5"
                min="1"
                max="12"
                value={element.strokeWidth ?? 2.2}
                onChange={(e) => updateElement({ strokeWidth: Number(e.target.value) || 2 } as any)}
              />
            </label>
          </div>
        </div>
      )}

      {/* IMAGE Inspector */}
      {element.type === PdfElementType.IMAGE && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">图片资源设置</div>
          <button
            type="button"
            className="univer-pdf-mini-btn is-primary"
            style={{ width: '100%' }}
            onClick={() => {
              const input = document.createElement('input');
              input.type = 'file';
              input.accept = 'image/png,image/jpeg,image/webp';
              input.onchange = () => {
                const file = input.files?.[0];
                if (!file) return;
                const reader = new FileReader();
                reader.onload = () => {
                  updateElement({ src: String(reader.result || '') } as any);
                };
                reader.readAsDataURL(file);
              };
              input.click();
            }}
          >
            上传本地图片 (PNG / JPG)
          </button>
          <label className="univer-pdf-form-col">
            <span>图片 URL / DataURI</span>
            <input
              type="text"
              placeholder="https://... 或 data:image/png;base64,..."
              value={element.src || ''}
              onChange={(e) => updateElement({ src: e.target.value } as any)}
            />
          </label>
          <label className="univer-pdf-form-row">
            <span>缩放模式</span>
            <select
              value={element.fit || 'contain'}
              onChange={(e) => updateElement({ fit: e.target.value as any } as any)}
            >
              <option value="contain">等比完整显示 (contain)</option>
              <option value="cover">裁切铺满 (cover)</option>
              <option value="fill">拉伸填充 (fill)</option>
            </select>
          </label>
        </div>
      )}

      {/* QRCODE / BARCODE Inspector */}
      {(element.type === PdfElementType.QRCODE || element.type === PdfElementType.BARCODE) && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">码值与外观</div>
          <label className="univer-pdf-form-col">
            <span>码值内容 / 表达式</span>
            <input
              type="text"
              value={element.content}
              onChange={(e) => updateElement({ content: e.target.value } as any)}
            />
          </label>
          {element.type === PdfElementType.BARCODE && (
            <>
              <label className="univer-pdf-form-row">
                <span>条码制式</span>
                <select
                  value={element.barcodeFormat || 'CODE128'}
                  onChange={(e) => updateElement({ barcodeFormat: e.target.value as any } as any)}
                >
                  <option value="CODE128">CODE128 (通用物流/单号)</option>
                  <option value="GS1_128">GS1-128 (供应链 AI 追溯码)</option>
                  <option value="DATAMATRIX">DataMatrix (ECC200 高密工业二维码)</option>
                  <option value="PDF417">PDF417 (堆叠式二维条码/单证)</option>
                  <option value="EAN13">EAN13 (13位商品码)</option>
                  <option value="EAN8">EAN8 (8位短商品码)</option>
                  <option value="UPC">UPC-A (北美零售码)</option>
                  <option value="CODE39">CODE39 (工业资产码)</option>
                  <option value="ITF14">ITF14 (外箱储运码)</option>
                </select>
              </label>
              <label className="univer-pdf-checkbox-row">
                <input
                  type="checkbox"
                  checked={element.displayValue ?? true}
                  onChange={(e) => updateElement({ displayValue: e.target.checked } as any)}
                />
                <span>底部显示可读字符</span>
              </label>
            </>
          )}
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>前景色</span>
              <input
                type="color"
                value={element.foregroundColor || '#111827'}
                onChange={(e) => updateElement({ foregroundColor: e.target.value } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>背景色</span>
              <input
                type="color"
                value={element.backgroundColor || '#ffffff'}
                onChange={(e) => updateElement({ backgroundColor: e.target.value } as any)}
              />
            </label>
          </div>
        </div>
      )}

      {/* SHAPE / HIGHLIGHT Inspector */}
      {element.type === PdfElementType.SHAPE && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">图形 / 高亮样式</div>
          <label className="univer-pdf-form-row">
            <span>图形类型</span>
            <select
              value={element.shapeType}
              onChange={(e) => updateElement({ shapeType: e.target.value as any } as any)}
            >
              <option value="rect">矩形 / 边框块</option>
              <option value="line">分割线 / 批注线</option>
              <option value="ellipse">椭圆框</option>
              <option value="highlight">荧光高亮块</option>
            </select>
          </label>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>填充色</span>
              <input
                type="color"
                value={element.fillColor || '#fde047'}
                onChange={(e) => updateElement({ fillColor: e.target.value } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>描边色</span>
              <input
                type="color"
                value={element.strokeColor || '#3b82f6'}
                onChange={(e) => updateElement({ strokeColor: e.target.value } as any)}
              />
            </label>
          </div>
          <label className="univer-pdf-form-row">
            <span>线宽 (pt)</span>
            <input
              type="number"
              min={0}
              max={12}
              step={0.5}
              value={element.strokeWidth ?? 1}
              onChange={(e) => updateElement({ strokeWidth: Number(e.target.value) || 0 } as any)}
            />
          </label>
        </div>
      )}

      {/* SVG Vector Inspector */}
      {element.type === PdfElementType.SVG && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">SVG 矢量源码</div>
          <label className="univer-pdf-form-col">
            <span>SVG XML（矢量无损缩放）</span>
            <textarea
              rows={5}
              value={element.svgContent}
              onChange={(e) => updateElement({ svgContent: e.target.value } as any)}
            />
          </label>
        </div>
      )}

      {/* Interactive Form Widgets Inspector (CHECKBOX / RADIO_GROUP / SELECT) */}
      {(element.type === PdfElementType.CHECKBOX ||
        element.type === PdfElementType.RADIO_GROUP ||
        element.type === PdfElementType.SELECT) && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">📝 交互式表单控件配置</div>
          <label className="univer-pdf-form-row">
            <span>表单键名 (fieldKey)</span>
            <input
              type="text"
              value={element.fieldKey || ''}
              onChange={(e) => updateElement({ fieldKey: e.target.value })}
            />
          </label>
          {element.type === PdfElementType.CHECKBOX ? (
            <>
              <label className="univer-pdf-form-row">
                <span>显示标签</span>
                <input
                  type="text"
                  value={element.label}
                  onChange={(e) => updateElement({ label: e.target.value } as any)}
                />
              </label>
              <label className="univer-pdf-checkbox-row">
                <input
                  type="checkbox"
                  checked={Boolean(element.checked)}
                  onChange={(e) => updateElement({ checked: e.target.checked } as any)}
                />
                <span>默认勾选状态</span>
              </label>
            </>
          ) : (
            <>
              <label className="univer-pdf-form-col">
                <span>候选选项（每行一项）</span>
                <textarea
                  rows={3}
                  value={(element.options ?? []).join('\n')}
                  onChange={(e) =>
                    updateElement({
                      options: e.target.value
                        .split('\n')
                        .map((s) => s.trim())
                        .filter(Boolean),
                    } as any)
                  }
                />
              </label>
              <label className="univer-pdf-form-row">
                <span>当前值</span>
                <input
                  type="text"
                  value={element.value || ''}
                  onChange={(e) => updateElement({ value: e.target.value } as any)}
                />
              </label>
            </>
          )}
        </div>
      )}

      {/* TABLE Inspector */}
      {element.type === PdfElementType.TABLE && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">
            <span>{features.dynamicTable || features.datasetBinding ? '动态表格列配置' : '表格列配置'}</span>
            <button
              type="button"
              className="univer-pdf-mini-btn is-primary"
              onClick={() => {
                const nextCols: IPdfTableColumn[] = [
                  ...element.columns,
                  {
                    id: `col-${generateRandomId(4)}`,
                    header: `新列 ${element.columns.length + 1}`,
                    field: `col${element.columns.length + 1}`,
                    widthRatio: 1,
                    align: 'left',
                  },
                ];
                updateElement({ columns: nextCols } as any);
              }}
            >
              + 添加列
            </button>
          </div>

          {element.columns.map((col, idx) => (
            <div key={col.id || idx} className="univer-pdf-col-editor">
              <input
                type="text"
                placeholder="表头"
                value={col.header}
                onChange={(e) => {
                  const next = [...element.columns];
                  next[idx] = { ...col, header: e.target.value };
                  updateElement({ columns: next } as any);
                }}
              />
              {(features.dynamicTable || features.datasetBinding) && (
                <input
                  type="text"
                  placeholder="field"
                  value={col.field}
                  onChange={(e) => {
                    const next = [...element.columns];
                    next[idx] = { ...col, field: e.target.value };
                    updateElement({ columns: next } as any);
                  }}
                />
              )}
              <input
                type="number"
                min={0.5}
                step={0.5}
                title="列宽权重"
                style={{ width: 46 }}
                value={col.widthRatio}
                onChange={(e) => {
                  const next = [...element.columns];
                  next[idx] = { ...col, widthRatio: Math.max(0.5, Number(e.target.value) || 1) };
                  updateElement({ columns: next } as any);
                }}
              />
              {element.columns.length > 1 && (
                <button
                  type="button"
                  className="univer-pdf-mini-btn is-danger"
                  onClick={() => {
                    const next = element.columns.filter((_, i) => i !== idx);
                    updateElement({ columns: next } as any);
                  }}
                >
                  ×
                </button>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
