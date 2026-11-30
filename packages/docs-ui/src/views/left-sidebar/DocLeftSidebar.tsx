import {
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { DocSelectionManagerService, RichTextEditingMutation } from '@univerjs/docs';
import { ISidebarService, useDependency, useObservable } from '@univerjs/ui';
import {
  extractDocCatalog,
  type IDocCatalogItem,
  type IDocDatasetField,
  type IDocResolvedSdtControl,
  IDocSdtService,
  InsertDocSdtCommand,
  listDocSdtControls,
} from '@yudao/univer-docs';
import React, { useEffect, useState } from 'react';
import {
  DOC_INSPECTOR_SIDEBAR_ID,
  FillDocSampleDatasetOperation,
  openDocInspectorSidebar,
  QuickInsertDocSdtOperation,
} from '../../operations/docs-ui.operation';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';

const KIND_BADGE: Record<string, string> = {
  text: 'T 文本',
  richText: 'T 富文本',
  date: '📅 日期',
  dropDownList: '▾ 下拉',
  comboBox: '▾ 组合',
  checkbox: '☑ 复选',
  radio: '◉ 单选组',
  multiSelect: '☑ 多选',
  number: '＃ 数值',
  repeatingSection: '↻ 列表',
};

export const DocLeftSidebar: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionManagerService = useDependency(DocSelectionManagerService);
  const sidebarService = useDependency(ISidebarService);
  const sdtService = useDependency(IDocSdtService);
  const featureService = useDependency(IDocsUIFeatureService);

  const features = useObservable(featureService.features$, featureService.getFeatures());
  const activeControlId = useObservable(sdtService.activeControlId$, sdtService.getActiveControlId());
  const metaVersion = useObservable(sdtService.metadataChange$, '');

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    false,
    [instanceService]
  );

  const [tab, setTab] = useState<'controls' | 'datasets' | 'toc'>('controls');
  const [rev, setRev] = useState(0);

  // Re-read SDT controls whenever RichTextEditingMutation mutates document content
  useEffect(() => {
    const disp = commandService.onCommandExecuted((info) => {
      if (info.id === RichTextEditingMutation.id || info.id.startsWith('yudao-docs')) {
        setRev((v) => v + 1);
      }
    });
    return () => disp.dispose();
  }, [commandService]);

  useEffect(() => {
    if (!features.sdtControls && features.datasetBinding) {
      setTab('datasets');
    } else if (features.sdtControls && !features.datasetBinding) {
      setTab('controls');
    }
  }, [features.sdtControls, features.datasetBinding]);

  if (!unit || (!features.sdtControls && !features.datasetBinding)) {
    return null;
  }

  void rev;
  void metaVersion;

  const controls: IDocResolvedSdtControl[] = listDocSdtControls(unit.getSnapshot());
  const catalogItems: IDocCatalogItem[] = extractDocCatalog(unit.getSnapshot());
  const metadata = sdtService.getTemplateMetadata(unit.getUnitId());
  const datasets = metadata.datasets ?? [];

  const handleJumpCatalog = (item: IDocCatalogItem) => {
    try {
      selectionManagerService.replaceDocRanges(
        [
          {
            startOffset: item.startIndex,
            endOffset: item.startIndex,
            collapsed: true,
          },
        ],
        {
          unitId: unit.getUnitId(),
          subUnitId: unit.getUnitId(),
        }
      );
    } catch {
      // Ignore selection sync errors if canvas not focused yet
    }
  };

  const handleFocusControl = (ctrl: IDocResolvedSdtControl) => {
    try {
      selectionManagerService.replaceDocRanges(
        [
          {
            startOffset: ctrl.startIndex,
            endOffset: ctrl.endIndex + 1,
          },
        ],
        {
          unitId: unit.getUnitId(),
          subUnitId: unit.getUnitId(),
        }
      );
    } catch {
      // Ignore selection sync errors if canvas not focused yet
    }
    sdtService.setActiveControlId(ctrl.id);
    if (!sidebarService.visible || sidebarService.options?.id !== DOC_INSPECTOR_SIDEBAR_ID) {
      openDocInspectorSidebar(sidebarService);
    }
  };

  const handleInsertBoundField = (field: IDocDatasetField) => {
    commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
      unitId: unit.getUnitId(),
      spec: {
        kind: field.kind ?? 'text',
        alias: field.label,
        tag: field.key.replace(/\./g, '_'),
        bindingPath: field.key,
        lock: 'sdtLocked',
        required: true,
        listItems: field.options,
      },
    });
  };

  return (
    <div className="yudao-doc-left-panel">
      <div className="yudao-doc-left-tabs">
        {features.sdtControls && (
          <button
            type="button"
            className={`yudao-doc-left-tab ${tab === 'controls' ? 'is-active' : ''}`}
            onClick={() => setTab('controls')}
          >
            🧩 结构化控件 ({controls.length})
          </button>
        )}
        {features.datasetBinding && (
          <button
            type="button"
            className={`yudao-doc-left-tab ${tab === 'datasets' ? 'is-active' : ''}`}
            onClick={() => setTab('datasets')}
          >
            🗂 数据集
          </button>
        )}
        <button
          type="button"
          className={`yudao-doc-left-tab ${tab === 'toc' ? 'is-active' : ''}`}
          onClick={() => setTab('toc')}
        >
          📑 大纲 ({catalogItems.length})
        </button>
      </div>

      {tab === 'toc' ? (
        <div className="yudao-doc-left-body">
          <div style={{ fontSize: 11, color: '#64748b', fontWeight: 600 }}>
            文档章节大纲（点击定位章节，对标 Canvas-Editor TOC）：
          </div>
          {catalogItems.length === 0 ? (
            <div style={{ fontSize: 12, color: '#94a3b8', textAlign: 'center', padding: '24px 8px' }}>
              未检测到标题或「一、 / 第一条 / 1.1」章节结构。
            </div>
          ) : (
            catalogItems.map((item, idx) => (
              <div
                key={`${item.startIndex}_${idx}`}
                className="yudao-doc-ctrl-card"
                style={{
                  paddingLeft: 8 + (item.level - 1) * 12,
                  cursor: 'pointer',
                }}
                onClick={() => handleJumpCatalog(item)}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  <span
                    style={{
                      fontSize: 9.5,
                      padding: '1px 4px',
                      borderRadius: 3,
                      background: item.level === 1 ? '#dbeafe' : '#f1f5f9',
                      color: item.level === 1 ? '#1d4ed8' : '#475569',
                      fontWeight: 700,
                    }}
                  >
                    H{item.level}
                  </span>
                  <span
                    style={{
                      fontSize: item.level === 1 ? 12 : 11.5,
                      fontWeight: item.level === 1 ? 700 : 500,
                      color: '#0f172a',
                      overflow: 'hidden',
                      textOverflow: 'ellipsis',
                      whiteSpace: 'nowrap',
                    }}
                  >
                    {item.title}
                  </span>
                </div>
              </div>
            ))
          )}
        </div>
      ) : tab === 'controls' && features.sdtControls ? (
        <div className="yudao-doc-left-body">
          <div style={{ fontSize: 11, color: '#64748b', fontWeight: 600 }}>光标处快速插入控件：</div>
          <div className="yudao-doc-quick-grid">
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(QuickInsertDocSdtOperation.id, { kind: 'text' })
              }
            >
              + 文本填写项
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(QuickInsertDocSdtOperation.id, { kind: 'date' })
              }
            >
              + 日期控件
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(QuickInsertDocSdtOperation.id, {
                  kind: 'dropDownList',
                })
              }
            >
              + 下拉单选
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(QuickInsertDocSdtOperation.id, { kind: 'checkbox' })
              }
            >
              + 复选框
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(QuickInsertDocSdtOperation.id, { kind: 'radio' })
              }
            >
              + 单选组 (◉)
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(QuickInsertDocSdtOperation.id, { kind: 'multiSelect' })
              }
            >
              + 多选下拉
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(QuickInsertDocSdtOperation.id, { kind: 'number' })
              }
            >
              + 数值域 (＃)
            </button>
          </div>

          <div style={{ fontSize: 11, color: '#64748b', fontWeight: 600, marginTop: 4 }}>
            文档内控件大纲（点击定位）：
          </div>

          {controls.length === 0 ? (
            <div style={{ fontSize: 12, color: '#94a3b8', textAlign: 'center', padding: '24px 8px' }}>
              暂无结构化控件，点击上方按钮或切换至「数据集」插入。
            </div>
          ) : (
            controls.map((ctrl) => (
              <div
                key={ctrl.id}
                className={`yudao-doc-ctrl-card ${activeControlId === ctrl.id ? 'is-active' : ''}`}
                onClick={() => handleFocusControl(ctrl)}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 4 }}>
                  <span style={{ fontWeight: 600, fontSize: 12 }}>
                    {ctrl.alias}
                    {ctrl.required && <span style={{ color: '#ef4444', marginLeft: 2 }}>*</span>}
                  </span>
                  <span
                    style={{
                      fontSize: 10,
                      padding: '1px 5px',
                      borderRadius: 4,
                      background: '#f1f5f9',
                      color: '#475569',
                    }}
                  >
                    {KIND_BADGE[ctrl.kind] || ctrl.kind}
                  </span>
                </div>
                <div
                  style={{
                    fontSize: 11,
                    color: ctrl.showingPlaceholder ? '#94a3b8' : '#0f172a',
                    marginTop: 4,
                    whiteSpace: 'nowrap',
                    overflow: 'hidden',
                    textOverflow: 'ellipsis',
                  }}
                >
                  {ctrl.displayText}
                </div>
                <div style={{ display: 'flex', gap: 6, marginTop: 4, fontSize: 10, color: '#64748b', flexWrap: 'wrap' }}>
                  <span>#{ctrl.tag}</span>
                  {ctrl.lock !== 'unlocked' && <span>🛡 {ctrl.lock}</span>}
                  {ctrl.bindingPath && <span style={{ color: '#059669' }}>⚡ {ctrl.bindingPath}</span>}
                  {ctrl.computedExpr && <span style={{ color: '#2563eb' }}>∑ {ctrl.computedExpr}</span>}
                </div>
              </div>
            ))
          )}
        </div>
      ) : (
        <div className="yudao-doc-left-body">
          <button
            type="button"
            className="yudao-doc-mini-btn is-primary"
            onClick={() => commandService.syncExecuteCommand(FillDocSampleDatasetOperation.id)}
          >
            ⚡ 一键填充示例业务数据
          </button>

          <div style={{ fontSize: 11, color: '#64748b', lineHeight: 1.5 }}>
            点击下方字段，即可在当前 Word 光标位置插入已绑定数据路径的结构化控件：
          </div>

          {datasets.map((group) => (
            <div key={group.id} className="yudao-doc-section" style={{ padding: '8px 10px' }}>
              <div className="yudao-doc-section-title">{group.name}</div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                {group.fields.map((field) => (
                  <button
                    key={field.key}
                    type="button"
                    className="yudao-doc-mini-btn"
                    style={{
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      textAlign: 'left',
                    }}
                    onClick={() => handleInsertBoundField(field)}
                  >
                    <span>{field.label}</span>
                    <code style={{ fontSize: 10, color: '#059669' }}>{field.key}</code>
                  </button>
                ))}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
