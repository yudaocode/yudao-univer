import {
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  ScrollToCellOperation,
  SetRangeValuesMutation,
  SheetsSelectionsService,
} from '@univerjs/sheets';
import { ISidebarService, useDependency, useObservable } from '@univerjs/ui';
import {
  BindSheetCellDatasetCommand,
  cellCoordsToA1,
  type ISheetBoundCellInfo,
  ISheetTemplateService,
  scanWorkbookBoundCells,
} from '@yudao/univer-sheets';
import React, { useEffect, useState } from 'react';
import {
  FillSheetSampleDatasetOperation,
  openSheetInspectorSidebar,
  SHEET_INSPECTOR_SIDEBAR_ID,
} from '../../operations/sheets-ui.operation';
import { ISheetsUIFeatureService } from '../../services/sheets-ui-feature.service';

export const SheetLeftSidebar: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(SheetsSelectionsService);
  const sidebarService = useDependency(ISidebarService);
  const templateService = useDependency(ISheetTemplateService);
  const featureService = useDependency(ISheetsUIFeatureService);

  const features = useObservable(featureService.features$, featureService.getFeatures());
  const metaVersion = useObservable(templateService.metadataChange$, '');

  const workbook = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<Workbook>(UniverInstanceType.UNIVER_SHEET),
    instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET),
    false,
    [instanceService]
  );

  const [tab, setTab] = useState<'datasets' | 'cells'>('datasets');
  const [rev, setRev] = useState(0);
  const [activeCellLabel, setActiveCellLabel] = useState('A1');

  useEffect(() => {
    const disp = commandService.onCommandExecuted((info) => {
      if (info.id === SetRangeValuesMutation.id || info.id.startsWith('yudao-sheets')) {
        setRev((v) => v + 1);
      }
    });
    return () => disp.dispose();
  }, [commandService]);

  useEffect(() => {
    const sub = selectionService.selectionChanged$.subscribe(() => {
      const primary = selectionService.getCurrentLastSelectionPrimaryCell();
      if (primary) {
        setActiveCellLabel(cellCoordsToA1(primary.actualRow, primary.actualColumn));
      }
    });
    return () => sub.unsubscribe();
  }, [selectionService]);

  if (!workbook || !features.datasetBinding) {
    return null;
  }

  void rev;
  void metaVersion;

  const metadata = templateService.getTemplateMetadata(workbook.getUnitId());
  const datasets = metadata.datasets ?? [];
  const boundCells = scanWorkbookBoundCells(workbook.save(), metadata.sampleData);

  const handleJumpToCell = (item: ISheetBoundCellInfo) => {
    try {
      selectionService.setSelections(workbook.getUnitId(), item.sheetId, [
        {
          range: {
            startRow: item.row,
            endRow: item.row,
            startColumn: item.col,
            endColumn: item.col,
          },
          primary: {
            actualRow: item.row,
            actualColumn: item.col,
            startRow: item.row,
            endRow: item.row,
            startColumn: item.col,
            endColumn: item.col,
            isMerged: false,
            isMergedMainCell: false,
          },
          style: null,
        },
      ]);
      commandService.syncExecuteCommand(ScrollToCellOperation.id, {
        unitId: workbook.getUnitId(),
        range: {
          startRow: item.row,
          endRow: item.row,
          startColumn: item.col,
          endColumn: item.col,
        },
      });
    } catch {
      // Ignore if renderer not yet ready
    }
    if (!sidebarService.visible || sidebarService.options?.id !== SHEET_INSPECTOR_SIDEBAR_ID) {
      openSheetInspectorSidebar(sidebarService);
    }
  };

  return (
    <div className="yudao-sheet-left-panel">
      <div className="yudao-sheet-left-tabs">
        <button
          type="button"
          className={`yudao-sheet-left-tab ${tab === 'datasets' ? 'is-active' : ''}`}
          onClick={() => setTab('datasets')}
        >
          🗂 业务数据集
        </button>
        <button
          type="button"
          className={`yudao-sheet-left-tab ${tab === 'cells' ? 'is-active' : ''}`}
          onClick={() => setTab('cells')}
        >
          📍 绑定项 ({boundCells.length})
        </button>
      </div>

      {tab === 'datasets' ? (
        <div className="yudao-sheet-left-body">
          <button
            type="button"
            className="yudao-sheet-btn is-primary"
            onClick={() => commandService.syncExecuteCommand(FillSheetSampleDatasetOperation.id)}
          >
            ⚡ 展开并填充测试数据 (可 Ctrl+Z)
          </button>

          <div
            style={{
              fontSize: 11,
              color: '#475569',
              background: '#f1f5f9',
              padding: '6px 8px',
              borderRadius: 6,
              lineHeight: 1.5,
            }}
          >
            当前选中单元格：<strong style={{ color: '#274fee' }}>{activeCellLabel}</strong>
            <br />
            点击字段自动写入绑定表达式（<code>#items.*</code> 为纵向列表自动下推）。
          </div>

          {datasets.map((group) => (
            <div key={group.id} className="yudao-sheet-section" style={{ padding: '8px 10px' }}>
              <div className="yudao-sheet-section-title">
                <span>{group.name}</span>
                {group.isList && (
                  <span
                    style={{
                      fontSize: 10,
                      padding: '1px 5px',
                      borderRadius: 4,
                      background: '#dbeafe',
                      color: '#1d4ed8',
                    }}
                  >
                    列表展开
                  </span>
                )}
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                {group.fields.map((field) => (
                  <button
                    key={field.key}
                    type="button"
                    className="yudao-sheet-btn"
                    style={{
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      textAlign: 'left',
                    }}
                    onClick={() =>
                      commandService.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
                        unitId: workbook.getUnitId(),
                        expression: field.key,
                      })
                    }
                  >
                    <span>{field.label}</span>
                    <code
                      style={{
                        fontSize: 10,
                        color: field.isListField ? '#1d4ed8' : '#059669',
                      }}
                    >
                      {field.key}
                    </code>
                  </button>
                ))}
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div className="yudao-sheet-left-body">
          {boundCells.length === 0 ? (
            <div style={{ fontSize: 12, color: '#94a3b8', textAlign: 'center', padding: '24px 8px' }}>
              当前工作簿暂无绑定表达式（或已完成数据填充，按 Ctrl+Z 可回到模板态）。
            </div>
          ) : (
            boundCells.map((item) => (
              <div
                key={`${item.sheetId}_${item.row}_${item.col}`}
                className="yudao-sheet-section"
                style={{ padding: '8px 10px', cursor: 'pointer', background: '#ffffff' }}
                onClick={() => handleJumpToCell(item)}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <strong style={{ color: '#0f172a', fontSize: 12 }}>
                    {item.sheetName}!{item.cellRef}
                  </strong>
                  <span
                    style={{
                      fontSize: 10,
                      padding: '1px 6px',
                      borderRadius: 999,
                      background: item.kind === 'list' ? '#dbeafe' : '#dcfce7',
                      color: item.kind === 'list' ? '#1d4ed8' : '#166534',
                    }}
                  >
                    {item.kind === 'list' ? '↻ 列表自动下推' : '• 单值填充'}
                  </span>
                </div>
                <code style={{ fontSize: 11, color: '#475569', wordBreak: 'break-all' }}>
                  {item.rawText}
                </code>
              </div>
            ))
          )}
        </div>
      )}
    </div>
  );
};
