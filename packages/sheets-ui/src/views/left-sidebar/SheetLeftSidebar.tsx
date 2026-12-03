import {
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  ScrollToCellOperation,
  SetRangeValuesMutation,
  SetWorksheetActiveOperation,
  SheetsSelectionsService,
} from '@univerjs/sheets';
import { ISidebarService, useDependency, useObservable } from '@univerjs/ui';
import {
  BindSheetCellDatasetCommand,
  cellCoordsToA1,
  type ISheetBoundCellInfo,
  ISheetTemplateService,
  resolveSelectionMasterCell,
  scanWorkbookBoundCells,
} from '@yudaocode/univer-sheets';
import React, { useEffect, useState } from 'react';
import { useSheetsUILocale } from '../../locale/use-sheets-ui-locale';
import {
  FillSheetSampleDatasetOperation,
  openSheetInspectorSidebar,
  SHEET_INSPECTOR_SIDEBAR_ID,
} from '../../operations/sheets-ui.operation';
import { ISheetsUIFeatureService } from '../../services/sheets-ui-feature.service';

export const SheetLeftSidebar: React.FC = () => {
  const { t } = useSheetsUILocale();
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
    const refreshActiveCell = () => {
      const primary = selectionService.getCurrentLastSelectionPrimaryCell();
      const activeSheet = workbook?.getActiveSheet();
      const resolved = resolveSelectionMasterCell(primary, activeSheet?.getMergeData());
      setActiveCellLabel(cellCoordsToA1(resolved.row, resolved.col));
    };
    const disp = commandService.onCommandExecuted((info) => {
      if (
        info.id === SetRangeValuesMutation.id ||
        info.id === SetWorksheetActiveOperation.id ||
        info.id.startsWith('yudao-sheets')
      ) {
        setRev((v) => v + 1);
        if (info.id === SetWorksheetActiveOperation.id) {
          refreshActiveCell();
        }
      }
    });
    const sub = selectionService.selectionChanged$.subscribe(() => {
      refreshActiveCell();
    });
    refreshActiveCell();
    return () => {
      disp.dispose();
      sub.unsubscribe();
    };
  }, [commandService, selectionService, workbook]);

  if (!workbook || !features.datasetBinding) {
    return null;
  }

  void rev;
  void metaVersion;

  const unitId = workbook.getUnitId();
  const metadata = templateService.getTemplateMetadata(unitId);
  const effectiveSyntax = templateService.getPlaceholderSyntax(unitId);
  const effectiveImplicitExpand = templateService.getImplicitExpand(unitId);
  const datasets = metadata.datasets ?? [];
  const boundCells = scanWorkbookBoundCells(workbook.save(), metadata.sampleData, {
    implicitExpand: effectiveImplicitExpand,
    placeholderSyntax: features.contextualCellBinding ? effectiveSyntax : 'any',
  });

  const handleJumpToCell = (item: ISheetBoundCellInfo) => {
    try {
      const unitId = workbook.getUnitId();
      const targetSheet = workbook.getSheetBySheetId(item.sheetId);
      if (!targetSheet || targetSheet.isSheetHidden()) return;
      if (workbook.getActiveSheet()?.getSheetId() !== item.sheetId) {
        commandService.syncExecuteCommand(SetWorksheetActiveOperation.id, {
          unitId,
          subUnitId: item.sheetId,
        });
      }
      const master = resolveSelectionMasterCell(
        { row: item.row, col: item.col },
        targetSheet.getMergeData()
      );
      const selRange = master.mergeRange ?? {
        startRow: master.row,
        endRow: master.row,
        startColumn: master.col,
        endColumn: master.col,
      };
      const isMerged = Boolean(master.mergeRange);
      selectionService.setSelections(unitId, item.sheetId, [
        {
          range: selRange,
          primary: {
            actualRow: master.row,
            actualColumn: master.col,
            startRow: selRange.startRow,
            endRow: selRange.endRow,
            startColumn: selRange.startColumn,
            endColumn: selRange.endColumn,
            isMerged,
            isMergedMainCell: isMerged,
          },
          style: null,
        },
      ]);
      commandService.syncExecuteCommand(ScrollToCellOperation.id, {
        unitId,
        range: selRange,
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
          {t('yudaoSheets.leftSidebar.datasetsTab')}
        </button>
        <button
          type="button"
          className={`yudao-sheet-left-tab ${tab === 'cells' ? 'is-active' : ''}`}
          onClick={() => setTab('cells')}
        >
          {t('yudaoSheets.leftSidebar.boundCellsTab')} ({boundCells.length})
        </button>
      </div>

      {tab === 'datasets' ? (
        <div className="yudao-sheet-left-body">
          {features.sampleDataFill && (
            <button
              type="button"
              className="yudao-sheet-btn is-soft-primary"
              onClick={() => commandService.syncExecuteCommand(FillSheetSampleDatasetOperation.id)}
            >
              {t('yudaoSheets.leftSidebar.expandSampleBtn')}
            </button>
          )}

          <div
            style={{
              fontSize: 11,
              color: '#4E5565',
              background: '#F9FAFB',
              border: '1px solid #E3E5EA',
              padding: '6px 8px',
              borderRadius: 6,
              lineHeight: 1.5,
            }}
          >
            {t('yudaoSheets.leftSidebar.activeCellPrefix')}
            <strong style={{ color: '#2C53F1' }}>{activeCellLabel}</strong>
            <br />
            {t('yudaoSheets.leftSidebar.dragBindHint')}
          </div>

          {datasets.map((group) => (
            <div
              key={group.id || group.name}
              className="yudao-sheet-section"
              style={{ padding: '8px 10px' }}
            >
              <div className="yudao-sheet-section-title">
                <span>{group.name}</span>
                {group.isList && (
                  <span
                    style={{
                      fontSize: 10,
                      fontWeight: 500,
                      padding: '1px 6px',
                      borderRadius: 4,
                      background: '#EEEFF1',
                      color: '#4E5565',
                    }}
                  >
                    {t('yudaoSheets.leftSidebar.listExpandBadge')}
                  </span>
                )}
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                {group.fields.map((field) => {
                  const fieldExpr =
                    field.key.includes('.') || field.key.startsWith('#')
                      ? field.key
                      : group.id
                        ? `${group.isList ? '#' : ''}${group.id}.${field.key}`
                        : field.key;
                  return (
                    <button
                      key={field.key}
                      type="button"
                      draggable={features.fieldDrag}
                      data-sheet-field={fieldExpr}
                      className="yudao-sheet-field-btn"
                      onDragStart={(e) => {
                        if (!features.fieldDrag) return;
                        e.dataTransfer.setData('application/x-yudao-sheet-field', fieldExpr);
                        e.dataTransfer.setData(
                          'text/plain',
                          fieldExpr.startsWith('${') || fieldExpr.startsWith('#{')
                            ? fieldExpr
                            : effectiveSyntax === 'hash'
                              ? `#{${fieldExpr}}`
                              : `\${${fieldExpr}}`
                        );
                        e.dataTransfer.effectAllowed = 'copy';
                      }}
                      onClick={() =>
                        commandService.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
                          unitId: workbook.getUnitId(),
                          expression: fieldExpr,
                        })
                      }
                    >
                      <span>{field.label}</span>
                      <code className="yudao-sheet-field-key">{fieldExpr}</code>
                    </button>
                  );
                })}
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div className="yudao-sheet-left-body">
          {boundCells.length === 0 ? (
            <div style={{ fontSize: 12, color: '#7D8698', textAlign: 'center', padding: '24px 8px' }}>
              {t('yudaoSheets.leftSidebar.emptyBoundCells')}
            </div>
          ) : (
            boundCells.map((item) => {
              const isHiddenSheet = Boolean(workbook.getSheetBySheetId(item.sheetId)?.isSheetHidden());
              return (
                <div
                  key={`${item.sheetId}_${item.row}_${item.col}`}
                  className="yudao-sheet-section"
                  style={{
                    padding: '8px 10px',
                    cursor: isHiddenSheet ? 'not-allowed' : 'pointer',
                    opacity: isHiddenSheet ? 0.72 : 1,
                    background: '#FFFFFF',
                  }}
                  onClick={() => handleJumpToCell(item)}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <strong style={{ color: '#1B1C1F', fontSize: 12 }}>
                      {item.sheetName}!{item.cellRef}
                    </strong>
                    <span
                      style={{
                        fontSize: 10,
                        fontWeight: 500,
                        padding: '1px 6px',
                        borderRadius: 999,
                        background:
                          item.kind === 'list' || item.kind === 'crossTab' ? '#F3F5FF' : '#EEEFF1',
                        color:
                          item.kind === 'list' || item.kind === 'crossTab' ? '#2C53F1' : '#4E5565',
                      }}
                    >
                      {isHiddenSheet ? `${t('yudaoSheets.leftSidebar.hiddenSheetBadge')} · ` : ''}
                      {item.kind === 'crossTab'
                        ? t('yudaoSheets.leftSidebar.kindCrossTab')
                        : item.kind === 'list'
                          ? t('yudaoSheets.leftSidebar.kindList')
                          : t('yudaoSheets.leftSidebar.kindScalar')}
                    </span>
                  </div>
                  <code style={{ fontSize: 11, color: '#7D8698', wordBreak: 'break-all' }}>
                    {item.rawText}
                  </code>
                </div>
              );
            })
          )}
        </div>
      )}
    </div>
  );
};
