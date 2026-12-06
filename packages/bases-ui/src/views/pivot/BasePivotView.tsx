import {
  type BasePivotAggregation,
  type BasePivotChartType,
  type BasePivotDisplayMode,
  type BasePivotShowValuesAs,
  computeBasePivotView,
  formatBaseCellValue,
  type IBasePivotMatrixCell,
  type IBasePivotViewConfig,
  type IBaseViewQueryResult,
  normalizeBasePivotConfig,
  resolveBaseCellValue,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseCloseIcon,
  BaseExpandIcon,
  BasePivotIcon,
  BasePlusIcon,
} from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

const DISPLAY_MODES: Array<{ value: BasePivotDisplayMode; label: string }> = [
  { value: 'table', label: '表格' },
  { value: 'chart', label: '图表' },
  { value: 'chart-and-table', label: '图表+表格' },
];

const CHART_TYPES: Array<{ value: BasePivotChartType; label: string }> = [
  { value: 'column', label: '柱状图' },
  { value: 'bar', label: '条形图' },
  { value: 'line', label: '折线图' },
  { value: 'pie', label: '饼图' },
  { value: 'doughnut', label: '环形图' },
  { value: 'funnel', label: '漏斗图' },
];

const AGG_OPTIONS: Array<{ value: BasePivotAggregation; label: string }> = [
  { value: 'count', label: '计数 (COUNT)' },
  { value: 'sum', label: '求和 (SUM)' },
  { value: 'avg', label: '均值 (AVG)' },
  { value: 'min', label: '最小值 (MIN)' },
  { value: 'max', label: '最大值 (MAX)' },
];

const SHOW_AS_OPTIONS: Array<{ value: BasePivotShowValuesAs; label: string }> = [
  { value: 'normal', label: '原始数值' },
  { value: 'percentOfGrandTotal', label: '占总计百分比' },
  { value: 'percentOfRowTotal', label: '占行汇总百分比' },
  { value: 'percentOfColumnTotal', label: '占列汇总百分比' },
];

export const BasePivotView: React.FC<{
  query: IBaseViewQueryResult;
}> = ({ query }) => {
  const { unit, snapshot, commandService, selectionService, selectionState } =
    useActiveBaseWorkspace();
  const [drillDownCell, setDrillDownCell] = useState<{
    rowLabel: string;
    colLabel: string;
    cell: IBasePivotMatrixCell;
  } | null>(null);

  if (!unit || !snapshot) return null;
  const unitId = unit.getUnitId();
  const { table, view, allFields } = query;

  const currentConfig = normalizeBasePivotConfig(table, view.pivotConfig);
  const pivotResult = computeBasePivotView(snapshot, table, view, {
    queryOverrides: {
      searchQuery: selectionState.searchQuery || view.searchQuery,
    },
  });

  const updatePivotConfig = (patch: Partial<IBasePivotViewConfig>) => {
    commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
      unitId,
      tableId: table.id,
      viewId: view.id,
      patch: {
        pivotConfig: {
          ...currentConfig,
          ...patch,
        },
      },
    });
  };

  const primarySpec = currentConfig.valueSpecs[0] ?? {
    aggregation: 'count' as const,
    showValuesAs: 'normal' as const,
  };

  const primaryField = table.fields[table.primaryFieldId] ?? allFields[0];
  const rowHeaderLabel =
    pivotResult.rowFields.map((f) => f.name).join(' / ') || '全量汇总行';
  const showGrandTotals = currentConfig.showGrandTotals !== false;

  return (
    <div className="univer-bases-pivot-view" data-testid="bases-pivot-view">
      {/* Pivot Configuration Bar */}
      <div className="univer-bases-subbar univer-bases-pivot-config-bar">
        <div className="univer-bases-pivot-controls">
          <div className="univer-bases-inline-flex">
            <BasePivotIcon />
            <span className="univer-bases-subbar__label">行维度:</span>
            <select
              className="univer-bases-select univer-bases-select--xs"
              aria-label="透视行维度"
              data-testid="bases-pivot-row-field-select"
              value={currentConfig.rowFieldIds[0] ?? ''}
              onChange={(e) => {
                const nextFirst = e.target.value;
                const rest = currentConfig.rowFieldIds.slice(1).filter((id) => id !== nextFirst);
                updatePivotConfig({
                  rowFieldIds: nextFirst ? [nextFirst, ...rest] : rest,
                });
              }}
            >
              <option value="">(不分组)</option>
              {allFields.map((f) => (
                <option key={f.id} value={f.id}>
                  {f.name}
                </option>
              ))}
            </select>

            {currentConfig.rowFieldIds.length >= 1 && (
              <select
                className="univer-bases-select univer-bases-select--xs"
                aria-label="次级行维度"
                data-testid="bases-pivot-row-sub-select"
                value={currentConfig.rowFieldIds[1] ?? ''}
                onChange={(e) => {
                  const subId = e.target.value;
                  const first = currentConfig.rowFieldIds[0];
                  updatePivotConfig({
                    rowFieldIds: subId && subId !== first ? [first, subId] : [first],
                  });
                }}
              >
                <option value="">+ 二级行</option>
                {allFields
                  .filter((f) => f.id !== currentConfig.rowFieldIds[0])
                  .map((f) => (
                    <option key={f.id} value={f.id}>
                      {f.name}
                    </option>
                  ))}
              </select>
            )}
          </div>

          <div className="univer-bases-inline-flex">
            <span className="univer-bases-subbar__label">列维度:</span>
            <select
              className="univer-bases-select univer-bases-select--xs"
              aria-label="透视列维度"
              data-testid="bases-pivot-col-field-select"
              value={currentConfig.columnFieldIds[0] ?? ''}
              onChange={(e) => {
                const colId = e.target.value;
                updatePivotConfig({
                  columnFieldIds: colId ? [colId] : [],
                });
              }}
            >
              <option value="">(无列分组)</option>
              {allFields.map((f) => (
                <option key={f.id} value={f.id}>
                  {f.name}
                </option>
              ))}
            </select>
          </div>

          <div className="univer-bases-inline-flex">
            <span className="univer-bases-subbar__label">统计指标:</span>
            <select
              className="univer-bases-select univer-bases-select--xs"
              aria-label="透视统计方式"
              data-testid="bases-pivot-agg-select"
              value={primarySpec.aggregation}
              onChange={(e) => {
                const nextAgg = e.target.value as BasePivotAggregation;
                updatePivotConfig({
                  valueSpecs: [
                    {
                      ...primarySpec,
                      aggregation: nextAgg,
                      label: undefined,
                    },
                    ...currentConfig.valueSpecs.slice(1),
                  ],
                });
              }}
            >
              {AGG_OPTIONS.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>

            {primarySpec.aggregation !== 'count' && (
              <select
                className="univer-bases-select univer-bases-select--xs"
                aria-label="透视指标字段"
                data-testid="bases-pivot-val-field-select"
                value={primarySpec.fieldId ?? ''}
                onChange={(e) => {
                  updatePivotConfig({
                    valueSpecs: [
                      {
                        ...primarySpec,
                        fieldId: e.target.value || undefined,
                        label: undefined,
                      },
                      ...currentConfig.valueSpecs.slice(1),
                    ],
                  });
                }}
              >
                <option value="">选择字段...</option>
                {allFields.map((f) => (
                  <option key={f.id} value={f.id}>
                    {f.name}
                  </option>
                ))}
              </select>
            )}

            <select
              className="univer-bases-select univer-bases-select--xs"
              aria-label="值显示方式"
              data-testid="bases-pivot-show-as-select"
              value={primarySpec.showValuesAs ?? 'normal'}
              onChange={(e) => {
                updatePivotConfig({
                  valueSpecs: [
                    {
                      ...primarySpec,
                      showValuesAs: e.target.value as BasePivotShowValuesAs,
                    },
                    ...currentConfig.valueSpecs.slice(1),
                  ],
                });
              }}
            >
              {SHOW_AS_OPTIONS.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="univer-bases-inline-flex">
          {currentConfig.displayMode !== 'table' && (
            <select
              className="univer-bases-select univer-bases-select--xs"
              aria-label="透视图表类型"
              data-testid="bases-pivot-chart-type-select"
              value={currentConfig.chartType ?? 'column'}
              onChange={(e) =>
                updatePivotConfig({ chartType: e.target.value as BasePivotChartType })
              }
            >
              {CHART_TYPES.map((ct) => (
                <option key={ct.value} value={ct.value}>
                  {ct.label}
                </option>
              ))}
            </select>
          )}

          <div
            className="univer-bases-segmented"
            role="group"
            aria-label="透视展示模式"
            data-testid="bases-pivot-display-mode"
          >
            {DISPLAY_MODES.map((dm) => (
              <button
                key={dm.value}
                type="button"
                className={`univer-bases-segmented__item ${
                  currentConfig.displayMode === dm.value ? 'is-active' : ''
                }`}
                data-testid={`bases-pivot-mode-${dm.value}`}
                onClick={() => updatePivotConfig({ displayMode: dm.value })}
              >
                {dm.label}
              </button>
            ))}
          </div>

          <label className="univer-bases-checkbox-label">
            <input
              type="checkbox"
              checked={showGrandTotals}
              onChange={(e) => updatePivotConfig({ showGrandTotals: e.target.checked })}
            />
            <span>总计</span>
          </label>
        </div>
      </div>

      {/* Main Pivot Body */}
      <div className="univer-bases-pivot-body">
        {currentConfig.displayMode !== 'table' && (
          <div
            className="univer-bases-pivot-chart-card"
            data-testid="bases-pivot-chart-container"
          >
            <div className="univer-bases-pivot-chart-card__header">
              <strong>
                {pivotResult.valueSpecs[0]?.label ?? '交叉透视图表'}
              </strong>
              <span className="univer-bases-muted-key">
                总计: {pivotResult.grandTotal.formattedPrimaryValue} · 样本 {pivotResult.totalRecordCount} 条
              </span>
            </div>
            <div
              className="univer-bases-pivot-svg-mount"
              dangerouslySetInnerHTML={{ __html: pivotResult.chartSvg }}
            />
          </div>
        )}

        {currentConfig.displayMode !== 'chart' && (
          <div className="univer-bases-pivot-table-wrap">
            <table
              className="univer-bases-pivot-table"
              data-testid="bases-pivot-matrix-table"
            >
              <thead>
                <tr>
                  <th className="univer-bases-pivot__corner-th">{rowHeaderLabel}</th>
                  {pivotResult.columnHeaders.map((ch) => (
                    <th key={ch.key} className="univer-bases-pivot__col-th">
                      {ch.label}
                    </th>
                  ))}
                  {showGrandTotals && (
                    <th className="univer-bases-pivot__total-th">行总计</th>
                  )}
                </tr>
              </thead>
              <tbody>
                {pivotResult.rowHeaders.map((rh, rIdx) => (
                  <tr key={rh.key} data-testid={`bases-pivot-row-${rIdx}`}>
                    <td className="univer-bases-pivot__row-header">
                      <strong>{rh.label}</strong>
                      <span className="univer-bases-badge-count">{rh.recordCount}</span>
                    </td>
                    {pivotResult.columnHeaders.map((ch, cIdx) => {
                      const cell = pivotResult.matrix[rIdx]?.[cIdx];
                      const hasRecords = (cell?.recordCount ?? 0) > 0;
                      return (
                        <td
                          key={ch.key}
                          className={`univer-bases-pivot__cell ${hasRecords ? 'is-drillable' : ''}`}
                          data-testid={`bases-pivot-cell-${rIdx}-${cIdx}`}
                          title={
                            hasRecords
                              ? `点击下钻查看 ${cell.recordCount} 条明细记录`
                              : undefined
                          }
                          onClick={() => {
                            if (cell && cell.recordCount > 0) {
                              setDrillDownCell({
                                rowLabel: rh.label,
                                colLabel: ch.label,
                                cell,
                              });
                            }
                          }}
                        >
                          <span>{cell?.formattedPrimaryValue ?? '0'}</span>
                        </td>
                      );
                    })}
                    {showGrandTotals && (
                      <td
                        className="univer-bases-pivot__row-total is-drillable"
                        onClick={() => {
                          const rt = pivotResult.rowTotals[rIdx];
                          if (rt && rt.recordCount > 0) {
                            setDrillDownCell({
                              rowLabel: rh.label,
                              colLabel: '行总计',
                              cell: rt,
                            });
                          }
                        }}
                      >
                        {pivotResult.rowTotals[rIdx]?.formattedPrimaryValue ?? '0'}
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
              {showGrandTotals && (
                <tfoot>
                  <tr data-testid="bases-pivot-grand-total-row">
                    <td className="univer-bases-pivot__row-header">
                      <strong>列总计</strong>
                    </td>
                    {pivotResult.columnTotals.map((ct, cIdx) => (
                      <td key={cIdx} className="univer-bases-pivot__col-total">
                        {ct.formattedPrimaryValue}
                      </td>
                    ))}
                    <td className="univer-bases-pivot__grand-total">
                      {pivotResult.grandTotal.formattedPrimaryValue}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        )}

        {/* Cell Drill-Down Panel */}
        {drillDownCell && (
          <div
            className="univer-bases-pivot-drilldown"
            data-testid="bases-pivot-drilldown"
          >
            <div className="univer-bases-popover__header">
              <div className="univer-bases-inline-flex">
                <BasePlusIcon />
                <strong>
                  数据下钻明细：{drillDownCell.rowLabel} / {drillDownCell.colLabel}
                </strong>
                <span className="univer-bases-badge-count">
                  {drillDownCell.cell.recordIds.length} 条
                </span>
              </div>
              <button
                type="button"
                className="univer-bases-icon-btn"
                onClick={() => setDrillDownCell(null)}
              >
                <BaseCloseIcon />
              </button>
            </div>

            <div className="univer-bases-pivot-drilldown__list">
              {drillDownCell.cell.recordIds.map((rid) => {
                const rec = table.records[rid];
                if (!rec) return null;
                const title = primaryField
                  ? formatBaseCellValue(
                      snapshot,
                      table.id,
                      primaryField,
                      resolveBaseCellValue(snapshot, table.id, rec, primaryField)
                    )
                  : rid;
                return (
                  <div
                    key={rid}
                    className="univer-bases-pivot-drilldown__item"
                    data-testid={`bases-pivot-drilldown-item-${rid}`}
                    onClick={() => selectionService.openRecordDrawer(rid)}
                  >
                    <span>{title || rid}</span>
                    <BaseExpandIcon />
                  </div>
                );
              })}
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
