import {
  AddBaseDashboardWidgetCommand,
  type BaseDashboardAggregation,
  type BaseDashboardChartType,
  computeBaseDashboardWidget,
  DeleteBaseDashboardWidgetCommand,
  type IBaseDashboardWidget,
  type IBaseDashboardWidgetResult,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import { BaseCloseIcon, BasePlusIcon, BaseTrashIcon } from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

function polarToCartesian(cx: number, cy: number, r: number, angleDeg: number) {
  const rad = ((angleDeg - 90) * Math.PI) / 180;
  return {
    x: cx + r * Math.cos(rad),
    y: cy + r * Math.sin(rad),
  };
}

function describeArcSlice(
  cx: number,
  cy: number,
  r: number,
  startAngle: number,
  endAngle: number
): string {
  const clampedEnd = endAngle - startAngle >= 359.9 ? startAngle + 359.89 : endAngle;
  const start = polarToCartesian(cx, cy, r, clampedEnd);
  const end = polarToCartesian(cx, cy, r, startAngle);
  const largeArc = clampedEnd - startAngle <= 180 ? '0' : '1';
  return `M ${cx} ${cy} L ${start.x.toFixed(2)} ${start.y.toFixed(2)} A ${r} ${r} 0 ${largeArc} 0 ${end.x.toFixed(2)} ${end.y.toFixed(2)} Z`;
}

const SvgBarChart: React.FC<{ result: IBaseDashboardWidgetResult }> = ({ result }) => {
  const items = result.series.slice(0, 8);
  const maxVal = Math.max(1, ...items.map((i) => i.value));
  const width = 340;
  const height = 175;
  const chartBottom = 142;
  const chartTop = 22;
  const barSlot = items.length > 0 ? (width - 36) / items.length : width;
  const barWidth = Math.min(34, Math.max(14, barSlot * 0.56));

  return (
    <svg viewBox={`0 0 ${width} ${height}`} className="univer-bases-chart-svg">
      <line x1="20" y1={chartBottom} x2={width - 12} y2={chartBottom} stroke="#e2e8f0" strokeWidth="1" />
      {items.map((item, idx) => {
        const ratio = Math.max(0, item.value) / maxVal;
        const barH = Math.max(4, ratio * (chartBottom - chartTop));
        const x = 24 + idx * barSlot + (barSlot - barWidth) / 2;
        const y = chartBottom - barH;
        return (
          <g key={item.key}>
            <rect x={x} y={y} width={barWidth} height={barH} rx="4" fill={item.color} />
            <text
              x={x + barWidth / 2}
              y={y - 5}
              textAnchor="middle"
              fontSize="10"
              fill="#334155"
            >
              {item.value.toLocaleString('en-US')}
            </text>
            <text
              x={x + barWidth / 2}
              y={chartBottom + 16}
              textAnchor="middle"
              fontSize="10"
              fill="#64748b"
            >
              {item.label.slice(0, 6)}
            </text>
          </g>
        );
      })}
    </svg>
  );
};

const SvgLineChart: React.FC<{ result: IBaseDashboardWidgetResult }> = ({ result }) => {
  const items = result.series.slice(0, 8);
  const maxVal = Math.max(1, ...items.map((i) => i.value));
  const width = 340;
  const height = 175;
  const bottom = 142;
  const top = 24;

  const pts = items.map((item, idx) => {
    const x =
      items.length <= 1
        ? width / 2
        : 32 + (idx / (items.length - 1)) * (width - 64);
    const y = bottom - (Math.max(0, item.value) / maxVal) * (bottom - top);
    return { x, y, item };
  });

  const linePath = pts
    .map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`)
    .join(' ');
  const areaPath =
    pts.length > 0
      ? `${linePath} L ${pts[pts.length - 1].x.toFixed(1)} ${bottom} L ${pts[0].x.toFixed(1)} ${bottom} Z`
      : '';

  const strokeColor = items[0]?.color ?? '#7c3aed';

  return (
    <svg viewBox={`0 0 ${width} ${height}`} className="univer-bases-chart-svg">
      <line x1="20" y1={bottom} x2={width - 12} y2={bottom} stroke="#e2e8f0" strokeWidth="1" />
      {areaPath && <path d={areaPath} fill={`${strokeColor}18`} />}
      {linePath && (
        <path d={linePath} fill="none" stroke={strokeColor} strokeWidth="2.2" strokeLinecap="round" />
      )}
      {pts.map((p) => (
        <g key={p.item.key}>
          <circle cx={p.x} cy={p.y} r="4" fill="#ffffff" stroke={strokeColor} strokeWidth="2" />
          <text x={p.x} y={p.y - 8} textAnchor="middle" fontSize="10" fill="#334155">
            {p.item.value.toLocaleString('en-US')}
          </text>
          <text x={p.x} y={bottom + 16} textAnchor="middle" fontSize="10" fill="#64748b">
            {p.item.label.slice(0, 6)}
          </text>
        </g>
      ))}
    </svg>
  );
};

const SvgPieOrDoughnutChart: React.FC<{
  result: IBaseDashboardWidgetResult;
  doughnut: boolean;
}> = ({ result, doughnut }) => {
  const items = result.series.filter((s) => s.value > 0);
  const sum = items.reduce((acc, s) => acc + s.value, 0);
  let angleCursor = 0;

  return (
    <div className="univer-bases-pie-layout">
      <svg viewBox="0 0 150 150" width="142" height="142" className="univer-bases-pie-svg">
        {sum <= 0 ? (
          <circle cx="75" cy="75" r="56" fill="#f1f5f9" />
        ) : (
          items.map((item) => {
            const sweep = (item.value / sum) * 360;
            const d = describeArcSlice(75, 75, 58, angleCursor, angleCursor + sweep);
            angleCursor += sweep;
            return <path key={item.key} d={d} fill={item.color} stroke="#ffffff" strokeWidth="1.5" />;
          })
        )}
        {doughnut && (
          <>
            <circle cx="75" cy="75" r="34" fill="#ffffff" />
            <text x="75" y="73" textAnchor="middle" fontSize="13" fontWeight="700" fill="#0f172a">
              {result.formattedTotal}
            </text>
            <text x="75" y="88" textAnchor="middle" fontSize="9.5" fill="#64748b">
              总计
            </text>
          </>
        )}
      </svg>

      <div className="univer-bases-pie-legend">
        {result.series.slice(0, 6).map((s) => (
          <div key={s.key} className="univer-bases-pie-legend__item">
            <span className="univer-bases-color-dot" style={{ backgroundColor: s.color }} />
            <span className="univer-bases-pie-legend__name">{s.label}</span>
            <span className="univer-bases-pie-legend__val">{s.percent}%</span>
          </div>
        ))}
      </div>
    </div>
  );
};

export const DashboardView: React.FC = () => {
  const { unit, snapshot, commandService } = useActiveBaseWorkspace();
  const [addingOpen, setAddingOpen] = useState(false);

  const firstTblId = snapshot?.activeTableId ?? snapshot?.tableOrder[0] ?? '';
  const [newTitle, setNewTitle] = useState('自定义分析指标');
  const [newType, setNewType] = useState<BaseDashboardChartType>('bar');
  const [newTableId, setNewTableId] = useState(firstTblId);
  const [newGroupFieldId, setNewGroupFieldId] = useState('');
  const [newValueFieldId, setNewValueFieldId] = useState('');
  const [newAgg, setNewAgg] = useState<BaseDashboardAggregation>('count');

  if (!unit || !snapshot) return null;
  const unitId = unit.getUnitId();
  const activeDashboard = unit.getActiveDashboard();
  const widgets: IBaseDashboardWidget[] = activeDashboard?.widgets ?? [];

  const targetTable = snapshot.tables[newTableId] ?? snapshot.tables[firstTblId];
  const targetFields = targetTable
    ? targetTable.fieldOrder.map((fid) => targetTable.fields[fid]).filter(Boolean)
    : [];

  return (
    <div className="univer-bases-dashboard" data-testid="bases-dashboard-view">
      <div className="univer-bases-subbar">
        <div>
          <strong style={{ fontSize: 14 }}>
            {activeDashboard?.name || '多维数据实时统计仪表盘'}
          </strong>
          <span className="univer-bases-muted-key" style={{ marginLeft: 10 }}>
            跨表聚合指标卡与矢量图表随底层记录实时重算
          </span>
        </div>

        <button
          type="button"
          className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
          data-testid="bases-add-widget-btn"
          onClick={() => setAddingOpen((v) => !v)}
        >
          <BasePlusIcon />
          <span>新增图表 / 指标卡</span>
        </button>
      </div>

      {addingOpen && (
        <div className="univer-bases-widget-configurator" data-testid="bases-widget-configurator">
          <div className="univer-bases-popover__header">
            <strong>新建仪表盘图表 / KPI 指标卡</strong>
            <button
              type="button"
              className="univer-bases-icon-btn"
              onClick={() => setAddingOpen(false)}
            >
              <BaseCloseIcon />
            </button>
          </div>
          <div className="univer-bases-widget-form-grid">
            <div className="univer-bases-form-row">
              <label>卡片标题</label>
              <input
                type="text"
                className="univer-bases-input"
                value={newTitle}
                onChange={(e) => setNewTitle(e.target.value)}
              />
            </div>
            <div className="univer-bases-form-row">
              <label>图表类型</label>
              <select
                className="univer-bases-select"
                value={newType}
                onChange={(e) => setNewType(e.target.value as BaseDashboardChartType)}
              >
                <option value="kpi">核心指标卡 (KPI)</option>
                <option value="bar">柱状图 (Bar)</option>
                <option value="line">趋势折线图 (Line)</option>
                <option value="pie">饼图 (Pie)</option>
                <option value="doughnut">环形图 (Doughnut)</option>
              </select>
            </div>
            <div className="univer-bases-form-row">
              <label>数据来源表</label>
              <select
                className="univer-bases-select"
                value={targetTable?.id ?? ''}
                onChange={(e) => {
                  setNewTableId(e.target.value);
                  setNewGroupFieldId('');
                  setNewValueFieldId('');
                }}
              >
                {snapshot.tableOrder.map((tid) => {
                  const t = snapshot.tables[tid];
                  return t ? (
                    <option key={tid} value={tid}>
                      {t.name}
                    </option>
                  ) : null;
                })}
              </select>
            </div>
            <div className="univer-bases-form-row">
              <label>分组维度字段</label>
              <select
                className="univer-bases-select"
                value={newGroupFieldId}
                onChange={(e) => setNewGroupFieldId(e.target.value)}
              >
                <option value="">整表汇总</option>
                {targetFields.map((f) => (
                  <option key={f.id} value={f.id}>
                    {f.name}
                  </option>
                ))}
              </select>
            </div>
            <div className="univer-bases-form-row">
              <label>统计方式</label>
              <select
                className="univer-bases-select"
                value={newAgg}
                onChange={(e) => setNewAgg(e.target.value as BaseDashboardAggregation)}
              >
                <option value="count">记录计数 (COUNT)</option>
                <option value="sum">数值求和 (SUM)</option>
                <option value="avg">平均值 (AVG)</option>
                <option value="min">最小值 (MIN)</option>
                <option value="max">最大值 (MAX)</option>
              </select>
            </div>
            {newAgg !== 'count' && (
              <div className="univer-bases-form-row">
                <label>统计数值字段</label>
                <select
                  className="univer-bases-select"
                  value={newValueFieldId}
                  onChange={(e) => setNewValueFieldId(e.target.value)}
                >
                  <option value="">请选择数值字段...</option>
                  {targetFields.map((f) => (
                    <option key={f.id} value={f.id}>
                      {f.name}
                    </option>
                  ))}
                </select>
              </div>
            )}
          </div>
          <div className="univer-bases-popover__footer">
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
              onClick={() => {
                if (!targetTable) return;
                commandService.syncExecuteCommand(AddBaseDashboardWidgetCommand.id, {
                  unitId,
                  dashboardId: activeDashboard?.id,
                  widget: {
                    title: newTitle.trim() || '新建统计图',
                    type: newType,
                    tableId: targetTable.id,
                    groupByFieldId: newGroupFieldId || undefined,
                    valueFieldId: newValueFieldId || undefined,
                    aggregation: newAgg,
                  },
                });
                setAddingOpen(false);
              }}
            >
              添加至仪表盘
            </button>
          </div>
        </div>
      )}

      <div className="univer-bases-dashboard__grid">
        {widgets.map((w) => {
          const computed = computeBaseDashboardWidget(snapshot, w);
          const srcTblName = snapshot.tables[w.tableId]?.name ?? '';
          return (
            <div
              key={w.id}
              className={`univer-bases-widget-card is-${w.type}`}
              data-testid={`bases-widget-${w.id}`}
            >
              <div className="univer-bases-widget-card__header">
                <div>
                  <h4 className="univer-bases-widget-card__title">{w.title}</h4>
                  <span className="univer-bases-muted-key">数据源：{srcTblName}</span>
                </div>
                <button
                  type="button"
                  className="univer-bases-icon-btn"
                  title="移除组件"
                  onClick={() => {
                    commandService.syncExecuteCommand(DeleteBaseDashboardWidgetCommand.id, {
                      unitId,
                      dashboardId: activeDashboard?.id,
                      widgetId: w.id,
                    });
                  }}
                >
                  <BaseTrashIcon />
                </button>
              </div>

              {w.type === 'kpi' ? (
                <div className="univer-bases-kpi-body">
                  <div
                    className="univer-bases-kpi-value"
                    style={{ color: w.color ?? '#2563eb' }}
                  >
                    {computed.formattedTotal}
                  </div>
                  <div className="univer-bases-kpi-sub">
                    {w.subtitle || `基于 ${computed.recordCount} 条有效记录实时计算`}
                  </div>
                </div>
              ) : w.type === 'bar' ? (
                <SvgBarChart result={computed} />
              ) : w.type === 'line' ? (
                <SvgLineChart result={computed} />
              ) : (
                <SvgPieOrDoughnutChart
                  result={computed}
                  doughnut={w.type === 'doughnut'}
                />
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
};
