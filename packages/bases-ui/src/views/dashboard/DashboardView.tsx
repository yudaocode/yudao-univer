import {
  AddBaseDashboardWidgetCommand,
  type BaseDashboardAggregation,
  type BaseDashboardChartType,
  computeBaseDashboardWidget,
  CreateBaseDashboardCommand,
  DeleteBaseDashboardWidgetCommand,
  type IBaseDashboardWidget,
  type IBaseDashboardWidgetResult,
  SetBaseWorkspaceModeCommand,
  UpdateBaseDashboardWidgetCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseCloseIcon,
  BaseFilterIcon,
  BasePlusIcon,
  BaseTrashIcon,
} from '../../icons/base-icons';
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

const SvgFunnelChart: React.FC<{ result: IBaseDashboardWidgetResult }> = ({ result }) => {
  const items = result.series.slice(0, 6);
  const maxVal = Math.max(1, ...items.map((s) => Math.max(0, s.value)));
  const width = 340;
  const height = 175;
  const stageH = Math.max(22, (height - 24) / Math.max(1, items.length));
  const cx = 132;
  const maxHalf = 108;

  return (
    <svg viewBox={`0 0 ${width} ${height}`} className="univer-bases-chart-svg">
      {items.map((item, idx) => {
        const nextVal = items[idx + 1]?.value ?? item.value * 0.68;
        const topHalf = Math.max(20, (Math.max(0, item.value) / maxVal) * maxHalf);
        const botHalf = Math.max(15, (Math.max(0, nextVal) / maxVal) * maxHalf);
        const y1 = 12 + idx * stageH;
        const y2 = y1 + stageH - 3;
        const points = `${(cx - topHalf).toFixed(1)},${y1.toFixed(1)} ${(cx + topHalf).toFixed(1)},${y1.toFixed(1)} ${(cx + botHalf).toFixed(1)},${y2.toFixed(1)} ${(cx - botHalf).toFixed(1)},${y2.toFixed(1)}`;
        return (
          <g key={item.key}>
            <polygon points={points} fill={item.color} opacity="0.92" />
            <text
              x={cx}
              y={(y1 + y2) / 2 + 4}
              textAnchor="middle"
              fontSize="10"
              fontWeight="600"
              fill="#ffffff"
            >
              {item.value.toLocaleString('en-US')}
            </text>
            <text
              x={cx + maxHalf + 12}
              y={(y1 + y2) / 2 + 4}
              fontSize="10.5"
              fill="#334155"
            >
              {item.label.slice(0, 8)} ({item.percent}%)
            </text>
          </g>
        );
      })}
    </svg>
  );
};

const SvgScatterChart: React.FC<{ result: IBaseDashboardWidgetResult }> = ({ result }) => {
  const pts = result.scatterPoints ?? [];
  const width = 340;
  const height = 175;
  const left = 34;
  const right = width - 18;
  const top = 20;
  const bottom = 146;

  const maxX = Math.max(1, ...pts.map((p) => p.x));
  const minX = Math.min(0, ...pts.map((p) => p.x));
  const maxY = Math.max(1, ...pts.map((p) => p.y));
  const minY = Math.min(0, ...pts.map((p) => p.y));

  return (
    <svg viewBox={`0 0 ${width} ${height}`} className="univer-bases-chart-svg">
      <line x1={left} y1={bottom} x2={right} y2={bottom} stroke="#cbd5e1" strokeWidth="1" />
      <line x1={left} y1={top} x2={left} y2={bottom} stroke="#cbd5e1" strokeWidth="1" />
      {pts.map((pt) => {
        const px =
          maxX === minX
            ? (left + right) / 2
            : left + 10 + ((pt.x - minX) / (maxX - minX)) * (right - left - 20);
        const py =
          maxY === minY
            ? (top + bottom) / 2
            : bottom - 8 - ((pt.y - minY) / (maxY - minY)) * (bottom - top - 16);
        return (
          <g key={pt.recordId}>
            <circle cx={px} cy={py} r="5" fill={pt.color} fillOpacity="0.82" stroke="#ffffff" strokeWidth="1.2" />
            <title>{`${pt.label}: (${pt.x}, ${pt.y})`}</title>
          </g>
        );
      })}
    </svg>
  );
};

export const DashboardView: React.FC = () => {
  const { unit, snapshot, commandService } = useActiveBaseWorkspace();
  const [addingOpen, setAddingOpen] = useState(false);
  const [newDashOpen, setNewDashOpen] = useState(false);
  const [newDashName, setNewDashName] = useState('');

  const firstTblId = snapshot?.activeTableId ?? snapshot?.tableOrder[0] ?? '';
  const [newTitle, setNewTitle] = useState('自定义分析指标');
  const [newType, setNewType] = useState<BaseDashboardChartType>('bar');
  const [newTableId, setNewTableId] = useState(firstTblId);
  const [newGroupFieldId, setNewGroupFieldId] = useState('');
  const [newValueFieldId, setNewValueFieldId] = useState('');
  const [newAgg, setNewAgg] = useState<BaseDashboardAggregation>('count');
  const [newColSpan, setNewColSpan] = useState<number>(6);
  const [newFormulaExpr, setNewFormulaExpr] = useState('SUM({立项预算})');
  const [newMarkdown, setNewMarkdown] = useState('### 关键结论\n- 核心指标实时汇总分析');
  const [newImageUrl, setNewImageUrl] = useState('');
  const [newFilterOperator, setNewFilterOperator] = useState<'is' | 'contains'>('is');

  if (!unit || !snapshot) return null;
  const unitId = unit.getUnitId();
  const dashboards = unit.getDashboards();
  const activeDashboard = unit.getActiveDashboard();
  const widgets: IBaseDashboardWidget[] = activeDashboard?.widgets ?? [];

  const targetTable = snapshot.tables[newTableId] ?? snapshot.tables[firstTblId];
  const targetFields = targetTable
    ? targetTable.fieldOrder.map((fid) => targetTable.fields[fid]).filter(Boolean)
    : [];

  return (
    <div className="univer-bases-dashboard" data-testid="bases-dashboard-view">
      <div className="univer-bases-subbar">
        <div className="univer-bases-inline-flex" style={{ flexWrap: 'wrap' }}>
          <strong style={{ fontSize: 14 }}>
            {activeDashboard?.name || '多维数据实时统计仪表盘'}
          </strong>

          {dashboards.length > 1 && (
            <div className="univer-bases-segmented" role="tablist">
              {dashboards.map((dash) => (
                <button
                  key={dash.id}
                  type="button"
                  className={`univer-bases-segmented__item ${
                    activeDashboard?.id === dash.id ? 'is-active' : ''
                  }`}
                  onClick={() =>
                    commandService.syncExecuteCommand(SetBaseWorkspaceModeCommand.id, {
                      unitId,
                      mode: 'dashboard',
                      dashboardId: dash.id,
                    })
                  }
                >
                  {dash.name}
                </button>
              ))}
            </div>
          )}

          <span className="univer-bases-muted-key" style={{ marginLeft: 6 }}>
            12 列自由网格布局 · 全局筛选器联动跨表聚合指标
          </span>
        </div>

        <div className="univer-bases-inline-flex">
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
            data-testid="bases-create-dashboard-btn"
            onClick={() => setNewDashOpen((v) => !v)}
          >
            <BasePlusIcon />
            <span>新建仪表盘</span>
          </button>

          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
            data-testid="bases-add-widget-btn"
            onClick={() => setAddingOpen((v) => !v)}
          >
            <BasePlusIcon />
            <span>新增图表 / 组件</span>
          </button>
        </div>
      </div>

      {newDashOpen && (
        <div className="univer-bases-widget-configurator" data-testid="bases-new-dashboard-box">
          <div className="univer-bases-inline-flex">
            <input
              type="text"
              className="univer-bases-input"
              placeholder="输入新仪表盘名称..."
              value={newDashName}
              onChange={(e) => setNewDashName(e.target.value)}
            />
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
              onClick={() => {
                commandService.syncExecuteCommand(CreateBaseDashboardCommand.id, {
                  unitId,
                  name: newDashName.trim() || `分析看板 ${dashboards.length + 1}`,
                  makeActive: true,
                });
                setNewDashName('');
                setNewDashOpen(false);
              }}
            >
              创建并切换
            </button>
            <button
              type="button"
              className="univer-bases-icon-btn"
              onClick={() => setNewDashOpen(false)}
            >
              <BaseCloseIcon />
            </button>
          </div>
        </div>
      )}

      {addingOpen && (
        <div className="univer-bases-widget-configurator" data-testid="bases-widget-configurator">
          <div className="univer-bases-popover__header">
            <strong>新建 12 列自由网格组件</strong>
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
              <label>组件标题</label>
              <input
                type="text"
                className="univer-bases-input"
                value={newTitle}
                onChange={(e) => setNewTitle(e.target.value)}
              />
            </div>
            <div className="univer-bases-form-row">
              <label>组件类型</label>
              <select
                className="univer-bases-select"
                data-testid="bases-widget-type-select"
                value={newType}
                onChange={(e) => {
                  const t = e.target.value as BaseDashboardChartType;
                  setNewType(t);
                  if (t === 'tableFilter') setNewColSpan(12);
                }}
              >
                <option value="kpi">核心指标卡 (KPI)</option>
                <option value="formulaShape">公式指标卡 (Formula Shape)</option>
                <option value="tableFilter">全局联动筛选器 (Table Filter)</option>
                <option value="bar">柱状图 (Bar)</option>
                <option value="line">趋势折线图 (Line)</option>
                <option value="pie">饼图 (Pie)</option>
                <option value="doughnut">环形图 (Doughnut)</option>
                <option value="funnel">漏斗图 (Funnel)</option>
                <option value="scatter">散点图 (Scatter)</option>
                <option value="pivotChart">交叉透视图表 (Pivot Chart)</option>
                <option value="text">富文本说明卡 (Markdown Text)</option>
                <option value="image">图片展示卡 (Image)</option>
              </select>
            </div>
            <div className="univer-bases-form-row">
              <label>12列网格跨度 (1~12列)</label>
              <select
                className="univer-bases-select"
                value={newColSpan}
                onChange={(e) => setNewColSpan(Number(e.target.value))}
              >
                <option value={3}>1/4 宽 (3 列)</option>
                <option value={4}>1/3 宽 (4 列)</option>
                <option value={6}>半宽 (6 列)</option>
                <option value={8}>2/3 宽 (8 列)</option>
                <option value={12}>通栏全宽 (12 列)</option>
              </select>
            </div>

            {newType !== 'text' && newType !== 'image' && (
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
            )}

            {newType === 'tableFilter' && (
              <>
                <div className="univer-bases-form-row">
                  <label>筛选字段</label>
                  <select
                    className="univer-bases-select"
                    value={newGroupFieldId}
                    onChange={(e) => setNewGroupFieldId(e.target.value)}
                  >
                    <option value="">自动选择分类字段</option>
                    {targetFields.map((f) => (
                      <option key={f.id} value={f.id}>
                        {f.name}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="univer-bases-form-row">
                  <label>匹配模式</label>
                  <select
                    className="univer-bases-select"
                    value={newFilterOperator}
                    onChange={(e) => setNewFilterOperator(e.target.value as 'is' | 'contains')}
                  >
                    <option value="is">精确等于 (is)</option>
                    <option value="contains">模糊包含 (contains)</option>
                  </select>
                </div>
              </>
            )}

            {newType === 'formulaShape' && (
              <div className="univer-bases-form-row">
                <label>聚合公式表达式</label>
                <input
                  type="text"
                  className="univer-bases-input"
                  placeholder='例如: SUM({立项预算}) 或 COUNTIF({任务状态}, "已完成")'
                  value={newFormulaExpr}
                  onChange={(e) => setNewFormulaExpr(e.target.value)}
                />
              </div>
            )}

            {newType === 'text' && (
              <div className="univer-bases-form-row">
                <label>Markdown 文本内容</label>
                <textarea
                  className="univer-bases-textarea"
                  rows={3}
                  value={newMarkdown}
                  onChange={(e) => setNewMarkdown(e.target.value)}
                />
              </div>
            )}

            {newType === 'image' && (
              <div className="univer-bases-form-row">
                <label>图片 URL 地址</label>
                <input
                  type="text"
                  className="univer-bases-input"
                  placeholder="https://example.com/banner.png"
                  value={newImageUrl}
                  onChange={(e) => setNewImageUrl(e.target.value)}
                />
              </div>
            )}

            {newType !== 'text' &&
              newType !== 'image' &&
              newType !== 'tableFilter' &&
              newType !== 'formulaShape' && (
                <>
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
                </>
              )}
          </div>
          <div className="univer-bases-popover__footer">
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
              onClick={() => {
                commandService.syncExecuteCommand(AddBaseDashboardWidgetCommand.id, {
                  unitId,
                  dashboardId: activeDashboard?.id,
                  widget: {
                    title: newTitle.trim() || '新建看板组件',
                    type: newType,
                    tableId: targetTable?.id,
                    groupByFieldId: newGroupFieldId || undefined,
                    valueFieldId: newValueFieldId || undefined,
                    aggregation: newAgg,
                    layout: {
                      column: 0,
                      row: widgets.length * 2,
                      columnSpan: newColSpan,
                      rowSpan: newType === 'tableFilter' ? 2 : 4,
                    },
                    ...(newType === 'tableFilter'
                      ? {
                          filterFieldId: newGroupFieldId || undefined,
                          filterOperator: newFilterOperator,
                          selectedFilterValue: '',
                        }
                      : {}),
                    ...(newType === 'formulaShape'
                      ? { formulaExpression: newFormulaExpr }
                      : {}),
                    ...(newType === 'text' ? { markdownContent: newMarkdown } : {}),
                    ...(newType === 'image'
                      ? { imageUrl: newImageUrl, objectFit: 'contain' }
                      : {}),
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

      <div
        className="univer-bases-dashboard__grid univer-bases-dashboard__grid-12"
        data-testid="bases-dashboard-grid-12"
      >
        {widgets.map((w, idx) => {
          const computed = computeBaseDashboardWidget(snapshot, w, {
            dashboard: activeDashboard,
            widgetIndex: idx,
          });
          const srcTblName = w.tableId ? snapshot.tables[w.tableId]?.name ?? '' : '';
          const colSpan = computed.layout.columnSpan;

          return (
            <div
              key={w.id}
              className={`univer-bases-widget-card is-${w.type}`}
              style={{
                gridColumn: `span ${colSpan}`,
              }}
              data-testid={`bases-widget-${w.id}`}
              data-col-span={colSpan}
            >
              <div className="univer-bases-widget-card__header">
                <div>
                  <h4 className="univer-bases-widget-card__title">{w.title}</h4>
                  {srcTblName && (
                    <span className="univer-bases-muted-key">数据源：{srcTblName}</span>
                  )}
                </div>
                <div className="univer-bases-inline-flex">
                  <select
                    className="univer-bases-select univer-bases-select--xs"
                    aria-label="网格列宽调整"
                    value={colSpan}
                    onChange={(e) => {
                      const nextSpan = Number(e.target.value);
                      commandService.syncExecuteCommand(UpdateBaseDashboardWidgetCommand.id, {
                        unitId,
                        dashboardId: activeDashboard?.id,
                        widgetId: w.id,
                        patch: {
                          layout: {
                            ...computed.layout,
                            columnSpan: nextSpan,
                          },
                        },
                      });
                    }}
                  >
                    <option value={3}>3列</option>
                    <option value={4}>4列</option>
                    <option value={6}>6列</option>
                    <option value={8}>8列</option>
                    <option value={12}>12列</option>
                  </select>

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
              </div>

              {w.type === 'tableFilter' ? (
                <div
                  className="univer-bases-dashboard-filter-bar"
                  data-testid={`bases-widget-filter-${w.id}`}
                >
                  <div className="univer-bases-dashboard-filter-pills">
                    <button
                      type="button"
                      className={`univer-bases-filter-pill ${
                        !computed.selectedFilterValue ? 'is-active' : ''
                      }`}
                      data-testid={`bases-filter-pill-${w.id}-all`}
                      onClick={() =>
                        commandService.syncExecuteCommand(UpdateBaseDashboardWidgetCommand.id, {
                          unitId,
                          dashboardId: activeDashboard?.id,
                          widgetId: w.id,
                          patch: { selectedFilterValue: '' },
                        })
                      }
                    >
                      <BaseFilterIcon />
                      <span>全部</span>
                    </button>

                    {(computed.filterOptions ?? []).slice(0, 12).map((opt) => {
                      const active = computed.selectedFilterValue === opt.value;
                      return (
                        <button
                          key={opt.value}
                          type="button"
                          className={`univer-bases-filter-pill ${active ? 'is-active' : ''}`}
                          data-testid={`bases-filter-pill-${w.id}-${opt.value}`}
                          onClick={() =>
                            commandService.syncExecuteCommand(
                              UpdateBaseDashboardWidgetCommand.id,
                              {
                                unitId,
                                dashboardId: activeDashboard?.id,
                                widgetId: w.id,
                                patch: {
                                  selectedFilterValue: active ? '' : opt.value,
                                },
                              }
                            )
                          }
                        >
                          {opt.color && (
                            <span
                              className="univer-bases-color-dot"
                              style={{ backgroundColor: opt.color }}
                            />
                          )}
                          <span>{opt.label}</span>
                          <span className="univer-bases-badge-count">{opt.count}</span>
                        </button>
                      );
                    })}
                  </div>

                  <input
                    type="text"
                    className="univer-bases-input univer-bases-dashboard-filter-input"
                    placeholder="输入筛选值动态联动全局图表..."
                    value={computed.selectedFilterValue ?? ''}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(UpdateBaseDashboardWidgetCommand.id, {
                        unitId,
                        dashboardId: activeDashboard?.id,
                        widgetId: w.id,
                        patch: { selectedFilterValue: e.target.value },
                      })
                    }
                  />
                </div>
              ) : w.type === 'kpi' ? (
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
              ) : w.type === 'formulaShape' ? (
                <div
                  className="univer-bases-kpi-body"
                  data-testid={`bases-widget-formula-${w.id}`}
                >
                  <div
                    className="univer-bases-kpi-value"
                    style={{ color: w.color ?? '#7c3aed' }}
                  >
                    {computed.formattedTotal}
                  </div>
                  <div className="univer-bases-kpi-sub">
                    <code>{computed.formulaExpression}</code> · 样本 {computed.recordCount} 条
                  </div>
                </div>
              ) : w.type === 'text' ? (
                <div
                  className="univer-bases-markdown-card"
                  data-testid={`bases-widget-text-${w.id}`}
                  dangerouslySetInnerHTML={{ __html: computed.renderedHtml ?? '' }}
                />
              ) : w.type === 'image' ? (
                <div
                  className="univer-bases-image-card"
                  data-testid={`bases-widget-image-${w.id}`}
                >
                  {computed.imageUrl ? (
                    <img
                      src={computed.imageUrl}
                      alt={w.title}
                      style={{ objectFit: computed.objectFit ?? 'contain' }}
                    />
                  ) : (
                    <div className="univer-bases-empty-hint">未配置图片地址</div>
                  )}
                </div>
              ) : w.type === 'pivotChart' ? (
                <div
                  className="univer-bases-pivot-svg-mount"
                  data-testid={`bases-widget-pivot-${w.id}`}
                  dangerouslySetInnerHTML={{ __html: computed.chartSvg ?? '' }}
                />
              ) : w.type === 'funnel' ? (
                <SvgFunnelChart result={computed} />
              ) : w.type === 'scatter' ? (
                <SvgScatterChart result={computed} />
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
