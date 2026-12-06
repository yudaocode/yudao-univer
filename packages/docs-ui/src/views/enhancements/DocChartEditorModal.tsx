import {
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  type DocEmbeddedChartType,
  type IDocChartSeries,
  type IDocEmbeddedChart,
  InsertDocChartCommand,
  listLiveDocCharts,
  renderDocChartSvg,
  UNIVER_DOC_CHART_PALETTE,
  UpdateDocChartCommand,
} from '@yudaocode/univer-docs';
import React, { useMemo, useState } from 'react';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';

export const CHART_TYPE_OPTIONS: ReadonlyArray<{ value: DocEmbeddedChartType; label: string }> = [
  { value: 'column', label: '柱状图 (Column)' },
  { value: 'bar', label: '分组条形图 (Bar)' },
  { value: 'horizontalBar', label: '横向条形图 (H-Bar)' },
  { value: 'stackedColumn', label: '堆积柱状图 (Stacked Column)' },
  { value: 'stackedBar', label: '堆积条形图 (Stacked Bar)' },
  { value: 'line', label: '折线图 (Line)' },
  { value: 'area', label: '面积图 (Area)' },
  { value: 'stackedArea', label: '堆积面积图 (Stacked Area)' },
  { value: 'combo', label: '组合图 (Combo Bar + Line)' },
  { value: 'pie', label: '饼图 (Pie)' },
  { value: 'doughnut', label: '环形图 (Doughnut)' },
  { value: 'rose', label: '南丁格尔玫瑰图 (Rose)' },
  { value: 'scatter', label: '散点图 (Scatter)' },
  { value: 'bubble', label: '气泡图 (Bubble)' },
  { value: 'radar', label: '雷达图 (Radar)' },
  { value: 'funnel', label: '漏斗图 (Funnel)' },
  { value: 'waterfall', label: '瀑布图 (Waterfall)' },
  { value: 'treemap', label: '矩形树图 (Treemap)' },
  { value: 'sunburst', label: '旭日图 (Sunburst)' },
  { value: 'histogram', label: '直方分布图 (Histogram)' },
  { value: 'boxplot', label: '箱线图 (Boxplot)' },
  { value: 'pareto', label: '帕累托图 (Pareto)' },
  { value: 'candlestick', label: 'K线蜡烛图 (Candlestick)' },
  { value: 'sankey', label: '桑基流向图 (Sankey)' },
  { value: 'heatmap', label: '热力矩阵图 (Heatmap)' },
  { value: 'gauge', label: '仪表盘图 (Gauge)' },
];

const SERIES_COLOR_PRESETS = [
  '#2C53F1',
  '#059669',
  '#D97706',
  '#DC2626',
  '#7C3AED',
  '#0EA5E9',
  '#475569',
];

export const DocChartEditorModal: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const featureService = useDependency(IDocsUIFeatureService);

  const editingChartId = useObservable(
    featureService.editingChartId$,
    featureService.getEditingChartId()
  );
  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    false,
    [instanceService]
  );

  const [syncedKey, setSyncedKey] = useState<string | null>(null);
  const [title, setTitle] = useState('季度经营指标趋势');
  const [chartType, setChartType] = useState<DocEmbeddedChartType>('column');
  const [categories, setCategories] = useState<string[]>(['Q1', 'Q2', 'Q3', 'Q4']);
  const [series, setSeries] = useState<IDocChartSeries[]>([
    { name: '营收', values: [180, 240, 310, 390], color: '#2C53F1' },
  ]);
  const [width, setWidth] = useState(380);
  const [height, setHeight] = useState(230);

  const activeSyncKey = editingChartId && unit ? `${unit.getUnitId()}:${editingChartId}` : null;
  if (activeSyncKey && syncedKey !== activeSyncKey && unit) {
    setSyncedKey(activeSyncKey);
    if (editingChartId === '__new__') {
      setTitle('季度经营指标趋势');
      setChartType('column');
      setCategories(['Q1', 'Q2', 'Q3', 'Q4']);
      setSeries([
        { name: '实际完成', values: [180, 240, 310, 390], color: '#2C53F1' },
        { name: '目标值', values: [160, 220, 290, 360], color: '#059669' },
      ]);
      setWidth(380);
      setHeight(230);
    } else {
      const existing = listLiveDocCharts(unit.getSnapshot()).find((c) => c.id === editingChartId);
      if (existing) {
        setTitle(existing.title || '');
        setChartType(existing.chartType || 'column');
        setCategories(existing.categories?.length ? [...existing.categories] : ['Q1', 'Q2', 'Q3']);
        setSeries(
          existing.series?.length
            ? existing.series.map((s, idx) => ({
                name: s.name,
                values: [...s.values],
                color: s.color || UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length],
              }))
            : [{ name: '数据系列', values: [100, 160, 220], color: '#2C53F1' }]
        );
        setWidth(existing.width ?? 360);
        setHeight(existing.height ?? 220);
      }
    }
  } else if (!activeSyncKey && syncedKey !== null) {
    setSyncedKey(null);
  }

  const previewSpec: IDocEmbeddedChart = useMemo(
    () => ({
      title,
      chartType,
      categories,
      series,
      width,
      height,
    }),
    [title, chartType, categories, series, width, height]
  );

  const previewSvg = useMemo(() => renderDocChartSvg(previewSpec), [previewSpec]);

  if (!editingChartId || !unit) return null;

  const handleCategoryChange = (cIdx: number, nextCat: string) => {
    setCategories((prev) => prev.map((c, idx) => (idx === cIdx ? nextCat : c)));
  };

  const handleAddCategory = () => {
    const nextIdx = categories.length + 1;
    setCategories((prev) => [...prev, `类别 ${nextIdx}`]);
    setSeries((prev) => prev.map((s) => ({ ...s, values: [...s.values, 100] })));
  };

  const handleRemoveCategory = (cIdx: number) => {
    if (categories.length <= 1) return;
    setCategories((prev) => prev.filter((_, idx) => idx !== cIdx));
    setSeries((prev) =>
      prev.map((s) => ({ ...s, values: s.values.filter((_, idx) => idx !== cIdx) }))
    );
  };

  const handleAddSeries = () => {
    const nextIdx = series.length;
    setSeries((prev) => [
      ...prev,
      {
        name: `系列 ${nextIdx + 1}`,
        values: categories.map(() => 120),
        color: SERIES_COLOR_PRESETS[nextIdx % SERIES_COLOR_PRESETS.length],
      },
    ]);
  };

  const handleRemoveSeries = (sIdx: number) => {
    if (series.length <= 1) return;
    setSeries((prev) => prev.filter((_, idx) => idx !== sIdx));
  };

  const handleSave = () => {
    const unitId = unit.getUnitId();
    if (editingChartId === '__new__') {
      commandService.syncExecuteCommand(InsertDocChartCommand.id, {
        unitId,
        spec: previewSpec,
      });
    } else {
      commandService.syncExecuteCommand(UpdateDocChartCommand.id, {
        unitId,
        id: editingChartId,
        patch: previewSpec,
      });
    }
    featureService.closeChartEditor();
  };

  return (
    <div
      className="yudao-doc-modal-backdrop"
      data-testid="yudao-chart-editor-modal"
      onClick={() => featureService.closeChartEditor()}
    >
      <div
        className="yudao-doc-modal-card"
        style={{ width: 'min(920px, 94vw)', height: 'min(640px, 88vh)' }}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="yudao-doc-modal-header">
          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <span style={{ fontSize: 13.5, fontWeight: 600, color: '#1b1c1f' }}>
              {editingChartId === '__new__' ? '插入内嵌数据图表' : '编辑图表数据与样式'}
            </span>
            <span
              style={{
                fontSize: 10.5,
                padding: '1px 7px',
                borderRadius: 999,
                background: '#f3f5ff',
                color: '#2c53f1',
                fontWeight: 500,
              }}
            >
              Word OOXML c:chartSpace 原生兼容
            </span>
          </div>
          <div style={{ display: 'flex', gap: 6 }}>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => featureService.closeChartEditor()}
            >
              取消
            </button>
            <button
              type="button"
              data-testid="yudao-chart-editor-save"
              className="yudao-doc-mini-btn is-primary"
              onClick={handleSave}
            >
              保存图表
            </button>
          </div>
        </div>

        <div
          style={{
            flex: 1,
            display: 'grid',
            gridTemplateColumns: '1fr 1.15fr',
            gap: 14,
            padding: 16,
            overflow: 'auto',
          }}
        >
          {/* Left: Live SVG Preview + Chart Config */}
          <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
            <div
              style={{
                border: '1px solid #e3e5ea',
                borderRadius: 8,
                background: '#f9fafb',
                padding: 10,
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                minHeight: 230,
                overflow: 'hidden',
              }}
              dangerouslySetInnerHTML={{ __html: previewSvg }}
            />

            <label className="yudao-doc-field-row">
              <span>图表标题</span>
              <input
                type="text"
                data-testid="yudao-chart-title-input"
                value={title}
                onChange={(e) => setTitle(e.target.value)}
                placeholder="输入图表标题"
              />
            </label>

            <label className="yudao-doc-field-row">
              <span>图表类型</span>
              <select
                data-testid="yudao-chart-type-select"
                value={chartType}
                onChange={(e) => setChartType(e.target.value as DocEmbeddedChartType)}
              >
                {CHART_TYPE_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </label>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
              <label className="yudao-doc-field-row">
                <span>宽度 (pt)</span>
                <input
                  type="number"
                  min={180}
                  max={520}
                  value={width}
                  onChange={(e) => setWidth(Math.max(180, Number(e.target.value) || 360))}
                />
              </label>
              <label className="yudao-doc-field-row">
                <span>高度 (pt)</span>
                <input
                  type="number"
                  min={130}
                  max={400}
                  value={height}
                  onChange={(e) => setHeight(Math.max(130, Number(e.target.value) || 220))}
                />
              </label>
            </div>
          </div>

          {/* Right: Editable Categories & Series Data Grid */}
          <div style={{ display: 'flex', flexDirection: 'column', gap: 10, overflow: 'auto' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: 12, fontWeight: 600, color: '#1b1c1f' }}>
                分类与数据系列网格
              </span>
              <div style={{ display: 'flex', gap: 6 }}>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={handleAddCategory}
                >
                  + 添加分类行
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn is-soft-primary"
                  onClick={handleAddSeries}
                >
                  + 添加系列列
                </button>
              </div>
            </div>

            <div style={{ overflowX: 'auto', border: '1px solid #e3e5ea', borderRadius: 8 }}>
              <table
                style={{
                  width: '100%',
                  borderCollapse: 'collapse',
                  fontSize: 11.5,
                }}
              >
                <thead>
                  <tr style={{ background: '#f9fafb', borderBottom: '1px solid #e3e5ea' }}>
                    <th style={{ padding: '6px 8px', textAlign: 'left', color: '#4e5565' }}>
                      分类名称
                    </th>
                    {series.map((s, sIdx) => (
                      <th key={sIdx} style={{ padding: '6px 8px', minWidth: 124 }}>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                          <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
                            <input
                              type="text"
                              value={s.name}
                              onChange={(e) =>
                                setSeries((prev) =>
                                  prev.map((item, idx) =>
                                    idx === sIdx ? { ...item, name: e.target.value } : item
                                  )
                                )
                              }
                              style={{
                                flex: 1,
                                minWidth: 60,
                                fontSize: 11,
                                padding: '2px 5px',
                                border: '1px solid #e3e5ea',
                                borderRadius: 4,
                              }}
                            />
                            {series.length > 1 && (
                              <button
                                type="button"
                                className="yudao-doc-mini-btn is-danger"
                                style={{ padding: '1px 5px', fontSize: 10 }}
                                onClick={() => handleRemoveSeries(sIdx)}
                              >
                                x
                              </button>
                            )}
                          </div>
                          <div style={{ display: 'flex', gap: 3 }}>
                            {SERIES_COLOR_PRESETS.map((hex) => (
                              <button
                                key={hex}
                                type="button"
                                onClick={() =>
                                  setSeries((prev) =>
                                    prev.map((item, idx) =>
                                      idx === sIdx ? { ...item, color: hex } : item
                                    )
                                  )
                                }
                                style={{
                                  width: 13,
                                  height: 13,
                                  borderRadius: 3,
                                  padding: 0,
                                  cursor: 'pointer',
                                  background: hex,
                                  border:
                                    (s.color || '').toUpperCase() === hex
                                      ? '2px solid #1b1c1f'
                                      : '1px solid rgba(0,0,0,0.12)',
                                }}
                                title={hex}
                              />
                            ))}
                          </div>
                        </div>
                      </th>
                    ))}
                    <th style={{ width: 32 }} />
                  </tr>
                </thead>
                <tbody>
                  {categories.map((cat, cIdx) => (
                    <tr key={cIdx} style={{ borderBottom: '1px solid #eeeff1' }}>
                      <td style={{ padding: '5px 8px' }}>
                        <input
                          type="text"
                          value={cat}
                          onChange={(e) => handleCategoryChange(cIdx, e.target.value)}
                          style={{
                            width: '100%',
                            boxSizing: 'border-box',
                            fontSize: 11.5,
                            padding: '3px 6px',
                            border: '1px solid #e3e5ea',
                            borderRadius: 4,
                          }}
                        />
                      </td>
                      {series.map((s, sIdx) => (
                        <td key={sIdx} style={{ padding: '5px 8px' }}>
                          <input
                            type="number"
                            value={s.values[cIdx] ?? 0}
                            onChange={(e) => {
                              const val = Number(e.target.value);
                              setSeries((prev) =>
                                prev.map((item, idx) => {
                                  if (idx !== sIdx) return item;
                                  const nextVals = [...item.values];
                                  nextVals[cIdx] = Number.isFinite(val) ? val : 0;
                                  return { ...item, values: nextVals };
                                })
                              );
                            }}
                            style={{
                              width: '100%',
                              boxSizing: 'border-box',
                              fontSize: 11.5,
                              padding: '3px 6px',
                              border: '1px solid #e3e5ea',
                              borderRadius: 4,
                            }}
                          />
                        </td>
                      ))}
                      <td style={{ padding: '5px 6px', textAlign: 'center' }}>
                        {categories.length > 1 && (
                          <button
                            type="button"
                            className="yudao-doc-mini-btn is-danger"
                            style={{ padding: '1px 5px', fontSize: 10 }}
                            onClick={() => handleRemoveCategory(cIdx)}
                          >
                            -
                          </button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
