import {
  computeBaseDashboard,
  computeBaseGanttTasks,
  computeBasePivotView,
  type IBaseDashboardWidgetResult,
  queryBaseTableView,
  renderBasePivotChartSvg,
} from '../engine/base-query-engine';
import type { IBaseDashboard, IBaseTable, IBaseUnitData, IBaseView } from '../types/base-data';

export type BasePrintRenderMode = 'auto' | 'grid' | 'pivot' | 'gantt' | 'dashboard';

export interface IBasePrintOptions {
  tableId?: string;
  viewId?: string;
  dashboardId?: string;
  mode?: BasePrintRenderMode;
  orientation?: 'portrait' | 'landscape';
  pageSize?: 'A4' | 'Letter';
  title?: string;
  includeSummary?: boolean;
  rowsPerPage?: number;
}

export interface IBasePdfExportOptions extends IBasePrintOptions {
  author?: string;
}

function escapeHtml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function resolveRenderTarget(
  unit: IBaseUnitData,
  options?: IBasePrintOptions
): {
  mode: Exclude<BasePrintRenderMode, 'auto'>;
  table?: IBaseTable;
  view?: IBaseView;
  dashboard?: IBaseDashboard;
} {
  if (
    options?.mode === 'dashboard' ||
    options?.dashboardId ||
    (!options?.mode && !options?.tableId && !options?.viewId && unit.workspaceMode === 'dashboard')
  ) {
    const dash =
      (options?.dashboardId
        ? (unit.dashboards ?? []).find((d) => d.id === options.dashboardId)
        : undefined) ??
      (unit.activeDashboardId
        ? (unit.dashboards ?? []).find((d) => d.id === unit.activeDashboardId)
        : undefined) ??
      unit.dashboards?.[0];
    return { mode: 'dashboard', dashboard: dash };
  }

  const tableId = options?.tableId || unit.activeTableId || unit.tableOrder[0];
  const table = unit.tables[tableId] ?? unit.tables[unit.tableOrder[0]];
  const viewId =
    options?.viewId ||
    (tableId === unit.activeTableId ? unit.activeViewId : undefined) ||
    table?.activeViewId ||
    table?.viewOrder[0];
  const view =
    (viewId && table?.views[viewId]) ||
    (table ? table.views[table.viewOrder[0]] : undefined);

  if (options?.mode && options.mode !== 'auto') {
    return { mode: options.mode, table, view };
  }

  if (view?.type === 'pivot') {
    return { mode: 'pivot', table, view };
  }
  if (view?.type === 'gantt' || view?.type === 'timeline') {
    return { mode: 'gantt', table, view };
  }
  return { mode: 'grid', table, view };
}

function chunkArray<T>(items: T[], size: number): T[][] {
  if (items.length === 0) return [[]];
  const step = Math.max(1, Math.floor(size));
  const chunks: T[][] = [];
  for (let i = 0; i < items.length; i += step) {
    chunks.push(items.slice(i, i + step));
  }
  return chunks;
}

function renderDashboardWidgetSvgForPrint(item: IBaseDashboardWidgetResult): string {
  if (item.chartSvg) return item.chartSvg;
  const series = item.series.slice(0, 8);
  if (series.length === 0) return '';

  const width = 420;
  const height = 170;
  const maxVal = Math.max(1, ...series.map((s) => Math.max(0, s.value)));

  if (item.type === 'line') {
    const pts = series.map((s, idx) => {
      const x = series.length <= 1 ? width / 2 : 34 + (idx / (series.length - 1)) * (width - 68);
      const y = 136 - (Math.max(0, s.value) / maxVal) * 104;
      return { x, y, s };
    });
    const d = pts
      .map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`)
      .join(' ');
    const color = series[0]?.color ?? '#2563eb';
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="print-chart-svg">
      <line x1="20" y1="136" x2="${width - 16}" y2="136" stroke="#cbd5e1" stroke-width="1" />
      <path d="${d}" fill="none" stroke="${color}" stroke-width="2.2" />
      ${pts
        .map(
          (p) =>
            `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="3.5" fill="#ffffff" stroke="${color}" stroke-width="2" />` +
            `<text x="${p.x.toFixed(1)}" y="${(p.y - 7).toFixed(1)}" text-anchor="middle" font-size="9.5" fill="#334155">${escapeHtml(p.s.value.toLocaleString('en-US'))}</text>` +
            `<text x="${p.x.toFixed(1)}" y="152" text-anchor="middle" font-size="9.5" fill="#64748b">${escapeHtml(p.s.label.slice(0, 7))}</text>`
        )
        .join('')}
    </svg>`;
  }

  // Bar / Pie / Doughnut / Funnel / Scatter represented cleanly as crisp vector bars for print
  const slot = (width - 36) / series.length;
  const barW = Math.min(34, Math.max(12, slot * 0.58));
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="print-chart-svg">
    <line x1="18" y1="138" x2="${width - 14}" y2="138" stroke="#cbd5e1" stroke-width="1" />
    ${series
      .map((s, idx) => {
        const bh = Math.max(4, (Math.max(0, s.value) / maxVal) * 106);
        const bx = 22 + idx * slot + (slot - barW) / 2;
        const by = 138 - bh;
        return `<g>
          <rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="3" fill="${s.color}" />
          <text x="${(bx + barW / 2).toFixed(1)}" y="${(by - 5).toFixed(1)}" text-anchor="middle" font-size="9.5" fill="#334155">${escapeHtml(s.value.toLocaleString('en-US'))}</text>
          <text x="${(bx + barW / 2).toFixed(1)}" y="154" text-anchor="middle" font-size="9.5" fill="#64748b">${escapeHtml(s.label.slice(0, 6))}</text>
        </g>`;
      })
      .join('')}
  </svg>`;
}

/**
 * Generates clean, paginated A4/Letter Print HTML for the active or specified
 * Grid View, Pivot View, Gantt View, or 12-Column Dashboard with repeating `<thead>` headers,
 * summary `<tfoot>`, and vector SVG charts.
 */
export function exportBasePrintHtml(
  unit: IBaseUnitData,
  options?: IBasePrintOptions
): string {
  const orientation = options?.orientation ?? 'landscape';
  const pageSize = options?.pageSize ?? 'A4';
  const includeSummary = options?.includeSummary !== false;
  const resolved = resolveRenderTarget(unit, options);

  const baseStyles = `
    * { box-sizing: border-box; }
    @page { size: ${pageSize} ${orientation}; margin: 12mm; }
    body {
      margin: 0;
      padding: 16px;
      font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
      font-size: 11.5px;
      color: #0f172a;
      background: #ffffff;
    }
    .base-print-page {
      page-break-after: always;
      break-after: page;
      margin-bottom: 24px;
    }
    .base-print-page:last-child {
      page-break-after: auto;
      break-after: auto;
      margin-bottom: 0;
    }
    .base-print-header {
      display: flex;
      justify-content: space-between;
      align-items: baseline;
      border-bottom: 2px solid #1e293b;
      padding-bottom: 8px;
      margin-bottom: 12px;
    }
    .base-print-title { font-size: 16px; font-weight: 700; margin: 0; }
    .base-print-meta { font-size: 11px; color: #64748b; }
    table.base-print-table {
      width: 100%;
      border-collapse: collapse;
      table-layout: auto;
    }
    thead { display: table-header-group; }
    tfoot { display: table-footer-group; }
    tr { break-inside: avoid; page-break-inside: avoid; }
    th, td {
      border: 1px solid #cbd5e1;
      padding: 6px 8px;
      text-align: left;
      vertical-align: middle;
    }
    th {
      background: #f1f5f9;
      font-weight: 600;
      color: #1e293b;
    }
    tfoot td {
      background: #f8fafc;
      font-weight: 600;
      color: #0f172a;
    }
    .base-print-footer {
      margin-top: 10px;
      text-align: right;
      font-size: 10.5px;
      color: #64748b;
    }
    .base-print-chart-box {
      border: 1px solid #e2e8f0;
      border-radius: 8px;
      padding: 12px;
      margin-bottom: 14px;
    }
    .base-print-dashboard-grid {
      display: grid;
      grid-template-columns: repeat(12, minmax(0, 1fr));
      gap: 12px;
    }
    .base-print-widget {
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      padding: 10px 12px;
      break-inside: avoid;
    }
    .base-print-kpi {
      font-size: 22px;
      font-weight: 700;
      color: #2563eb;
      margin: 8px 0 4px;
    }
    .print-chart-svg, .univer-bases-pivot-svg {
      width: 100%;
      max-height: 220px;
      display: block;
    }
  `;

  if (resolved.mode === 'dashboard') {
    const dash = resolved.dashboard;
    const docTitle = options?.title || `${unit.name} - ${dash?.name ?? '数据仪表盘'}`;
    const results = computeBaseDashboard(unit, dash);

    const cardsHtml = results
      .map((item) => {
        const span = item.layout.columnSpan;
        let inner = '';
        if (item.type === 'kpi' || item.type === 'formulaShape') {
          inner = `<div class="base-print-kpi">${escapeHtml(item.formattedTotal)}</div>
            <div class="base-print-meta">${
              item.formulaExpression
                ? `聚合公式: ${escapeHtml(item.formulaExpression)}`
                : `有效记录: ${item.recordCount} 条`
            }</div>`;
        } else if (item.type === 'text') {
          inner = `<div class="base-print-text">${item.renderedHtml ?? ''}</div>`;
        } else if (item.type === 'tableFilter') {
          inner = `<div class="base-print-meta">全局筛选值: <strong>${escapeHtml(
            item.selectedFilterValue || '全部'
          )}</strong> (匹配 ${item.recordCount} 条)</div>`;
        } else {
          inner = renderDashboardWidgetSvgForPrint(item);
        }

        return `<div class="base-print-widget" style="grid-column: span ${span};">
          <div style="font-weight:600;margin-bottom:6px;">${escapeHtml(item.title)}</div>
          ${inner}
        </div>`;
      })
      .join('');

    return `<!DOCTYPE html>
<html lang="zh-CN">
<head><meta charset="utf-8" /><title>${escapeHtml(docTitle)}</title><style>${baseStyles}</style></head>
<body>
  <section class="base-print-page" data-print-mode="dashboard">
    <header class="base-print-header">
      <h1 class="base-print-title">${escapeHtml(docTitle)}</h1>
      <span class="base-print-meta">组件数: ${results.length}</span>
    </header>
    <div class="base-print-dashboard-grid">${cardsHtml}</div>
    <footer class="base-print-footer">Page 1 / 1</footer>
  </section>
</body>
</html>`;
  }

  if (!resolved.table) {
    return `<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8" /><style>${baseStyles}</style></head><body><p>暂无可打印数据表</p></body></html>`;
  }

  if (resolved.mode === 'pivot') {
    const pivot = computeBasePivotView(unit, resolved.table, resolved.view);
    const docTitle =
      options?.title || `${unit.name} · ${resolved.table.name} (${resolved.view?.name ?? '透视视图'})`;
    const chartSvg =
      pivot.config.displayMode !== 'table'
        ? `<div class="base-print-chart-box">${renderBasePivotChartSvg(pivot, pivot.config.chartType)}</div>`
        : '';

    const rowDimTitle =
      pivot.rowFields.map((f) => f.name).join(' / ') || '行维度';
    const colThs = pivot.columnHeaders
      .map((ch) => `<th>${escapeHtml(ch.label)}</th>`)
      .join('');
    const totalTh = pivot.config.showGrandTotals !== false ? '<th>行总计</th>' : '';

    const bodyTrs = pivot.rowHeaders
      .map((rh, rIdx) => {
        const tds = pivot.columnHeaders
          .map((_, cIdx) => {
            const cell = pivot.matrix[rIdx]?.[cIdx];
            return `<td style="text-align:right;">${escapeHtml(cell?.formattedPrimaryValue ?? '0')}</td>`;
          })
          .join('');
        const rowTotTd =
          pivot.config.showGrandTotals !== false
            ? `<td style="text-align:right;font-weight:600;">${escapeHtml(
                pivot.rowTotals[rIdx]?.formattedPrimaryValue ?? '0'
              )}</td>`
            : '';
        return `<tr><td><strong>${escapeHtml(rh.label)}</strong></td>${tds}${rowTotTd}</tr>`;
      })
      .join('');

    const tfootHtml =
      pivot.config.showGrandTotals !== false
        ? `<tfoot><tr><td>列总计</td>${pivot.columnTotals
            .map(
              (ct) => `<td style="text-align:right;">${escapeHtml(ct.formattedPrimaryValue)}</td>`
            )
            .join('')}<td style="text-align:right;">${escapeHtml(
            pivot.grandTotal.formattedPrimaryValue
          )}</td></tr></tfoot>`
        : '';

    return `<!DOCTYPE html>
<html lang="zh-CN">
<head><meta charset="utf-8" /><title>${escapeHtml(docTitle)}</title><style>${baseStyles}</style></head>
<body>
  <section class="base-print-page" data-print-mode="pivot">
    <header class="base-print-header">
      <h1 class="base-print-title">${escapeHtml(docTitle)}</h1>
      <span class="base-print-meta">样本记录数: ${pivot.totalRecordCount} 条</span>
    </header>
    ${chartSvg}
    <table class="base-print-table">
      <thead><tr><th>${escapeHtml(rowDimTitle)}</th>${colThs}${totalTh}</tr></thead>
      <tbody>${bodyTrs}</tbody>
      ${tfootHtml}
    </table>
    <footer class="base-print-footer">Page 1 / 1</footer>
  </section>
</body>
</html>`;
  }

  if (resolved.mode === 'gantt') {
    const gantt = computeBaseGanttTasks(unit, resolved.table.id, resolved.view?.id);
    const docTitle =
      options?.title || `${unit.name} · ${resolved.table.name} (${resolved.view?.name ?? '甘特图'})`;

    const svgWidth = 680;
    const rowH = 26;
    const svgHeight = Math.max(80, gantt.tasks.length * rowH + 34);
    const leftLabelW = 190;
    const dayW = (svgWidth - leftLabelW - 20) / Math.max(1, gantt.totalDays);

    const ganttBarsSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${svgWidth} ${svgHeight}" class="print-chart-svg">
      <rect x="0" y="0" width="${svgWidth}" height="24" fill="#f1f5f9" />
      <text x="8" y="16" font-size="10.5" font-weight="600" fill="#334155">任务名称</text>
      <text x="${leftLabelW + 4}" y="16" font-size="10" fill="#64748b">${escapeHtml(gantt.rangeStartDate)} ~ ${escapeHtml(gantt.rangeEndDate)}</text>
      ${gantt.tasks
        .map((t, idx) => {
          const y = 28 + idx * rowH;
          const bx = leftLabelW + t.startOffsetDays * dayW;
          const bw = Math.max(6, t.durationDays * dayW);
          return `<g>
            <line x1="0" y1="${y + rowH - 2}" x2="${svgWidth}" y2="${y + rowH - 2}" stroke="#f1f5f9" />
            <text x="8" y="${y + 15}" font-size="10" fill="#0f172a">${escapeHtml(t.title.slice(0, 16))}</text>
            <rect x="${bx.toFixed(1)}" y="${y + 4}" width="${bw.toFixed(1)}" height="14" rx="3" fill="${t.color}" />
          </g>`;
        })
        .join('')}
    </svg>`;

    const trs = gantt.tasks
      .map(
        (t, i) =>
          `<tr><td>${i + 1}</td><td>${escapeHtml(t.title)}</td><td>${escapeHtml(t.startDate)}</td><td>${escapeHtml(t.endDate)}</td><td>${t.durationDays} 天</td><td>${t.progress}%</td></tr>`
      )
      .join('');

    return `<!DOCTYPE html>
<html lang="zh-CN">
<head><meta charset="utf-8" /><title>${escapeHtml(docTitle)}</title><style>${baseStyles}</style></head>
<body>
  <section class="base-print-page" data-print-mode="gantt">
    <header class="base-print-header">
      <h1 class="base-print-title">${escapeHtml(docTitle)}</h1>
      <span class="base-print-meta">排期跨度: ${escapeHtml(gantt.rangeStartDate)} 至 ${escapeHtml(gantt.rangeEndDate)}</span>
    </header>
    <div class="base-print-chart-box">${ganttBarsSvg}</div>
    <table class="base-print-table">
      <thead><tr><th>#</th><th>任务名称</th><th>开始日期</th><th>结束日期</th><th>工期</th><th>进度</th></tr></thead>
      <tbody>${trs}</tbody>
    </table>
    <footer class="base-print-footer">Page 1 / 1</footer>
  </section>
</body>
</html>`;
  }

  // Default: Grid mode (with multi-page chunking & repeating <thead>)
  const query = queryBaseTableView(unit, resolved.table.id, resolved.view?.id);
  const docTitle =
    options?.title || `${unit.name} · ${query.table.name} (${query.view.name})`;
  const rowsPerPage = options?.rowsPerPage ?? (orientation === 'landscape' ? 25 : 35);
  const pages = chunkArray(query.rows, rowsPerPage);

  const theadHtml = `<thead><tr><th style="width:42px;">#</th>${query.visibleFields
    .map((f) => `<th>${escapeHtml(f.name)}</th>`)
    .join('')}</tr></thead>`;

  const tfootHtml = includeSummary
    ? `<tfoot><tr><td>汇总</td>${query.visibleFields
        .map((f) => {
          const sv = query.summaryByField[f.id];
          return `<td>${sv !== null && sv !== undefined ? escapeHtml(String(sv)) : ''}</td>`;
        })
        .join('')}</tr></tfoot>`
    : '';

  const sectionsHtml = pages
    .map((pageRows, pageIdx) => {
      const startIndex = pageIdx * rowsPerPage;
      const tbodyRows = pageRows
        .map((row, idx) => {
          const bgStyle = row.rowColor ? ` style="background:${escapeHtml(row.rowColor)};"` : '';
          const cells = query.visibleFields
            .map((f) => `<td>${escapeHtml(row.displayValues[f.id] ?? '')}</td>`)
            .join('');
          return `<tr${bgStyle}><td>${startIndex + idx + 1}</td>${cells}</tr>`;
        })
        .join('');

      const isLast = pageIdx === pages.length - 1;
      return `<section class="base-print-page" data-print-mode="grid" data-page="${pageIdx + 1}">
        <header class="base-print-header">
          <h1 class="base-print-title">${escapeHtml(docTitle)}</h1>
          <span class="base-print-meta">共 ${query.filteredRecordCount} 条记录 · 第 ${pageIdx + 1} / ${pages.length} 页</span>
        </header>
        <table class="base-print-table">
          ${theadHtml}
          <tbody>${tbodyRows}</tbody>
          ${isLast ? tfootHtml : ''}
        </table>
        <footer class="base-print-footer">Page ${pageIdx + 1} / ${pages.length}</footer>
      </section>`;
    })
    .join('\n');

  return `<!DOCTYPE html>
<html lang="zh-CN">
<head><meta charset="utf-8" /><title>${escapeHtml(docTitle)}</title><style>${baseStyles}</style></head>
<body>
${sectionsHtml}
</body>
</html>`;
}

// ============================================================================
// Pure-TS Zero-Dependency Multi-Page Vector PDF 1.4 Binary Generator
// (with CJK UTF-16BE CIDFontType2 /UniGB-UCS2-H + Vector Grid & Bars)
// ============================================================================

function isAsciiPrintable(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code < 0x20 || code > 0x7e) return false;
  }
  return true;
}

function escapePdfAsciiLiteral(text: string): string {
  return text
    .replace(/\\/g, '\\\\')
    .replace(/\(/g, '\\(')
    .replace(/\)/g, '\\)');
}

export function encodePdfUtf16BeHex(text: string): string {
  let hex = '';
  for (let i = 0; i < text.length; i++) {
    hex += text.charCodeAt(i).toString(16).toUpperCase().padStart(4, '0');
  }
  return hex;
}

function hexColorToPdfRgb(hex?: string, fallback: [number, number, number] = [0.15, 0.39, 0.92]): string {
  if (!hex) return fallback.map((n) => n.toFixed(3)).join(' ');
  const cleaned = hex.trim().replace(/^#/, '');
  if (cleaned.length === 6) {
    const r = Number.parseInt(cleaned.slice(0, 2), 16);
    const g = Number.parseInt(cleaned.slice(2, 4), 16);
    const b = Number.parseInt(cleaned.slice(4, 6), 16);
    if (!Number.isNaN(r) && !Number.isNaN(g) && !Number.isNaN(b)) {
      return `${(r / 255).toFixed(3)} ${(g / 255).toFixed(3)} ${(b / 255).toFixed(3)}`;
    }
  }
  return fallback.map((n) => n.toFixed(3)).join(' ');
}

function truncatePdfText(text: string, maxWidthPt: number, fontSize: number): string {
  if (!text) return '';
  const clean = text.replace(/[\r\n\t]+/g, ' ').trim();
  let width = 0;
  let out = '';
  for (let i = 0; i < clean.length; i++) {
    const w = clean.charCodeAt(i) > 0x7f ? fontSize : fontSize * 0.54;
    if (width + w > maxWidthPt - fontSize) {
      return out ? `${out}..` : clean.slice(0, 1);
    }
    width += w;
    out += clean[i];
  }
  return out;
}

class PdfPageStreamBuilder {
  private readonly _ops: string[] = [];

  setFillRgb(rgb: string): void {
    this._ops.push(`${rgb} rg`);
  }

  setStrokeRgb(rgb: string): void {
    this._ops.push(`${rgb} RG`);
  }

  setLineWidth(width: number): void {
    this._ops.push(`${width.toFixed(2)} w`);
  }

  fillRect(x: number, y: number, w: number, h: number, rgb?: string): void {
    if (rgb) this.setFillRgb(rgb);
    this._ops.push(`${x.toFixed(2)} ${y.toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re f`);
  }

  strokeRect(x: number, y: number, w: number, h: number, rgb?: string): void {
    if (rgb) this.setStrokeRgb(rgb);
    this._ops.push(`${x.toFixed(2)} ${y.toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re S`);
  }

  drawLine(x1: number, y1: number, x2: number, y2: number, rgb?: string): void {
    if (rgb) this.setStrokeRgb(rgb);
    this._ops.push(`${x1.toFixed(2)} ${y1.toFixed(2)} m ${x2.toFixed(2)} ${y2.toFixed(2)} l S`);
  }

  drawText(
    rawText: string,
    x: number,
    y: number,
    fontSize: number = 9,
    rgb: string = '0.06 0.09 0.16'
  ): void {
    if (!rawText) return;
    this.setFillRgb(rgb);
    if (isAsciiPrintable(rawText)) {
      this._ops.push(
        `BT /F1 ${fontSize.toFixed(1)} Tf ${x.toFixed(2)} ${y.toFixed(2)} Td (${escapePdfAsciiLiteral(rawText)}) Tj ET`
      );
    } else {
      this._ops.push(
        `BT /F2 ${fontSize.toFixed(1)} Tf ${x.toFixed(2)} ${y.toFixed(2)} Td <${encodePdfUtf16BeHex(rawText)}> Tj ET`
      );
    }
  }

  build(): string {
    return this._ops.join('\n');
  }
}

function assemblePdf14Document(
  pageStreams: string[],
  pageWidth: number,
  pageHeight: number,
  title: string
): Uint8Array {
  const encoder = new TextEncoder();
  // Fixed object IDs:
  // 1: Catalog
  // 2: Pages
  // 3: Font /F1 (Helvetica Type1)
  // 4: Font /F2 (Type0 CJK UniGB-UCS2-H)
  // 5: CIDFontType2 DescendantFont
  // 6: FontDescriptor
  // 7: Info dictionary
  // For each page i (0..N-1):
  //   pageObjId = 8 + i * 2
  //   contentObjId = 9 + i * 2
  const pageCount = Math.max(1, pageStreams.length);
  const pageObjIds = Array.from({ length: pageCount }, (_, i) => 8 + i * 2);
  const totalObjects = 7 + pageCount * 2;

  const objects: Map<number, string> = new Map();
  objects.set(1, '<< /Type /Catalog /Pages 2 0 R >>');
  objects.set(
    2,
    `<< /Type /Pages /Kids [${pageObjIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageCount} >>`
  );
  objects.set(
    3,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'
  );
  objects.set(
    4,
    '<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UCS2-H /DescendantFonts [5 0 R] >>'
  );
  objects.set(
    5,
    '<< /Type /Font /Subtype /CIDFontType2 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 2 >> /DW 1000 /FontDescriptor 6 0 R >>'
  );
  objects.set(
    6,
    '<< /Type /FontDescriptor /FontName /STSong-Light /Flags 4 /FontBBox [0 -140 1000 860] /ItalicAngle 0 /Ascent 860 /Descent -140 /CapHeight 750 /StemV 80 >>'
  );
  objects.set(
    7,
    `<< /Title <FEFF${encodePdfUtf16BeHex(title)}> /Producer (Univer Bases Pure-TS PDF 1.4 Exporter) >>`
  );

  pageStreams.forEach((streamText, idx) => {
    const pageObjId = 8 + idx * 2;
    const contentObjId = 9 + idx * 2;
    const streamByteLen = encoder.encode(streamText).byteLength;

    objects.set(
      pageObjId,
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageWidth.toFixed(2)} ${pageHeight.toFixed(2)}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentObjId} 0 R >>`
    );
    objects.set(
      contentObjId,
      `<< /Length ${streamByteLen} >>\nstream\n${streamText}\nendstream`
    );
  });

  const chunks: Uint8Array[] = [];
  let byteOffset = 0;
  const pushStr = (s: string) => {
    const encoded = encoder.encode(s);
    chunks.push(encoded);
    byteOffset += encoded.byteLength;
  };

  // PDF 1.4 Header + binary marker comment
  pushStr('%PDF-1.4\n%\xE2\xE3\xCF\xD3\n');

  const offsets: number[] = new Array(totalObjects + 1).fill(0);
  for (let objId = 1; objId <= totalObjects; objId++) {
    offsets[objId] = byteOffset;
    const body = objects.get(objId) ?? '<< >>';
    pushStr(`${objId} 0 obj\n${body}\nendobj\n`);
  }

  const xrefOffset = byteOffset;
  let xref = `xref\n0 ${totalObjects + 1}\n0000000000 65535 f \n`;
  for (let objId = 1; objId <= totalObjects; objId++) {
    xref += `${String(offsets[objId]).padStart(10, '0')} 00000 n \n`;
  }
  pushStr(xref);
  pushStr(
    `trailer\n<< /Size ${totalObjects + 1} /Root 1 0 R /Info 7 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`
  );

  const output = new Uint8Array(byteOffset);
  let cursor = 0;
  for (const part of chunks) {
    output.set(part, cursor);
    cursor += part.byteLength;
  }
  return output;
}

function drawPdfPageChrome(
  page: PdfPageStreamBuilder,
  params: {
    pageWidth: number;
    pageHeight: number;
    margin: number;
    title: string;
    subtitle: string;
    pageIndex: number;
    totalPages: number;
  }
): { contentTopY: number; contentBottomY: number } {
  const { pageWidth, pageHeight, margin, title, subtitle, pageIndex, totalPages } = params;
  const headerTopY = pageHeight - margin;

  page.fillRect(margin, headerTopY - 30, pageWidth - margin * 2, 30, '0.95 0.97 1.00');
  page.setLineWidth(0.8);
  page.drawLine(margin, headerTopY - 30, pageWidth - margin, headerTopY - 30, '0.15 0.39 0.92');

  page.drawText(
    truncatePdfText(title, pageWidth - margin * 2 - 160, 12),
    margin + 8,
    headerTopY - 19,
    12,
    '0.06 0.09 0.16'
  );
  page.drawText(
    truncatePdfText(subtitle, 150, 8.5),
    pageWidth - margin - 148,
    headerTopY - 18,
    8.5,
    '0.39 0.45 0.55'
  );

  const footerY = margin + 8;
  page.setLineWidth(0.5);
  page.drawLine(margin, footerY + 14, pageWidth - margin, footerY + 14, '0.80 0.84 0.88');
  page.drawText(
    `Page ${pageIndex + 1} / ${totalPages}`,
    pageWidth - margin - 72,
    footerY + 3,
    8.5,
    '0.39 0.45 0.55'
  );

  return {
    contentTopY: headerTopY - 40,
    contentBottomY: footerY + 22,
  };
}

function drawVectorTablePage(params: {
  page: PdfPageStreamBuilder;
  startX: number;
  topY: number;
  usableWidth: number;
  headers: string[];
  rows: Array<{ cells: string[]; rowBgHex?: string }>;
  footerCells?: string[];
  rowHeight: number;
}): void {
  const { page, startX, topY, usableWidth, headers, rows, footerCells, rowHeight } = params;
  const colCount = Math.max(1, headers.length);
  const firstColW = Math.min(40, usableWidth * 0.08);
  const hasIndexCol = headers[0] === '#';
  const remW = hasIndexCol ? usableWidth - firstColW : usableWidth;
  const otherColW = remW / Math.max(1, hasIndexCol ? colCount - 1 : colCount);

  const getColWidth = (cIdx: number): number =>
    hasIndexCol && cIdx === 0 ? firstColW : otherColW;

  let curY = topY;

  // Repeating Table Header Row
  page.fillRect(startX, curY - rowHeight, usableWidth, rowHeight, '0.94 0.96 0.98');
  page.setLineWidth(0.5);
  page.strokeRect(startX, curY - rowHeight, usableWidth, rowHeight, '0.75 0.80 0.86');

  let colX = startX;
  headers.forEach((h, cIdx) => {
    const cw = getColWidth(cIdx);
    if (cIdx > 0) {
      page.drawLine(colX, curY, colX, curY - rowHeight, '0.80 0.84 0.88');
    }
    page.drawText(
      truncatePdfText(h, cw - 8, 8.5),
      colX + 4,
      curY - rowHeight + 6,
      8.5,
      '0.12 0.16 0.23'
    );
    colX += cw;
  });
  curY -= rowHeight;

  // Data Rows
  rows.forEach((row, rIdx) => {
    const fillRgb = row.rowBgHex
      ? hexColorToPdfRgb(row.rowBgHex, [0.96, 0.98, 1.0])
      : rIdx % 2 === 1
        ? '0.985 0.99 0.995'
        : '1.00 1.00 1.00';
    page.fillRect(startX, curY - rowHeight, usableWidth, rowHeight, fillRgb);
    page.strokeRect(startX, curY - rowHeight, usableWidth, rowHeight, '0.86 0.89 0.93');

    let cx = startX;
    row.cells.forEach((cellVal, cIdx) => {
      const cw = getColWidth(cIdx);
      if (cIdx > 0) {
        page.drawLine(cx, curY, cx, curY - rowHeight, '0.90 0.92 0.95');
      }
      page.drawText(
        truncatePdfText(cellVal, cw - 8, 8),
        cx + 4,
        curY - rowHeight + 6,
        8,
        '0.12 0.16 0.23'
      );
      cx += cw;
    });
    curY -= rowHeight;
  });

  // Optional Summary Footer Row
  if (footerCells && footerCells.length > 0) {
    page.fillRect(startX, curY - rowHeight, usableWidth, rowHeight, '0.93 0.96 0.99');
    page.strokeRect(startX, curY - rowHeight, usableWidth, rowHeight, '0.72 0.78 0.86');

    let cx = startX;
    footerCells.forEach((val, cIdx) => {
      const cw = getColWidth(cIdx);
      if (cIdx > 0) {
        page.drawLine(cx, curY, cx, curY - rowHeight, '0.80 0.84 0.88');
      }
      page.drawText(
        truncatePdfText(val, cw - 8, 8.2),
        cx + 4,
        curY - rowHeight + 6,
        8.2,
        '0.06 0.09 0.16'
      );
      cx += cw;
    });
  }
}

/**
 * Pure-TS zero-dependency PDF 1.4 binary exporter (`%PDF-1.4`...`%%EOF`) supporting:
 * - CJK UTF-16BE `CIDFontType2` `/UniGB-UCS2-H` + ASCII `/Helvetica`
 * - Multi-page pagination with repeating table headers and `Page X / Y` footers
 * - Active Grid View, Pivot cross-tab + vector bars, Gantt task bars, and Dashboard 2.0 widgets
 */
export function exportBaseToPdfBytes(
  unit: IBaseUnitData,
  options?: IBasePdfExportOptions
): Uint8Array {
  const orientation = options?.orientation ?? 'landscape';
  const isLetter = options?.pageSize === 'Letter';
  const rawShort = isLetter ? 612 : 595.28;
  const rawLong = isLetter ? 792 : 841.89;
  const pageWidth = orientation === 'landscape' ? rawLong : rawShort;
  const pageHeight = orientation === 'landscape' ? rawShort : rawLong;
  const margin = 32;
  const usableWidth = pageWidth - margin * 2;
  const rowHeight = 20;

  const resolved = resolveRenderTarget(unit, options);

  // 1. Dashboard PDF Mode (KPI cards + vector bar charts)
  if (resolved.mode === 'dashboard') {
    const dash = resolved.dashboard;
    const docTitle = options?.title || `${unit.name} - ${dash?.name ?? '数据仪表盘'}`;
    const results = computeBaseDashboard(unit, dash);
    const widgetsPerPage = options?.rowsPerPage ?? 4;
    const widgetPages = chunkArray(results, widgetsPerPage);

    const streams = widgetPages.map((pageWidgets, pageIdx) => {
      const page = new PdfPageStreamBuilder();
      const { contentTopY } = drawPdfPageChrome(page, {
        pageWidth,
        pageHeight,
        margin,
        title: docTitle,
        subtitle: `仪表盘组件 (${results.length})`,
        pageIndex: pageIdx,
        totalPages: widgetPages.length,
      });

      const cardGap = 12;
      const colW = (usableWidth - cardGap) / 2;
      const cardH = 195;

      pageWidgets.forEach((wRes, idx) => {
        const col = idx % 2;
        const row = Math.floor(idx / 2);
        const cardX = margin + col * (colW + cardGap);
        const cardTopY = contentTopY - row * (cardH + cardGap);
        const cardBotY = cardTopY - cardH;

        page.fillRect(cardX, cardBotY, colW, cardH, '0.99 0.995 1.00');
        page.setLineWidth(0.6);
        page.strokeRect(cardX, cardBotY, colW, cardH, '0.80 0.84 0.90');

        page.drawText(
          truncatePdfText(wRes.title, colW - 16, 10),
          cardX + 8,
          cardTopY - 18,
          10,
          '0.06 0.09 0.16'
        );

        if (wRes.type === 'kpi' || wRes.type === 'formulaShape') {
          page.drawText(
            truncatePdfText(wRes.formattedTotal, colW - 20, 20),
            cardX + 12,
            cardTopY - 78,
            20,
            '0.15 0.39 0.92'
          );
          const sub = wRes.formulaExpression
            ? `公式: ${wRes.formulaExpression}`
            : `有效记录数: ${wRes.recordCount}`;
          page.drawText(
            truncatePdfText(sub, colW - 20, 8.5),
            cardX + 12,
            cardTopY - 104,
            8.5,
            '0.39 0.45 0.55'
          );
        } else if (wRes.type === 'text') {
          page.drawText(
            truncatePdfText(wRes.markdownContent ?? '', colW - 20, 9),
            cardX + 12,
            cardTopY - 52,
            9,
            '0.20 0.25 0.33'
          );
        } else if (wRes.type === 'tableFilter') {
          page.drawText(
            truncatePdfText(
              `筛选条件值: ${wRes.selectedFilterValue || '全部'} (${wRes.recordCount} 条)`,
              colW - 20,
              9.5
            ),
            cardX + 12,
            cardTopY - 56,
            9.5,
            '0.15 0.39 0.92'
          );
        } else {
          // Draw vector horizontal bars for series
          const items = wRes.series.slice(0, 6);
          const maxVal = Math.max(1, ...items.map((s) => Math.max(0, s.value)));
          const labelW = 86;
          const barMaxW = colW - labelW - 64;
          items.forEach((s, sIdx) => {
            const by = cardTopY - 42 - sIdx * 22;
            const bw = Math.max(4, (Math.max(0, s.value) / maxVal) * barMaxW);
            page.drawText(
              truncatePdfText(s.label, labelW - 6, 8),
              cardX + 8,
              by + 2,
              8,
              '0.28 0.33 0.41'
            );
            page.fillRect(
              cardX + labelW,
              by,
              bw,
              11,
              hexColorToPdfRgb(s.color, [0.15, 0.39, 0.92])
            );
            page.drawText(
              String(s.value),
              cardX + labelW + bw + 5,
              by + 2,
              8,
              '0.06 0.09 0.16'
            );
          });
        }
      });

      return page.build();
    });

    return assemblePdf14Document(streams, pageWidth, pageHeight, docTitle);
  }

  if (!resolved.table) {
    const emptyPage = new PdfPageStreamBuilder();
    drawPdfPageChrome(emptyPage, {
      pageWidth,
      pageHeight,
      margin,
      title: unit.name || 'Univer Base',
      subtitle: 'Empty Base',
      pageIndex: 0,
      totalPages: 1,
    });
    return assemblePdf14Document([emptyPage.build()], pageWidth, pageHeight, unit.name || 'Base');
  }

  // 2. Pivot View PDF Mode (Vector bars + Cross-Tab Matrix with repeating headers)
  if (resolved.mode === 'pivot') {
    const pivot = computeBasePivotView(unit, resolved.table, resolved.view);
    const docTitle =
      options?.title || `${unit.name} · ${resolved.table.name} (${resolved.view?.name ?? '透视视图'})`;
    const maxCols = Math.min(8, pivot.columnHeaders.length);
    const visibleColHeaders = pivot.columnHeaders.slice(0, maxCols);
    const showTotals = pivot.config.showGrandTotals !== false;

    const headers = [
      pivot.rowFields.map((f) => f.name).join('/') || '维度',
      ...visibleColHeaders.map((ch) => ch.label),
      ...(showTotals ? ['行总计'] : []),
    ];

    const allMatrixRows = pivot.rowHeaders.map((rh, rIdx) => ({
      cells: [
        rh.label,
        ...visibleColHeaders.map(
          (_, cIdx) => pivot.matrix[rIdx]?.[cIdx]?.formattedPrimaryValue ?? '0'
        ),
        ...(showTotals ? [pivot.rowTotals[rIdx]?.formattedPrimaryValue ?? '0'] : []),
      ],
    }));

    const footerCells = showTotals
      ? [
          '列总计',
          ...visibleColHeaders.map(
            (_, cIdx) => pivot.columnTotals[cIdx]?.formattedPrimaryValue ?? '0'
          ),
          pivot.grandTotal.formattedPrimaryValue,
        ]
      : undefined;

    const chartBannerHeight = pivot.config.displayMode !== 'table' ? 115 : 0;
    const autoRowsFirstPage = Math.max(
      4,
      Math.floor((pageHeight - margin * 2 - 80 - chartBannerHeight) / rowHeight) - 2
    );
    const rowsPerPage = options?.rowsPerPage ?? autoRowsFirstPage;
    const rowPages = chunkArray(allMatrixRows, rowsPerPage);

    const streams = rowPages.map((pageRows, pageIdx) => {
      const page = new PdfPageStreamBuilder();
      const { contentTopY } = drawPdfPageChrome(page, {
        pageWidth,
        pageHeight,
        margin,
        title: docTitle,
        subtitle: `透视交叉表 (${pivot.totalRecordCount} 条)`,
        pageIndex: pageIdx,
        totalPages: rowPages.length,
      });

      let tableTopY = contentTopY;

      if (pageIdx === 0 && chartBannerHeight > 0 && pivot.rowHeaders.length > 0) {
        const boxBotY = contentTopY - chartBannerHeight + 10;
        page.fillRect(margin, boxBotY, usableWidth, chartBannerHeight - 10, '0.985 0.99 1.00');
        page.strokeRect(margin, boxBotY, usableWidth, chartBannerHeight - 10, '0.82 0.86 0.92');

        const topItems = pivot.rowHeaders.slice(0, 6);
        const maxVal = Math.max(
          1,
          ...topItems.map((_, idx) => Math.max(0, pivot.rowTotals[idx]?.primaryValue ?? 0))
        );
        const slotW = (usableWidth - 40) / topItems.length;
        const barW = Math.min(42, Math.max(14, slotW * 0.52));

        topItems.forEach((rh, idx) => {
          const val = Math.max(0, pivot.rowTotals[idx]?.primaryValue ?? 0);
          const bh = Math.max(4, (val / maxVal) * 64);
          const bx = margin + 20 + idx * slotW + (slotW - barW) / 2;
          const by = boxBotY + 20;
          page.fillRect(bx, by, barW, bh, '0.15 0.39 0.92');
          page.drawText(
            truncatePdfText(pivot.rowTotals[idx]?.formattedPrimaryValue ?? '0', slotW - 4, 7.5),
            bx,
            by + bh + 3,
            7.5,
            '0.12 0.16 0.23'
          );
          page.drawText(
            truncatePdfText(rh.label, slotW - 4, 7.5),
            bx - 2,
            boxBotY + 7,
            7.5,
            '0.39 0.45 0.55'
          );
        });

        tableTopY = boxBotY - 10;
      }

      drawVectorTablePage({
        page,
        startX: margin,
        topY: tableTopY,
        usableWidth,
        headers,
        rows: pageRows,
        footerCells: pageIdx === rowPages.length - 1 ? footerCells : undefined,
        rowHeight,
      });

      return page.build();
    });

    return assemblePdf14Document(streams, pageWidth, pageHeight, docTitle);
  }

  // 3. Gantt View PDF Mode
  if (resolved.mode === 'gantt') {
    const gantt = computeBaseGanttTasks(unit, resolved.table.id, resolved.view?.id);
    const docTitle =
      options?.title || `${unit.name} · ${resolved.table.name} (${resolved.view?.name ?? '甘特图'})`;
    const autoRows = Math.max(5, Math.floor((pageHeight - margin * 2 - 80) / rowHeight) - 1);
    const rowsPerPage = options?.rowsPerPage ?? autoRows;
    const taskPages = chunkArray(gantt.tasks, rowsPerPage);

    const streams = taskPages.map((pageTasks, pageIdx) => {
      const page = new PdfPageStreamBuilder();
      const { contentTopY } = drawPdfPageChrome(page, {
        pageWidth,
        pageHeight,
        margin,
        title: docTitle,
        subtitle: `${gantt.rangeStartDate} ~ ${gantt.rangeEndDate}`,
        pageIndex: pageIdx,
        totalPages: taskPages.length,
      });

      const leftTableW = usableWidth * 0.48;
      const timelineW = usableWidth - leftTableW;
      const timelineStartX = margin + leftTableW;

      // Header
      page.fillRect(margin, contentTopY - rowHeight, usableWidth, rowHeight, '0.94 0.96 0.98');
      page.strokeRect(margin, contentTopY - rowHeight, usableWidth, rowHeight, '0.75 0.80 0.86');
      page.drawText('任务名称', margin + 6, contentTopY - rowHeight + 6, 8.5);
      page.drawText('开始 ~ 结束', margin + leftTableW * 0.56, contentTopY - rowHeight + 6, 8.5);
      page.drawLine(timelineStartX, contentTopY, timelineStartX, contentTopY - rowHeight, '0.75 0.80 0.86');
      page.drawText(
        `排期轴 (${gantt.totalDays} 天)`,
        timelineStartX + 8,
        contentTopY - rowHeight + 6,
        8.5
      );

      let curY = contentTopY - rowHeight;
      const dayW = (timelineW - 16) / Math.max(1, gantt.totalDays);

      pageTasks.forEach((task) => {
        page.strokeRect(margin, curY - rowHeight, usableWidth, rowHeight, '0.88 0.90 0.94');
        page.drawLine(timelineStartX, curY, timelineStartX, curY - rowHeight, '0.85 0.88 0.92');
        page.drawText(
          truncatePdfText(task.title, leftTableW * 0.54, 8),
          margin + 6,
          curY - rowHeight + 6,
          8
        );
        page.drawText(
          `${task.startDate.slice(5)} ~ ${task.endDate.slice(5)}`,
          margin + leftTableW * 0.56,
          curY - rowHeight + 6,
          7.8,
          '0.39 0.45 0.55'
        );

        const barX = timelineStartX + 8 + task.startOffsetDays * dayW;
        const barW = Math.max(5, task.durationDays * dayW);
        page.fillRect(
          barX,
          curY - rowHeight + 5,
          barW,
          10,
          hexColorToPdfRgb(task.color, [0.15, 0.39, 0.92])
        );
        curY -= rowHeight;
      });

      return page.build();
    });

    return assemblePdf14Document(streams, pageWidth, pageHeight, docTitle);
  }

  // 4. Default Grid View PDF Mode (Multi-page pagination + repeating headers + summaries)
  const query = queryBaseTableView(unit, resolved.table.id, resolved.view?.id);
  const docTitle =
    options?.title || `${unit.name} · ${query.table.name} (${query.view.name})`;
  const maxCols = Math.min(orientation === 'landscape' ? 10 : 7, query.visibleFields.length);
  const pdfFields = query.visibleFields.slice(0, maxCols);

  const autoRowsPerPage = Math.max(
    4,
    Math.floor((pageHeight - margin * 2 - 80) / rowHeight) - 2
  );
  const rowsPerPage = options?.rowsPerPage ?? autoRowsPerPage;
  const pages = chunkArray(query.rows, rowsPerPage);

  const headers = ['#', ...pdfFields.map((f) => f.name)];
  const footerCells =
    options?.includeSummary !== false
      ? [
          '汇总',
          ...pdfFields.map((f) => {
            const sv = query.summaryByField[f.id];
            return sv !== null && sv !== undefined ? String(sv) : '';
          }),
        ]
      : undefined;

  const streams = pages.map((pageRows, pageIdx) => {
    const page = new PdfPageStreamBuilder();
    const { contentTopY } = drawPdfPageChrome(page, {
      pageWidth,
      pageHeight,
      margin,
      title: docTitle,
      subtitle: `记录数: ${query.filteredRecordCount}`,
      pageIndex: pageIdx,
      totalPages: pages.length,
    });

    const startIdx = pageIdx * rowsPerPage;
    const formattedRows = pageRows.map((r, idx) => ({
      rowBgHex: r.rowColor,
      cells: [
        String(startIdx + idx + 1),
        ...pdfFields.map((f) => r.displayValues[f.id] ?? ''),
      ],
    }));

    drawVectorTablePage({
      page,
      startX: margin,
      topY: contentTopY,
      usableWidth,
      headers,
      rows: formattedRows,
      footerCells: pageIdx === pages.length - 1 ? footerCells : undefined,
      rowHeight,
    });

    return page.build();
  });

  return assemblePdf14Document(streams, pageWidth, pageHeight, docTitle);
}
