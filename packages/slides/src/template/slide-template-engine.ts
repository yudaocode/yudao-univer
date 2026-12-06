import { generateRandomId, Tools } from '@univerjs/core';
import { syncTextAndParagraphs } from '../models/slide-unit-model';
import { resolveChartPalette } from '../renderers/slide-vector-renderers';
import type {
  ISlideChartElement,
  ISlideElement,
  ISlidePage,
  ISlideSmartArtItem,
  ISlideTableCell,
  ISlideTableElement,
  ISlideUnitData,
} from '../types/slide-data';

export interface ISlideDatasetExtractionResult {
  codes: string[];
  scalarExpressions: string[];
  tableLoopCodes: string[];
  chartDatasetCodes: string[];
}

export interface ICompileSlideTemplateOptions {
  /**
   * Maximum number of expanded detail rows per slide before cloning continuation slides (`(续 2/N)`).
   * When omitted, automatically computes available rows based on `slideSize.heightPt - table.y - bottomMarginPt`
   * if `autoPaginateOverflow !== false`.
   */
  maxRowsPerSlide?: number;
  /** Bottom margin reserved when auto-calculating pagination (default `36` pt) */
  bottomMarginPt?: number;
  /** Whether to automatically paginate overflowing `#{}` tables when `maxRowsPerSlide` is omitted (default `true`) */
  autoPaginateOverflow?: boolean;
  /** Custom formatter for continuation slide title suffix, defaults to `(page, total) => \` (续 ${page}/${total})\`` */
  continuationTitleSuffix?: (pageIndexOneBased: number, totalPages: number) => string;
  /** Value rendered when a `${...}` or `#{...}` path resolves to `undefined` or `null` (default `''`) */
  missingValueFallback?: string;
}

const SCALAR_TOKEN_RE = /\$\{\s*([a-zA-Z0-9_$.#-]+)\s*\}/g;
const LOOP_TOKEN_RE = /#\{\s*([a-zA-Z0-9_$.#-]+)\s*\}/g;

export function extractSlideDatasetCodes(snapshot: ISlideUnitData): ISlideDatasetExtractionResult {
  const codeSet = new Set<string>();
  const scalarSet = new Set<string>();
  const loopSet = new Set<string>();
  const chartSet = new Set<string>();

  const scanString = (text?: string) => {
    if (!text) return;
    for (const m of text.matchAll(SCALAR_TOKEN_RE)) {
      const expr = m[1].trim();
      scalarSet.add(expr);
      const root = expr.split('.')[0];
      if (root && !root.startsWith('#')) codeSet.add(root);
    }
    for (const m of text.matchAll(LOOP_TOKEN_RE)) {
      const expr = m[1].trim();
      const root = expr.split('.')[0];
      if (root && !root.startsWith('#')) {
        codeSet.add(root);
        loopSet.add(root);
      }
    }
  };

  const scanSmartArtItems = (items: ISlideSmartArtItem[]) => {
    for (const item of items) {
      scanString(item.title);
      scanString(item.subtitle);
      if (item.children?.length) scanSmartArtItems(item.children);
    }
  };

  for (const sid of snapshot.slideOrder) {
    const slide = snapshot.slides[sid];
    if (!slide) continue;
    scanString(slide.title);
    scanString(slide.speakerNotes);

    for (const elId of slide.elementOrder) {
      const el = slide.elements[elId];
      if (!el) continue;
      const scanElement = (el: ISlideElement) => {
        if (el.datasetBinding) {
          const root = el.datasetBinding.split('.')[0];
          if (root) codeSet.add(root);
        }
        if (el.type === 'text') {
          scanString(el.text);
          for (const p of el.paragraphs ?? []) {
            for (const r of p.runs) scanString(r.text);
          }
        } else if (el.type === 'shape') {
          scanString(el.text);
        } else if (el.type === 'connector') {
          scanString(el.label);
        } else if (el.type === 'chart') {
          scanString(el.title);
          if (el.datasetCode) {
            codeSet.add(el.datasetCode);
            chartSet.add(el.datasetCode);
          }
        } else if (el.type === 'smartArt') {
          scanString(el.title);
          scanSmartArtItems(el.items);
        } else if (el.type === 'table') {
          if (el.datasetLoopCode) {
            codeSet.add(el.datasetLoopCode);
            loopSet.add(el.datasetLoopCode);
          }
          for (const row of el.cells) {
            for (const cell of row) scanString(cell.text);
          }
        } else if (el.type === 'sheetEmbed') {
          scanString(el.title);
          for (const h of el.headers) scanString(h);
          for (const row of el.rows) {
            for (const cell of row) scanString(String(cell));
          }
        } else if (el.type === 'group') {
          for (const ch of el.children ?? []) scanElement(ch);
        }
      };
      scanElement(el);
    }
  }

  return {
    codes: Array.from(codeSet),
    scalarExpressions: Array.from(scalarSet),
    tableLoopCodes: Array.from(loopSet),
    chartDatasetCodes: Array.from(chartSet),
  };
}

function lookupPath(source: unknown, pathExpr: string): unknown {
  if (source === null || source === undefined) return undefined;
  const segments = pathExpr.split('.').filter(Boolean);
  let cur: unknown = source;
  for (const seg of segments) {
    if (cur === null || cur === undefined) return undefined;
    if (Array.isArray(cur)) {
      const idx = Number(seg);
      if (Number.isInteger(idx) && idx >= 0 && idx < cur.length) {
        cur = cur[idx];
      } else if (cur.length > 0 && typeof cur[0] === 'object' && cur[0] !== null && seg in (cur[0] as Record<string, unknown>)) {
        cur = (cur[0] as Record<string, unknown>)[seg];
      } else {
        return undefined;
      }
    } else if (typeof cur === 'object') {
      cur = (cur as Record<string, unknown>)[seg];
    } else {
      return undefined;
    }
  }
  return cur;
}

function substituteScalarTokens(
  text: string,
  datasets: Record<string, unknown>,
  fallback: string,
  rowContext?: { record: Record<string, unknown>; rowIndex: number; datasetCode: string }
): string {
  if (!text) return text;
  let result = text;
  if (rowContext) {
    result = result.replace(LOOP_TOKEN_RE, (_m, rawExpr: string) => {
      const expr = rawExpr.trim();
      if (expr === '#index' || expr === 'index') return String(rowContext.rowIndex + 1);
      const prefix = `${rowContext.datasetCode}.`;
      const fieldPath = expr.startsWith(prefix) ? expr.slice(prefix.length) : expr;
      const val = lookupPath(rowContext.record, fieldPath);
      if (val === undefined || val === null) return fallback;
      return String(val);
    });
  }

  result = result.replace(SCALAR_TOKEN_RE, (_m, rawExpr: string) => {
    const expr = rawExpr.trim();
    if (rowContext && (expr === '#index' || expr === 'index')) {
      return String(rowContext.rowIndex + 1);
    }
    if (rowContext) {
      const localVal = lookupPath(rowContext.record, expr);
      if (localVal !== undefined && localVal !== null) return String(localVal);
    }
    const val = lookupPath(datasets, expr);
    if (val === undefined || val === null) return fallback;
    return String(val);
  });

  return result;
}

function applyDatasetToChart(
  chart: ISlideChartElement,
  datasets: Record<string, unknown>,
  palette: string[],
  fallback: string
): ISlideChartElement {
  const next = Tools.deepClone(chart);
  if (next.title) {
    next.title = substituteScalarTokens(next.title, datasets, fallback);
  }
  if (!next.datasetCode) return next;

  const rawRows = lookupPath(datasets, next.datasetCode);
  if (!Array.isArray(rawRows) || rawRows.length === 0) return next;
  const rows = rawRows.filter((r): r is Record<string, unknown> => Boolean(r && typeof r === 'object'));
  if (rows.length === 0) return next;

  const sampleKeys = Object.keys(rows[0]);
  const catField =
    next.categoryField && sampleKeys.includes(next.categoryField)
      ? next.categoryField
      : sampleKeys.find((k) => typeof rows[0][k] === 'string') ?? sampleKeys[0];

  next.categories = rows.map((r, idx) => String(r[catField] ?? `#${idx + 1}`));

  if (next.valueFields && next.valueFields.length > 0) {
    next.series = next.valueFields.map((vf, idx) => ({
      name: vf.name ?? vf.field,
      values: rows.map((r) => {
        const num = Number(r[vf.field]);
        return Number.isFinite(num) ? num : 0;
      }),
      color: vf.color ?? palette[idx % palette.length],
      ...(vf.seriesType ? { seriesType: vf.seriesType } : {}),
    }));
  } else {
    const numericKeys = sampleKeys.filter(
      (k) => k !== catField && typeof rows[0][k] === 'number'
    );
    if (numericKeys.length > 0) {
      next.series = numericKeys.map((field, idx) => ({
        name: next.series[idx]?.name ?? field,
        values: rows.map((r) => {
          const num = Number(r[field]);
          return Number.isFinite(num) ? num : 0;
        }),
        color: next.series[idx]?.color ?? palette[idx % palette.length],
        ...(next.series[idx]?.seriesType ? { seriesType: next.series[idx].seriesType } : {}),
      }));
    }
  }

  return next;
}

interface IExpandedTableChunks {
  tableChunks: ISlideTableElement[];
}

function expandTableWithDataset(
  table: ISlideTableElement,
  datasets: Record<string, unknown>,
  slideHeightPt: number,
  options?: ICompileSlideTemplateOptions
): IExpandedTableChunks {
  const fallback = options?.missingValueFallback ?? '';
  const baseTable = Tools.deepClone(table);

  // Detect template row with `#{code.field}` tokens
  let templateRowIdx = -1;
  let detectedLoopCode: string | null = baseTable.datasetLoopCode ?? null;

  for (let r = 0; r < baseTable.cells.length; r++) {
    const row = baseTable.cells[r];
    for (const cell of row) {
      const m = LOOP_TOKEN_RE.exec(cell.text || '');
      LOOP_TOKEN_RE.lastIndex = 0;
      if (m) {
        const root = m[1].trim().split('.')[0];
        if (root && !root.startsWith('#')) {
          templateRowIdx = r;
          detectedLoopCode = root;
          break;
        }
      }
    }
    if (templateRowIdx >= 0) break;
  }

  // If no `#{...}` token in cells, substitute `${...}` scalars and return single table
  if (templateRowIdx < 0 || !detectedLoopCode) {
    for (const row of baseTable.cells) {
      for (const cell of row) {
        cell.text = substituteScalarTokens(cell.text, datasets, fallback);
      }
    }
    return { tableChunks: [baseTable] };
  }

  const rawList = lookupPath(datasets, detectedLoopCode);
  const records: Array<Record<string, unknown>> = Array.isArray(rawList)
    ? rawList.filter((item): item is Record<string, unknown> => Boolean(item && typeof item === 'object'))
    : [];

  const headerRowsCells = baseTable.cells.slice(0, templateRowIdx).map((row) =>
    row.map((cell) => ({
      ...Tools.deepClone(cell),
      text: substituteScalarTokens(cell.text, datasets, fallback),
    }))
  );
  const headerRowHeights = baseTable.rowHeights.slice(0, templateRowIdx);
  const footerRowsCells = baseTable.cells.slice(templateRowIdx + 1).map((row) =>
    row.map((cell) => ({
      ...Tools.deepClone(cell),
      text: substituteScalarTokens(cell.text, datasets, fallback),
    }))
  );
  const footerRowHeights = baseTable.rowHeights.slice(templateRowIdx + 1);

  const templateRow = baseTable.cells[templateRowIdx];
  const templateRowH =
    baseTable.rowHeights[templateRowIdx] ??
    Math.max(28, Math.round(baseTable.height / Math.max(1, baseTable.rows)));

  const expandedDetailRows: ISlideTableCell[][] = records.map((record, rIdx) =>
    templateRow.map((tplCell) => ({
      ...Tools.deepClone(tplCell),
      text: substituteScalarTokens(tplCell.text, datasets, fallback, {
        record,
        rowIndex: rIdx,
        datasetCode: detectedLoopCode!,
      }),
    }))
  );

  // Determine pagination chunk size (`maxRowsPerSlide`)
  let maxDetailRows = expandedDetailRows.length || 1;
  if (typeof options?.maxRowsPerSlide === 'number' && options.maxRowsPerSlide > 0) {
    maxDetailRows = Math.max(1, Math.floor(options.maxRowsPerSlide));
  } else if (options?.autoPaginateOverflow !== false) {
    const bottomMargin = options?.bottomMarginPt ?? 36;
    const headerH = headerRowHeights.reduce((a, b) => a + b, 0);
    const footerH = footerRowHeights.reduce((a, b) => a + b, 0);
    const availDetailH = slideHeightPt - baseTable.y - bottomMargin - headerH - footerH;
    const autoCap = Math.max(1, Math.floor(availDetailH / templateRowH));
    if (expandedDetailRows.length > autoCap) {
      maxDetailRows = autoCap;
    }
  }

  if (expandedDetailRows.length === 0) {
    const emptyCells = [...headerRowsCells, ...footerRowsCells];
    const emptyHeights = [...headerRowHeights, ...footerRowHeights];
    return {
      tableChunks: [
        {
          ...baseTable,
          rows: emptyCells.length,
          cells: emptyCells,
          rowHeights: emptyHeights,
          height: emptyHeights.reduce((a, b) => a + b, 0),
        },
      ],
    };
  }

  const chunks: ISlideTableElement[] = [];
  for (let offset = 0; offset < expandedDetailRows.length; offset += maxDetailRows) {
    const slice = expandedDetailRows.slice(offset, offset + maxDetailRows);
    const isLastChunk = offset + maxDetailRows >= expandedDetailRows.length;
    const chunkCells = [
      ...Tools.deepClone(headerRowsCells),
      ...slice,
      ...(isLastChunk ? Tools.deepClone(footerRowsCells) : []),
    ];
    const chunkHeights = [
      ...headerRowHeights,
      ...slice.map(() => templateRowH),
      ...(isLastChunk ? footerRowHeights : []),
    ];
    chunks.push({
      ...Tools.deepClone(baseTable),
      rows: chunkCells.length,
      cells: chunkCells,
      rowHeights: chunkHeights,
      height: chunkHeights.reduce((a, b) => a + b, 0),
    });
  }

  return { tableChunks: chunks };
}

function substituteElementScalars(
  el: ISlideElement,
  datasets: Record<string, unknown>,
  palette: string[],
  fallback: string
): ISlideElement {
  if (el.type === 'text') {
    const next = Tools.deepClone(el);
    next.text = substituteScalarTokens(next.text, datasets, fallback);
    if (next.paragraphs) {
      for (const p of next.paragraphs) {
        for (const r of p.runs) {
          r.text = substituteScalarTokens(r.text, datasets, fallback);
        }
      }
      next.text = next.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('\n');
    } else {
      return syncTextAndParagraphs(next);
    }
    return next;
  }
  if (el.type === 'shape') {
    const next = Tools.deepClone(el);
    if (next.text) next.text = substituteScalarTokens(next.text, datasets, fallback);
    return next;
  }
  if (el.type === 'connector') {
    const next = Tools.deepClone(el);
    if (next.label) next.label = substituteScalarTokens(next.label, datasets, fallback);
    return next;
  }
  if (el.type === 'chart') {
    return applyDatasetToChart(el, datasets, palette, fallback);
  }
  if (el.type === 'smartArt') {
    const next = Tools.deepClone(el);
    if (next.title) next.title = substituteScalarTokens(next.title, datasets, fallback);
    const walk = (items: ISlideSmartArtItem[]) => {
      for (const item of items) {
        item.title = substituteScalarTokens(item.title, datasets, fallback);
        if (item.subtitle) item.subtitle = substituteScalarTokens(item.subtitle, datasets, fallback);
        if (item.children?.length) walk(item.children);
      }
    };
    walk(next.items);
    return next;
  }
  if (el.type === 'sheetEmbed') {
    const next = Tools.deepClone(el);
    if (next.title) next.title = substituteScalarTokens(next.title, datasets, fallback);
    next.headers = next.headers.map((h) => substituteScalarTokens(h, datasets, fallback));
    next.rows = next.rows.map((row) =>
      row.map((c) => (typeof c === 'string' ? substituteScalarTokens(c, datasets, fallback) : c))
    );
    return next;
  }
  if (el.type === 'group') {
    const next = Tools.deepClone(el);
    next.children = (next.children ?? []).map((ch) =>
      substituteElementScalars(ch, datasets, palette, fallback)
    );
    return next;
  }
  return Tools.deepClone(el);
}

/**
 * Compiles a slide presentation template with live `datasets`:
 * - Substitutes `${meta.quarter}`, `${kpi.revenue}` scalars across titles, text boxes, shapes, connectors, SmartArt, and speaker notes
 * - Populates `chart` elements bound via `datasetCode` / `categoryField` / `valueFields`
 * - Expands `#{sales.region}` detail rows inside slide tables and automatically clones continuation slides (`(续 2/3)`) on overflow!
 */
export function compileSlidesWithDataset(
  snapshot: ISlideUnitData,
  datasets: Record<string, unknown>,
  options?: ICompileSlideTemplateOptions
): ISlideUnitData {
  const result = Tools.deepClone(snapshot);
  const fallback = options?.missingValueFallback ?? '';
  const suffixFn =
    options?.continuationTitleSuffix ??
    ((pageIdx: number, total: number) => ` (续 ${pageIdx}/${total})`);
  const palette = resolveChartPalette(undefined, result.theme);

  result.name = substituteScalarTokens(result.name, datasets, fallback);

  const nextSlideOrder: string[] = [];
  const nextSlides: Record<string, ISlidePage> = {};
  const continuationMap = new Map<string, string[]>();

  for (const sid of result.slideOrder) {
    const origSlide = result.slides[sid];
    if (!origSlide) continue;

    const baseSlide: ISlidePage = Tools.deepClone(origSlide);
    baseSlide.title = substituteScalarTokens(baseSlide.title, datasets, fallback);
    if (baseSlide.speakerNotes) {
      baseSlide.speakerNotes = substituteScalarTokens(baseSlide.speakerNotes, datasets, fallback);
    }

    // Substitute non-table elements first and expand table elements
    let paginatedTableId: string | null = null;
    let paginatedChunks: ISlideTableElement[] = [];

    for (const elId of baseSlide.elementOrder) {
      const el = baseSlide.elements[elId];
      if (!el) continue;
      if (el.type === 'table') {
        const expanded = expandTableWithDataset(
          el,
          datasets,
          result.slideSize.heightPt,
          options
        );
        baseSlide.elements[elId] = expanded.tableChunks[0];
        if (expanded.tableChunks.length > 1 && !paginatedTableId) {
          paginatedTableId = elId;
          paginatedChunks = expanded.tableChunks;
        }
      } else {
        baseSlide.elements[elId] = substituteElementScalars(el, datasets, palette, fallback);
      }
    }

    nextSlides[sid] = baseSlide;
    nextSlideOrder.push(sid);

    if (paginatedTableId && paginatedChunks.length > 1) {
      const totalCont = paginatedChunks.length;
      const spawnedIds: string[] = [];

      for (let chunkIdx = 1; chunkIdx < totalCont; chunkIdx++) {
        const suffix = suffixFn(chunkIdx + 1, totalCont);
        const contSlideId = `${sid}-cont-${chunkIdx + 1}-${generateRandomId(4)}`;
        const clonedSlide: ISlidePage = Tools.deepClone(baseSlide);
        clonedSlide.id = contSlideId;
        clonedSlide.title = `${baseSlide.title}${suffix}`;

        const idRemap = new Map<string, string>();
        const newElements: Record<string, ISlideElement> = {};
        const newOrder: string[] = [];

        for (const oldElId of baseSlide.elementOrder) {
          const srcEl =
            oldElId === paginatedTableId
              ? Tools.deepClone(paginatedChunks[chunkIdx])
              : Tools.deepClone(baseSlide.elements[oldElId]);
          if (!srcEl) continue;
          const newElId = `el-${generateRandomId(6)}`;
          idRemap.set(oldElId, newElId);
          srcEl.id = newElId;

          // Append continuation suffix `(续 2/3)` onto title placeholder or top heading text
          if (
            srcEl.type === 'text' &&
            (srcEl.placeholderRole === 'title' || (srcEl.y < 80 && (srcEl.fontSize ?? 18) >= 22))
          ) {
            srcEl.text = `${srcEl.text}${suffix}`;
            delete srcEl.paragraphs;
            newElements[newElId] = syncTextAndParagraphs(srcEl);
          } else {
            newElements[newElId] = srcEl;
          }
          newOrder.push(newElId);
        }

        for (const el of Object.values(newElements)) {
          if (el.type === 'connector') {
            if (el.fromElementId && idRemap.has(el.fromElementId)) {
              el.fromElementId = idRemap.get(el.fromElementId);
            }
            if (el.toElementId && idRemap.has(el.toElementId)) {
              el.toElementId = idRemap.get(el.toElementId);
            }
          }
        }

        clonedSlide.elements = newElements;
        clonedSlide.elementOrder = newOrder;
        clonedSlide.animations = [];

        nextSlides[contSlideId] = clonedSlide;
        nextSlideOrder.push(contSlideId);
        spawnedIds.push(contSlideId);
      }

      continuationMap.set(sid, spawnedIds);
    }
  }

  result.slides = nextSlides;
  result.slideOrder = nextSlideOrder;

  // Insert continuation slide IDs into corresponding sections right after their parent slide
  for (const sec of result.sections) {
    sec.title = substituteScalarTokens(sec.title, datasets, fallback);
    const expandedSecIds: string[] = [];
    for (const sid of sec.slideIds) {
      if (nextSlides[sid]) {
        expandedSecIds.push(sid);
        const conts = continuationMap.get(sid);
        if (conts) expandedSecIds.push(...conts);
      }
    }
    sec.slideIds = expandedSecIds;
  }

  if (!result.slides[result.activeSlideId] && result.slideOrder.length > 0) {
    result.activeSlideId = result.slideOrder[0];
  }
  result.rev = (result.rev ?? 1) + 1;
  return result;
}
