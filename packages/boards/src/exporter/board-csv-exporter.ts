import { generateRandomId } from '@univerjs/core';
import type {
  BoardStickyColor,
  IBoardElement,
  IBoardFrameElement,
  IBoardStickyElement,
  IBoardUnitData,
} from '../types/board-data';

export interface IImportCsvStickiesOptions {
  originX?: number;
  originY?: number;
  frameTitle?: string;
  columns?: number;
}

const STICKY_COLORS_CYCLE: BoardStickyColor[] = [
  'yellow',
  'blue',
  'green',
  'pink',
  'purple',
  'orange',
  'mint',
  'gray',
];

function escapeCsvCell(value: string | number | undefined | null): string {
  const str = String(value ?? '');
  if (/[",\r\n]/.test(str)) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

/**
 * RFC-4180 compliant CSV parser handling quoted multi-line fields and escaped `""`.
 */
export function parseRfc4180Csv(csvText: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  const src = csvText.replace(/^\uFEFF/, '');
  for (let i = 0; i < src.length; i += 1) {
    const ch = src[i];
    if (inQuotes) {
      if (ch === '"') {
        if (src[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\r') {
      if (src[i + 1] === '\n') i += 1;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  return rows.filter((r) => r.some((cell) => cell.trim() !== ''));
}

/**
 * Exports sticky notes, inline tables, and ER/UML entity cards from the board to RFC-4180 `.csv`.
 */
export function exportBoardToCsv(snapshot: IBoardUnitData): string {
  const header = ['id', 'type', 'frame', 'text', 'color', 'author', 'votes', 'tags_or_details'];
  const lines: string[] = [header.map(escapeCsvCell).join(',')];

  const orderedIds = snapshot.elementOrder.length
    ? snapshot.elementOrder
    : Object.keys(snapshot.elements);

  for (const id of orderedIds) {
    const el = snapshot.elements[id];
    if (!el || el.hidden) continue;

    const frameTitle =
      el.frameId && snapshot.elements[el.frameId]?.type === 'frame'
        ? (snapshot.elements[el.frameId] as IBoardFrameElement).title
        : '';

    if (el.type === 'sticky') {
      lines.push(
        [
          el.id,
          'sticky',
          frameTitle,
          el.text,
          el.color,
          el.author ?? '',
          el.votes.length,
          (el.tags ?? []).join(';'),
        ]
          .map(escapeCsvCell)
          .join(',')
      );
    } else if (el.type === 'entityCard') {
      const details = el.fields
        .map((f) => `${f.pk ? 'PK ' : f.fk ? 'FK ' : ''}${f.name}:${f.type}`)
        .join('; ');
      lines.push(
        [el.id, `entityCard:${el.cardKind}`, frameTitle, el.title, el.headerColor ?? '', '', 0, details]
          .map(escapeCsvCell)
          .join(',')
      );
    } else if (el.type === 'table') {
      for (let r = 0; r < el.rows.length; r += 1) {
        const rowSummary = el.headers
          .map((h, cIdx) => `${h}=${el.rows[r]?.[cIdx] ?? ''}`)
          .join('; ');
        lines.push(
          [
            `${el.id}#r${r + 1}`,
            'tableRow',
            frameTitle,
            el.title ?? 'Table',
            '',
            '',
            0,
            rowSummary,
          ]
            .map(escapeCsvCell)
            .join(',')
        );
      }
    }
  }

  return lines.join('\r\n');
}

/**
 * Imports `.csv` rows as organized sticky notes arranged inside an enclosing presentation `Frame`.
 */
export function importCsvToBoardStickies(
  csvText: string,
  options?: IImportCsvStickiesOptions
): IBoardElement[] {
  const rows = parseRfc4180Csv(csvText);
  if (rows.length === 0) return [];

  const firstLower = rows[0].map((c) => c.trim().toLowerCase());
  const hasHeader = firstLower.some((c) =>
    ['text', 'title', 'content', 'sticky', '内容', '标题', '想法'].includes(c)
  );

  const dataRows = hasHeader ? rows.slice(1) : rows;
  if (dataRows.length === 0) return [];

  const textCol = hasHeader
    ? Math.max(
        0,
        firstLower.findIndex((c) =>
          ['text', 'title', 'content', '内容', '标题', '想法'].includes(c)
        )
      )
    : 0;
  const colorCol = hasHeader
    ? firstLower.findIndex((c) => ['color', '颜色'].includes(c))
    : -1;
  const authorCol = hasHeader
    ? firstLower.findIndex((c) => ['author', 'owner', '负责人', '作者'].includes(c))
    : -1;
  const votesCol = hasHeader
    ? firstLower.findIndex((c) => ['votes', '票数', '投票'].includes(c))
    : -1;
  const tagsCol = hasHeader
    ? firstLower.findIndex((c) => ['tags', 'tags_or_details', '标签', '备注'].includes(c))
    : -1;

  const originX = options?.originX ?? 100;
  const originY = options?.originY ?? 100;
  const cols = Math.max(1, options?.columns ?? 4);
  const STICKY_W = 176;
  const STICKY_H = 148;
  const GAP_X = 24;
  const GAP_Y = 24;
  const PAD_X = 32;
  const PAD_TOP = 54;
  const PAD_BOTTOM = 32;

  const frameId = `frame-csv-${generateRandomId(5)}`;
  const stickies: IBoardStickyElement[] = [];

  dataRows.forEach((r, idx) => {
    const col = idx % cols;
    const rowIdx = Math.floor(idx / cols);
    const primaryText =
      (r[textCol] ?? '').trim() || r.filter(Boolean).join(' · ').trim() || `条目 ${idx + 1}`;
    const rawColor = colorCol >= 0 ? (r[colorCol] ?? '').trim().toLowerCase() : '';
    const color: BoardStickyColor | string = rawColor || STICKY_COLORS_CYCLE[idx % STICKY_COLORS_CYCLE.length];
    const author = authorCol >= 0 ? (r[authorCol] ?? '').trim() : undefined;
    const voteNum = votesCol >= 0 ? Math.max(0, parseInt(r[votesCol] ?? '0', 10) || 0) : 0;
    const votes = Array.from({ length: Math.min(50, voteNum) }, (_, vIdx) => `csv-voter-${vIdx + 1}`);
    const tags =
      tagsCol >= 0 && r[tagsCol]?.trim()
        ? r[tagsCol]
            .split(/[;|]/)
            .map((t) => t.trim())
            .filter(Boolean)
        : undefined;

    stickies.push({
      id: `sticky-csv-${generateRandomId(5)}`,
      type: 'sticky',
      text: primaryText,
      color,
      ...(author ? { author } : {}),
      votes,
      ...(tags && tags.length > 0 ? { tags } : {}),
      x: originX + PAD_X + col * (STICKY_W + GAP_X),
      y: originY + PAD_TOP + rowIdx * (STICKY_H + GAP_Y),
      width: STICKY_W,
      height: STICKY_H,
      frameId,
    });
  });

  const usedCols = Math.min(cols, stickies.length);
  const usedRows = Math.ceil(stickies.length / cols);
  const frame: IBoardFrameElement = {
    id: frameId,
    type: 'frame',
    title: options?.frameTitle ?? `CSV 导入便签看板 (${stickies.length})`,
    x: originX,
    y: originY,
    width: PAD_X * 2 + usedCols * STICKY_W + Math.max(0, usedCols - 1) * GAP_X,
    height: PAD_TOP + PAD_BOTTOM + usedRows * STICKY_H + Math.max(0, usedRows - 1) * GAP_Y,
    backgroundColor: '#FFFFFF',
    borderColor: '#93C5FD',
  };

  return [frame, ...stickies];
}
