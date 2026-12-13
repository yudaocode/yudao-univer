import type { LocaleType } from '@univerjs/core';

export const UNIVER_PDF_SCHEMA = 'univer-pdf-unit' as const;
export const UNIVER_PDF_SCHEMA_VERSION = 1 as const;
export const PDF_UNIT_SCHEMA = UNIVER_PDF_SCHEMA;
export const PDF_UNIT_SCHEMA_VERSION = UNIVER_PDF_SCHEMA_VERSION;

/** 1 PostScript point = 1/72 inch; 1 inch = 25.4 mm; 1 pt = 12,700 EMU */
export const PT_PER_MM = 72 / 25.4;
export const EMU_PER_PT = 12700;

export function mmToPt(mm: number): number {
  return Math.round(mm * PT_PER_MM * 100) / 100;
}

export function ptToMm(pt: number): number {
  return Math.round((pt / PT_PER_MM) * 100) / 100;
}

export function ptToEmu(pt: number): number {
  return Math.round(pt * EMU_PER_PT);
}

export function emuToPt(emu: number): number {
  return Math.round((emu / EMU_PER_PT) * 10000) / 10000;
}

export const PdfObjectType = {
  TEXT: 'text',
  PARAGRAPH: 'paragraph',
  LIST: 'list',
  TABLE: 'table',
  IMAGE: 'image',
  DIVIDER: 'divider',
  ANNOTATION: 'annotation',
} as const;

export type PdfObjectType = (typeof PdfObjectType)[keyof typeof PdfObjectType];

export type PdfDisplayUnit = 'pt' | 'mm';

export type PdfColorSpaceType = 'rgb' | 'cmyk';

export interface IPdfjsAssetsConfig {
  workerSrc?: string;
  cMapUrl?: string;
  cMapPacked?: boolean;
  standardFontDataUrl?: string;
  disableWorker?: boolean;
}

export const PdfListKind = {
  UNORDERED: 'unordered',
  ORDERED: 'ordered',
  BULLET: 'bullet',
  CHECK: 'check',
} as const;

export type PdfListKind = (typeof PdfListKind)[keyof typeof PdfListKind];

export const PdfListPresetId = {
  UNORDERED_DISC: 'unordered-disc',
  UNORDERED_CIRCLE: 'unordered-circle',
  UNORDERED_SQUARE: 'unordered-square',
  UNORDERED_DIAMOND: 'unordered-diamond',
  UNORDERED_CHECK: 'unordered-check',
  UNORDERED_ARROW: 'unordered-arrow',
  UNORDERED_DASH: 'unordered-dash',
  ORDERED_DECIMAL_DOT: 'ordered-decimal-dot',
  ORDERED_DECIMAL_PAREN: 'ordered-decimal-paren',
  ORDERED_MULTILEVEL: 'ordered-multilevel',
  ORDERED_ALPHA: 'ordered-alpha',
  ORDERED_NUMBER_ALPHA: 'ordered-number-alpha',
  ORDERED_DECIMAL_ZERO: 'ordered-decimal-zero',
  ORDERED_UPPER_ALPHA: 'ordered-upper-alpha',
  ORDERED_LOWER_ALPHA: 'ordered-lower-alpha',
  ORDERED_UPPER_ROMAN: 'ordered-upper-roman',
  ORDERED_LOWER_ROMAN: 'ordered-lower-roman',
  BULLET_DISC: 'bullet-disc',
  BULLET_CIRCLE: 'bullet-circle',
  BULLET_SQUARE: 'bullet-square',
  BULLET_DASH: 'bullet-dash',
  BULLET_ARROW: 'bullet-arrow',
  BULLET_CHECK: 'bullet-check',
  DECIMAL: 'decimal',
  UPPER_ALPHA: 'upper-alpha',
  LOWER_ALPHA: 'lower-alpha',
  UPPER_ROMAN: 'upper-roman',
  LOWER_ROMAN: 'lower-roman',
  CHECKLIST: 'checklist',
  bulletDisc: 'bulletDisc',
  bulletCircle: 'bulletCircle',
  bulletSquare: 'bulletSquare',
  bulletDash: 'bulletDash',
  bulletArrow: 'bulletArrow',
  bulletCheck: 'bulletCheck',
  numberedDecimal: 'numberedDecimal',
  numberedDecimalParen: 'numberedDecimalParen',
  numberedUpperAlpha: 'numberedUpperAlpha',
  numberedLowerAlpha: 'numberedLowerAlpha',
  numberedUpperRoman: 'numberedUpperRoman',
  numberedLowerRoman: 'numberedLowerRoman',
} as const;

export type PdfListPresetId = (typeof PdfListPresetId)[keyof typeof PdfListPresetId];

export interface IPdfListPresetSpec {
  id: PdfListPresetId;
  category: 'bullet' | 'ordered';
  sampleMarker: string;
  labelZh: string;
  labelEn: string;
  aliases: readonly string[];
}

export const PDF_LIST_PRESET_SPECS: readonly IPdfListPresetSpec[] = [
  {
    id: PdfListPresetId.bulletDisc,
    category: 'bullet',
    sampleMarker: '\u2022',
    labelZh: '\u2022 实心圆点 (bulletDisc)',
    labelEn: '\u2022 Disc Bullet',
    aliases: ['unordered-disc', 'bullet-disc', 'bulletDisc'],
  },
  {
    id: PdfListPresetId.bulletCircle,
    category: 'bullet',
    sampleMarker: '\u25E6',
    labelZh: '\u25E6 空心圆圈 (bulletCircle)',
    labelEn: '\u25E6 Circle Bullet',
    aliases: ['unordered-circle', 'bullet-circle', 'bulletCircle'],
  },
  {
    id: PdfListPresetId.bulletSquare,
    category: 'bullet',
    sampleMarker: '\u25AA',
    labelZh: '\u25AA 实心方点 (bulletSquare)',
    labelEn: '\u25AA Square Bullet',
    aliases: ['unordered-square', 'bullet-square', 'bulletSquare'],
  },
  {
    id: PdfListPresetId.bulletDash,
    category: 'bullet',
    sampleMarker: '\u2013',
    labelZh: '\u2013 短横线符号 (bulletDash)',
    labelEn: '\u2013 Dash Bullet',
    aliases: ['unordered-dash', 'bullet-dash', 'bulletDash'],
  },
  {
    id: PdfListPresetId.bulletArrow,
    category: 'bullet',
    sampleMarker: '\u25B8',
    labelZh: '\u25B8 三角箭头 (bulletArrow)',
    labelEn: '\u25B8 Arrow Bullet',
    aliases: ['unordered-arrow', 'bullet-arrow', 'bulletArrow'],
  },
  {
    id: PdfListPresetId.bulletCheck,
    category: 'bullet',
    sampleMarker: '\u2713',
    labelZh: '\u2713 对勾标记 (bulletCheck)',
    labelEn: '\u2713 Check Mark',
    aliases: ['unordered-check', 'bullet-check', 'bulletCheck'],
  },
  {
    id: PdfListPresetId.numberedDecimal,
    category: 'ordered',
    sampleMarker: '1.',
    labelZh: '1. 阿拉伯数字点号 (numberedDecimal)',
    labelEn: '1. Decimal Numbering',
    aliases: ['ordered-decimal-dot', 'decimal', 'numberedDecimal'],
  },
  {
    id: PdfListPresetId.numberedDecimalParen,
    category: 'ordered',
    sampleMarker: '1)',
    labelZh: '1) 阿拉伯数字右括号 (numberedDecimalParen)',
    labelEn: '1) Decimal Parenthesis',
    aliases: ['ordered-decimal-paren', 'numberedDecimalParen'],
  },
  {
    id: PdfListPresetId.numberedUpperAlpha,
    category: 'ordered',
    sampleMarker: 'A.',
    labelZh: 'A. 大写英文字母 (numberedUpperAlpha)',
    labelEn: 'A. Uppercase Alpha',
    aliases: ['upper-alpha', 'ordered-upper-alpha', 'numberedUpperAlpha'],
  },
  {
    id: PdfListPresetId.numberedLowerAlpha,
    category: 'ordered',
    sampleMarker: 'a.',
    labelZh: 'a. 小写英文字母 (numberedLowerAlpha)',
    labelEn: 'a. Lowercase Alpha',
    aliases: ['lower-alpha', 'ordered-alpha', 'ordered-lower-alpha', 'numberedLowerAlpha'],
  },
  {
    id: PdfListPresetId.numberedUpperRoman,
    category: 'ordered',
    sampleMarker: 'I.',
    labelZh: 'I. 大写罗马数字 (numberedUpperRoman)',
    labelEn: 'I. Uppercase Roman',
    aliases: ['upper-roman', 'ordered-upper-roman', 'numberedUpperRoman'],
  },
  {
    id: PdfListPresetId.numberedLowerRoman,
    category: 'ordered',
    sampleMarker: 'i.',
    labelZh: 'i. 小写罗马数字 (numberedLowerRoman)',
    labelEn: 'i. Lowercase Roman',
    aliases: ['lower-roman', 'ordered-lower-roman', 'numberedLowerRoman'],
  },
] as const;

export function isPdfListPresetOrdered(preset?: string | null): boolean {
  if (!preset) return false;
  return (
    preset.startsWith('ordered-') ||
    preset.startsWith('numbered') ||
    preset === 'decimal' ||
    preset === 'upper-alpha' ||
    preset === 'lower-alpha' ||
    preset === 'upper-roman' ||
    preset === 'lower-roman'
  );
}

export function isPdfListPresetChecklist(preset?: string | null): boolean {
  return preset === 'checklist';
}

export function resolveCanonicalPdfListPresetId(
  preset?: string | null,
  listType?: 'bullet' | 'ordered' | 'check' | 'unordered'
): PdfListPresetId {
  if (preset) {
    for (const spec of PDF_LIST_PRESET_SPECS) {
      if (spec.id === preset || spec.aliases.includes(preset)) {
        return spec.id;
      }
    }
    if (
      preset === 'checklist' ||
      preset === 'unordered-diamond' ||
      preset === 'ordered-decimal-zero' ||
      preset === 'ordered-number-alpha' ||
      preset === 'ordered-multilevel'
    ) {
      return preset as PdfListPresetId;
    }
  }
  if (listType === 'ordered') return PdfListPresetId.numberedDecimal;
  if (listType === 'check') return PdfListPresetId.CHECKLIST;
  return PdfListPresetId.bulletDisc;
}

function toListAlphaLabel(n: number, upper: boolean): string {
  let rem = Math.max(1, Math.floor(n));
  let out = '';
  while (rem > 0) {
    const mod = (rem - 1) % 26;
    out = String.fromCharCode((upper ? 65 : 97) + mod) + out;
    rem = Math.floor((rem - 1) / 26);
  }
  return out;
}

function toListRomanLabel(n: number, upper: boolean): string {
  const table: ReadonlyArray<readonly [number, string]> = [
    [1000, 'M'],
    [900, 'CM'],
    [500, 'D'],
    [400, 'CD'],
    [100, 'C'],
    [90, 'XC'],
    [50, 'L'],
    [40, 'XL'],
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I'],
  ];
  let rem = Math.max(1, Math.min(3999, Math.floor(n)));
  let res = '';
  for (const [val, sym] of table) {
    while (rem >= val) {
      res += sym;
      rem -= val;
    }
  }
  return upper ? res : res.toLowerCase();
}

export interface IPdfFormattedListItemRow {
  index: number;
  level: number;
  ordinal: number;
  marker: string;
  indentSpaces: string;
  text: string;
  checked?: boolean;
  formattedLine: string;
}

/**
 * Formats all list items into marker + indent level descriptors so live canvas preview (`ListElementView`)
 * and `%PDF-` vector export (`pdf-exporter.ts`) match 1:1 across all 12+ `PdfListPresetId` presets.
 */
export function formatPdfListItemRows(
  list: {
    items: readonly string[];
    listType?: 'bullet' | 'ordered' | 'check' | 'unordered';
    presetId?: PdfListPresetId | string;
    listPreset?: PdfListPresetId | string;
    startNumber?: number;
    itemLevels?: readonly number[];
    itemChecked?: readonly boolean[];
  },
  options?: {
    startIndexOffset?: number;
    itemsOverride?: readonly string[];
  }
): IPdfFormattedListItemRow[] {
  const startOffset = Math.max(0, Math.floor(options?.startIndexOffset ?? 0));
  const chunkItems = options?.itemsOverride ?? list.items ?? [];
  const baseStartNum = Math.max(1, Math.floor(list.startNumber ?? 1));
  const itemLevels = list.itemLevels ?? [];
  const itemChecked = list.itemChecked ?? [];
  const rawPreset = (list.listPreset ?? list.presetId) as string | undefined;

  const levelCounters = new Array<number>(9).fill(0);
  for (let preIdx = 0; preIdx < startOffset; preIdx++) {
    const preLvl = Math.max(0, Math.min(8, Math.floor(itemLevels[preIdx] ?? 0)));
    if (preLvl === 0 && levelCounters[0] === 0) {
      levelCounters[0] = baseStartNum;
    } else {
      levelCounters[preLvl] += 1;
    }
    for (let deeper = preLvl + 1; deeper < 9; deeper++) {
      levelCounters[deeper] = 0;
    }
  }

  return chunkItems.map((rawItem, localIdx) => {
    const globalIdx = startOffset + localIdx;
    const lvl = Math.max(0, Math.min(8, Math.floor(itemLevels[globalIdx] ?? 0)));
    if (lvl === 0 && levelCounters[0] === 0) {
      levelCounters[0] = baseStartNum;
    } else {
      levelCounters[lvl] = (levelCounters[lvl] || 0) + 1;
    }
    for (let deeper = lvl + 1; deeper < 9; deeper++) {
      levelCounters[deeper] = 0;
    }
    const ord = lvl === 0 ? levelCounters[0] : Math.max(1, levelCounters[lvl]);
    const indentSpaces = lvl > 0 ? '   '.repeat(lvl) : '';

    let itemText = String(rawItem ?? '');
    let taskChecked: boolean | undefined =
      typeof itemChecked[globalIdx] === 'boolean' ? itemChecked[globalIdx] : undefined;
    if (itemText.startsWith('[x] ') || itemText.startsWith('[X] ')) {
      if (taskChecked === undefined) taskChecked = true;
      itemText = itemText.slice(4);
    } else if (itemText.startsWith('[ ] ')) {
      if (taskChecked === undefined) taskChecked = false;
      itemText = itemText.slice(4);
    }

    const isExplicitChecklist =
      rawPreset === 'checklist' || (list.listType === 'check' && !rawPreset);
    const isOrdered =
      !isExplicitChecklist &&
      (isPdfListPresetOrdered(rawPreset) || (!rawPreset && list.listType === 'ordered'));

    let marker: string;
    if (isOrdered) {
      switch (rawPreset) {
        case 'ordered-decimal-paren':
        case 'numberedDecimalParen':
          marker = `${ord})`;
          break;
        case 'ordered-decimal-zero':
          marker = `${String(ord).padStart(2, '0')}.`;
          break;
        case 'upper-alpha':
        case 'ordered-upper-alpha':
        case 'numberedUpperAlpha':
          marker = `${toListAlphaLabel(ord, true)}.`;
          break;
        case 'ordered-alpha':
        case 'lower-alpha':
        case 'ordered-lower-alpha':
        case 'numberedLowerAlpha':
          marker = `${toListAlphaLabel(ord, false)}.`;
          break;
        case 'upper-roman':
        case 'ordered-upper-roman':
        case 'numberedUpperRoman':
          marker = `${toListRomanLabel(ord, true)}.`;
          break;
        case 'lower-roman':
        case 'ordered-lower-roman':
        case 'numberedLowerRoman':
          marker = `${toListRomanLabel(ord, false)}.`;
          break;
        case 'ordered-number-alpha':
          marker = lvl % 2 === 1 ? `${toListAlphaLabel(ord, false)}.` : `${ord}.`;
          break;
        case 'ordered-multilevel': {
          const chain: number[] = [];
          for (let k = 0; k <= lvl; k++) {
            chain.push(Math.max(1, levelCounters[k] || (k === 0 ? baseStartNum : 1)));
          }
          marker = `${chain.join('.')}.`;
          break;
        }
        case 'ordered-decimal-dot':
        case 'decimal':
        case 'numberedDecimal':
        default:
          marker = `${ord}.`;
          break;
      }
    } else if (isExplicitChecklist) {
      const checked = taskChecked !== false;
      taskChecked = checked;
      marker = checked ? '[x]' : '[ ]';
    } else {
      switch (rawPreset) {
        case 'unordered-circle':
        case 'bullet-circle':
        case 'bulletCircle':
          marker = '\u25E6';
          break;
        case 'unordered-square':
        case 'bullet-square':
        case 'bulletSquare':
          marker = '\u25AA';
          break;
        case 'unordered-dash':
        case 'bullet-dash':
        case 'bulletDash':
          marker = '\u2013';
          break;
        case 'unordered-arrow':
        case 'bullet-arrow':
        case 'bulletArrow':
          marker = '\u25B8';
          break;
        case 'unordered-check':
        case 'bullet-check':
        case 'bulletCheck':
          marker = taskChecked === false ? '[ ]' : '\u2713';
          break;
        case 'unordered-diamond':
          marker = '\u25C6';
          break;
        case 'unordered-disc':
        case 'bullet-disc':
        case 'bulletDisc':
          marker = '\u2022';
          break;
        default:
          marker = lvl % 2 === 1 ? '\u25E6' : '\u2022';
          break;
      }
    }

    return {
      index: globalIdx,
      level: lvl,
      ordinal: ord,
      marker,
      indentSpaces,
      text: itemText,
      ...(taskChecked !== undefined ? { checked: taskChecked } : {}),
      formattedLine: `${indentSpaces}${marker} ${itemText}`,
    };
  });
}

export function formatPdfListItemMarker(
  presetId: PdfListPresetId | string | undefined,
  ordinal = 1,
  options?: { level?: number; checked?: boolean; listType?: 'bullet' | 'ordered' | 'check' | 'unordered' }
): string {
  const lvl = Math.max(0, Math.min(8, Math.floor(options?.level ?? 0)));
  const rows = formatPdfListItemRows({
    items: Array.from({ length: Math.max(1, lvl + 1) }, () => ''),
    listType: options?.listType,
    listPreset: presetId as PdfListPresetId | undefined,
    startNumber: Math.max(1, Math.floor(ordinal)),
    itemLevels: Array.from({ length: Math.max(1, lvl + 1) }, (_, idx) => (idx === lvl ? lvl : 0)),
    ...(options?.checked !== undefined
      ? { itemChecked: Array.from({ length: Math.max(1, lvl + 1) }, () => Boolean(options.checked)) }
      : {}),
  });
  // When level > 0 for non-multilevel ordered presets, compute directly at `ordinal`
  if (lvl > 0 && presetId !== 'ordered-multilevel') {
    const single = formatPdfListItemRows({
      items: [''],
      listType: options?.listType,
      listPreset: presetId as PdfListPresetId | undefined,
      startNumber: Math.max(1, Math.floor(ordinal)),
      itemLevels: [0],
      ...(options?.checked !== undefined ? { itemChecked: [options.checked] } : {}),
    });
    if (presetId === 'ordered-number-alpha' && lvl % 2 === 1) {
      return `${toListAlphaLabel(ordinal, false)}.`;
    }
    if (!presetId && options?.listType !== 'ordered' && options?.listType !== 'check') {
      return lvl % 2 === 1 ? '\u25E6' : '\u2022';
    }
    return single[0]?.marker ?? '\u2022';
  }
  return rows[rows.length - 1]?.marker ?? '\u2022';
}

export function formatPdfListLines(list: {
  items: readonly string[];
  listType?: 'bullet' | 'ordered' | 'check' | 'unordered';
  presetId?: PdfListPresetId | string;
  listPreset?: PdfListPresetId | string;
  startNumber?: number;
  itemLevels?: readonly number[];
  itemChecked?: readonly boolean[];
}): string[] {
  return formatPdfListItemRows(list).map((r) => r.formattedLine);
}

export const PdfTextAnchor = {
  START: 'start',
  MIDDLE: 'middle',
  END: 'end',
  TOP_LEFT: 'top-left',
  TOP_CENTER: 'top-center',
  TOP_RIGHT: 'top-right',
  MIDDLE_LEFT: 'middle-left',
  CENTER: 'center',
  MIDDLE_RIGHT: 'middle-right',
  BOTTOM_LEFT: 'bottom-left',
  BOTTOM_CENTER: 'bottom-center',
  BOTTOM_RIGHT: 'bottom-right',
} as const;

export type PdfTextAnchor = (typeof PdfTextAnchor)[keyof typeof PdfTextAnchor];

export const PdfTableCellVerticalAlign = {
  TOP: 'top',
  MIDDLE: 'middle',
  BOTTOM: 'bottom',
} as const;

export type PdfTableCellVerticalAlign =
  (typeof PdfTableCellVerticalAlign)[keyof typeof PdfTableCellVerticalAlign];

export interface IPdfTableThemeOptions {
  firstRow?: boolean;
  lastRow?: boolean;
  firstColumn?: boolean;
  lastColumn?: boolean;
  bandedRows?: boolean;
  bandedColumns?: boolean;
}

export interface IPdfTableTheme {
  styleId: string | null;
  options?: IPdfTableThemeOptions;
}

export interface IPdfTableThemePreset {
  id: string;
  group: string;
  name: string;
  borderColor: string;
  borderWidth: number;
  borderWidths?: IPdfTableBorderWidths;
  headerBackgroundColor: string;
  headerTextColor: string;
  bodyBackgroundColor?: string;
  bodyTextColor: string;
  zebraStripeColor?: string;
  firstColumnBackgroundColor?: string;
  lastRowBackgroundColor?: string;
}

interface IPdfThemePaletteSpec {
  key: string;
  group: string;
  label: string;
  border: string;
  softBorder: string;
  headerBg: string;
  softHeaderBg: string;
  darkHeaderBg: string;
  accentText: string;
  bodyText: string;
  bandBg: string;
}

const PDF_THEME_PALETTES: readonly IPdfThemePaletteSpec[] = [
  {
    key: 'Neutral',
    group: 'neutral',
    label: 'Neutral',
    border: '#CBD3DC',
    softBorder: '#DCE3EA',
    headerBg: '#F4F6F8',
    softHeaderBg: '#F8FAFC',
    darkHeaderBg: '#1E293B',
    accentText: '#182433',
    bodyText: '#1E293B',
    bandBg: '#F8FAFC',
  },
  {
    key: 'Slate',
    group: 'slate',
    label: 'Slate',
    border: '#94A3B8',
    softBorder: '#CBD5E1',
    headerBg: '#E2E8F0',
    softHeaderBg: '#F1F5F9',
    darkHeaderBg: '#334155',
    accentText: '#0F172A',
    bodyText: '#1E293B',
    bandBg: '#F8FAFC',
  },
  {
    key: 'Blue',
    group: 'blue',
    label: 'Blue',
    border: '#93C5FD',
    softBorder: '#BFDBFE',
    headerBg: '#1D4ED8',
    softHeaderBg: '#EFF6FF',
    darkHeaderBg: '#1E3A8A',
    accentText: '#1E40AF',
    bodyText: '#1E293B',
    bandBg: '#F5F9FF',
  },
  {
    key: 'Cyan',
    group: 'cyan',
    label: 'Cyan',
    border: '#67E8F9',
    softBorder: '#A5F3FC',
    headerBg: '#0E7490',
    softHeaderBg: '#ECFEFF',
    darkHeaderBg: '#164E63',
    accentText: '#155E75',
    bodyText: '#1E293B',
    bandBg: '#F4FEFF',
  },
  {
    key: 'Teal',
    group: 'teal',
    label: 'Teal',
    border: '#5EEAD4',
    softBorder: '#99F6E4',
    headerBg: '#0F766E',
    softHeaderBg: '#F0FDFA',
    darkHeaderBg: '#134E4A',
    accentText: '#115E59',
    bodyText: '#1E293B',
    bandBg: '#F5FFFD',
  },
  {
    key: 'Green',
    group: 'green',
    label: 'Green',
    border: '#86EFAC',
    softBorder: '#BBF7D0',
    headerBg: '#15803D',
    softHeaderBg: '#F0FDF4',
    darkHeaderBg: '#14532D',
    accentText: '#166534',
    bodyText: '#1E293B',
    bandBg: '#F6FEF9',
  },
  {
    key: 'Amber',
    group: 'amber',
    label: 'Amber',
    border: '#FCD34D',
    softBorder: '#FDE68A',
    headerBg: '#B45309',
    softHeaderBg: '#FFFBEB',
    darkHeaderBg: '#78350F',
    accentText: '#92400E',
    bodyText: '#1E293B',
    bandBg: '#FFFDF5',
  },
  {
    key: 'Purple',
    group: 'purple',
    label: 'Purple',
    border: '#C4B5FD',
    softBorder: '#DDD6FE',
    headerBg: '#6D28D9',
    softHeaderBg: '#F5F3FF',
    darkHeaderBg: '#4C1D95',
    accentText: '#5B21B6',
    bodyText: '#1E293B',
    bandBg: '#FAF8FF',
  },
] as const;

const EXTRA_PDF_THEME_PALETTES: readonly IPdfThemePaletteSpec[] = [
  {
    key: 'Orange',
    group: 'orange',
    label: 'Orange',
    border: '#FDBA74',
    softBorder: '#FED7AA',
    headerBg: '#C2410C',
    softHeaderBg: '#FFF7ED',
    darkHeaderBg: '#7C2D12',
    accentText: '#9A3412',
    bodyText: '#1E293B',
    bandBg: '#FFFAF5',
  },
  {
    key: 'Coral',
    group: 'coral',
    label: 'Coral',
    border: '#FDA4AF',
    softBorder: '#FECDD3',
    headerBg: '#BE123C',
    softHeaderBg: '#FFF1F2',
    darkHeaderBg: '#881337',
    accentText: '#9F1239',
    bodyText: '#1E293B',
    bandBg: '#FFF8F9',
  },
  {
    key: 'Primary',
    group: 'primary',
    label: 'Primary',
    border: '#93C5FD',
    softBorder: '#DBEAFE',
    headerBg: '#2563EB',
    softHeaderBg: '#EFF6FF',
    darkHeaderBg: '#1E3A8A',
    accentText: '#1D4ED8',
    bodyText: '#1E293B',
    bandBg: '#F8FAFF',
  },
  {
    key: 'Pink',
    group: 'pink',
    label: 'Pink',
    border: '#F9A8D4',
    softBorder: '#FBCFE8',
    headerBg: '#BE185D',
    softHeaderBg: '#FDF2F8',
    darkHeaderBg: '#831843',
    accentText: '#9D174D',
    bodyText: '#1E293B',
    bandBg: '#FEF7FB',
  },
  {
    key: 'Red',
    group: 'red',
    label: 'Red',
    border: '#FCA5A5',
    softBorder: '#FECACA',
    headerBg: '#DC2626',
    softHeaderBg: '#FEF2F2',
    darkHeaderBg: '#7F1D1D',
    accentText: '#991B1B',
    bodyText: '#1E293B',
    bandBg: '#FFF5F5',
  },
  {
    key: 'Rose',
    group: 'rose',
    label: 'Rose',
    border: '#FDA4AF',
    softBorder: '#FECDD3',
    headerBg: '#E11D48',
    softHeaderBg: '#FFF1F2',
    darkHeaderBg: '#881337',
    accentText: '#9F1239',
    bodyText: '#1E293B',
    bandBg: '#FFF8F9',
  },
  {
    key: 'Classic',
    group: 'classic',
    label: 'Classic',
    border: '#93C5FD',
    softBorder: '#DBEAFE',
    headerBg: '#1E40AF',
    softHeaderBg: '#EFF6FF',
    darkHeaderBg: '#172554',
    accentText: '#1E3A8A',
    bodyText: '#1E293B',
    bandBg: '#F8FAFF',
  },
] as const;

function buildUniverPalettePresets(p: IPdfThemePaletteSpec): IPdfTableThemePreset[] {
  const isNeutralLike = p.group === 'neutral' || p.group === 'slate';
  const solidHeaderText = isNeutralLike ? p.accentText : '#FFFFFF';
  return [
    {
      id: `univer${p.key}HorizontalLines`,
      group: p.group,
      name: `${p.label} Horizontal Lines`,
      borderColor: p.softBorder,
      borderWidth: 0.75,
      borderWidths: { top: 0.75, right: 0, bottom: 0.75, left: 0 },
      headerBackgroundColor: '#FFFFFF',
      headerTextColor: p.accentText,
      bodyBackgroundColor: '#FFFFFF',
      bodyTextColor: p.bodyText,
    },
    {
      id: `univer${p.key}SoftGrid`,
      group: p.group,
      name: `${p.label} Soft Grid`,
      borderColor: p.softBorder,
      borderWidth: 0.65,
      headerBackgroundColor: p.softHeaderBg,
      headerTextColor: p.accentText,
      bodyBackgroundColor: '#FFFFFF',
      bodyTextColor: p.bodyText,
    },
    {
      id: `univer${p.key}FullGrid`,
      group: p.group,
      name: `${p.label} Full Grid`,
      borderColor: p.border,
      borderWidth: 0.85,
      headerBackgroundColor: p.softHeaderBg,
      headerTextColor: p.accentText,
      bodyBackgroundColor: '#FFFFFF',
      bodyTextColor: p.bodyText,
    },
    {
      id: `univer${p.key}BandedRows`,
      group: p.group,
      name: `${p.label} Banded Rows`,
      borderColor: p.softBorder,
      borderWidth: 0.65,
      headerBackgroundColor: p.softHeaderBg,
      headerTextColor: p.accentText,
      bodyBackgroundColor: '#FFFFFF',
      bodyTextColor: p.bodyText,
      zebraStripeColor: p.bandBg,
    },
    {
      id: `univer${p.key}HeaderAccent`,
      group: p.group,
      name: `${p.label} Header Accent`,
      borderColor: p.border,
      borderWidth: 0.75,
      headerBackgroundColor: p.headerBg,
      headerTextColor: solidHeaderText,
      bodyBackgroundColor: '#FFFFFF',
      bodyTextColor: p.bodyText,
      zebraStripeColor: p.bandBg,
    },
    {
      id: `univer${p.key}Minimal`,
      group: p.group,
      name: `${p.label} Minimal`,
      borderColor: p.softBorder,
      borderWidth: 0.5,
      borderWidths: { top: 0, right: 0, bottom: 0.5, left: 0 },
      headerBackgroundColor: '#FFFFFF',
      headerTextColor: p.accentText,
      bodyBackgroundColor: '#FFFFFF',
      bodyTextColor: p.bodyText,
    },
    {
      id: `univer${p.key}Outline`,
      group: p.group,
      name: `${p.label} Outline`,
      borderColor: p.border,
      borderWidth: 0.9,
      headerBackgroundColor: p.softHeaderBg,
      headerTextColor: p.accentText,
      bodyBackgroundColor: '#FFFFFF',
      bodyTextColor: p.bodyText,
      firstColumnBackgroundColor: p.bandBg,
    },
    {
      id: `univer${p.key}DarkHeader`,
      group: p.group,
      name: `${p.label} Dark Header`,
      borderColor: p.border,
      borderWidth: 0.75,
      headerBackgroundColor: p.darkHeaderBg,
      headerTextColor: '#FFFFFF',
      bodyBackgroundColor: '#FFFFFF',
      bodyTextColor: p.bodyText,
      zebraStripeColor: p.bandBg,
    },
  ];
}

export const PDF_TABLE_THEME_PRESETS: readonly IPdfTableThemePreset[] = [
  {
    id: 'default',
    group: 'neutral',
    name: 'Default Neutral',
    borderColor: '#E3E5EA',
    borderWidth: 0.75,
    headerBackgroundColor: '#F9FAFB',
    headerTextColor: '#1B1C1F',
    bodyTextColor: '#31363F',
    zebraStripeColor: '#F9FAFB',
  },
  {
    id: 'grid',
    group: 'neutral',
    name: 'Classic Grid',
    borderColor: '#7D8698',
    borderWidth: 1,
    headerBackgroundColor: '#EEEFF1',
    headerTextColor: '#1B1C1F',
    bodyTextColor: '#1B1C1F',
  },
  {
    id: 'striped',
    group: 'neutral',
    name: 'Zebra Striped',
    borderColor: '#E3E5EA',
    borderWidth: 0.6,
    headerBackgroundColor: '#EEEFF1',
    headerTextColor: '#1B1C1F',
    bodyTextColor: '#31363F',
    zebraStripeColor: '#F3F5FF',
  },
  {
    id: 'corporate-blue',
    group: 'blue',
    name: 'Enterprise Accent',
    borderColor: '#D2DAFA',
    borderWidth: 0.75,
    headerBackgroundColor: '#2C53F1',
    headerTextColor: '#FFFFFF',
    bodyTextColor: '#1B1C1F',
    zebraStripeColor: '#F3F5FF',
  },
  {
    id: 'minimal',
    group: 'neutral',
    name: 'Minimal Clean',
    borderColor: '#EEEFF1',
    borderWidth: 0.5,
    headerBackgroundColor: '#FFFFFF',
    headerTextColor: '#1B1C1F',
    bodyTextColor: '#4E5565',
  },
  ...PDF_THEME_PALETTES.flatMap(buildUniverPalettePresets),
] as const;

const ALL_PALETTE_PRESET_LOOKUP: ReadonlyMap<string, IPdfTableThemePreset> = (() => {
  const map = new Map<string, IPdfTableThemePreset>();
  for (const preset of PDF_TABLE_THEME_PRESETS) {
    map.set(preset.id, preset);
  }
  const allPalettes = [...PDF_THEME_PALETTES, ...EXTRA_PDF_THEME_PALETTES];
  for (const p of allPalettes) {
    for (const preset of buildUniverPalettePresets(p)) {
      if (!map.has(preset.id)) {
        map.set(preset.id, preset);
      }
    }
    // Cross-suite Univer table theme style aliases (PlainGrid, HeaderBandedRows, StrongHeader, Light*, Medium*)
    const soft = map.get(`univer${p.key}SoftGrid`)!;
    const full = map.get(`univer${p.key}FullGrid`)!;
    const banded = map.get(`univer${p.key}BandedRows`)!;
    const accent = map.get(`univer${p.key}HeaderAccent`)!;
    const dark = map.get(`univer${p.key}DarkHeader`)!;
    const outline = map.get(`univer${p.key}Outline`)!;
    const aliasPairs: Array<[string, IPdfTableThemePreset]> = [
      [`univer${p.key}PlainGrid`, full],
      [`univer${p.key}Header`, soft],
      [`univer${p.key}HeaderBandedRows`, banded],
      [`univer${p.key}StrongHeader`, dark],
      [`univer${p.key}LightPlainGrid`, soft],
      [`univer${p.key}LightHeader`, soft],
      [`univer${p.key}LightHeaderBandedRows`, banded],
      [`univer${p.key}MediumStrongHeader`, accent],
      [`univer${p.key}MediumFirstColumn`, outline],
      [`univer${p.key}MediumHeaderFirstColumn`, accent],
    ];
    for (const [aliasId, base] of aliasPairs) {
      if (!map.has(aliasId)) {
        map.set(aliasId, { ...base, id: aliasId });
      }
    }
  }
  return map;
})();

export function resolvePdfTableThemePreset(styleId: string): IPdfTableThemePreset | undefined {
  return ALL_PALETTE_PRESET_LOOKUP.get(styleId);
}

export interface IPdfTableThemeFamilyGroup {
  group: string;
  labelZh: string;
  labelEn: string;
  accentColor: string;
  presets: IPdfTableThemePreset[];
}

export const PDF_TABLE_THEME_FAMILY_LABELS: Record<
  string,
  { labelZh: string; labelEn: string; accentColor: string }
> = {
  neutral: { labelZh: '中性灰系 (Neutral)', labelEn: 'Neutral', accentColor: '#64748B' },
  slate: { labelZh: '岩板冷灰 (Slate)', labelEn: 'Slate', accentColor: '#334155' },
  blue: { labelZh: '经典商务蓝 (Blue)', labelEn: 'Classic Blue', accentColor: '#1D4ED8' },
  cyan: { labelZh: '科技青蓝 (Cyan)', labelEn: 'Cyan', accentColor: '#0E7490' },
  teal: { labelZh: '翡翠青绿 (Teal)', labelEn: 'Teal', accentColor: '#0F766E' },
  green: { labelZh: '森林生机绿 (Green)', labelEn: 'Green', accentColor: '#15803D' },
  amber: { labelZh: '琥珀暖金 (Amber)', labelEn: 'Amber', accentColor: '#B45309' },
  purple: { labelZh: '典雅紫罗兰 (Purple)', labelEn: 'Purple', accentColor: '#6D28D9' },
};

export function groupPdfTableThemePresets(
  includeLegacy = true
): IPdfTableThemeFamilyGroup[] {
  const order = ['neutral', 'slate', 'blue', 'cyan', 'teal', 'green', 'amber', 'purple'];
  const source = includeLegacy
    ? PDF_TABLE_THEME_PRESETS
    : PDF_TABLE_THEME_PRESETS.filter((p) => p.id.startsWith('univer'));
  const byGroup = new Map<string, IPdfTableThemePreset[]>();
  for (const g of order) byGroup.set(g, []);
  for (const preset of source) {
    const bucket = byGroup.get(preset.group) ?? [];
    bucket.push(preset);
    byGroup.set(preset.group, bucket);
  }
  return Array.from(byGroup.entries())
    .filter(([, list]) => list.length > 0)
    .map(([group, presets]) => {
      const meta = PDF_TABLE_THEME_FAMILY_LABELS[group] ?? {
        labelZh: group,
        labelEn: group,
        accentColor: presets[0]?.headerBackgroundColor ?? '#64748B',
      };
      return {
        group,
        labelZh: meta.labelZh,
        labelEn: meta.labelEn,
        accentColor: meta.accentColor,
        presets,
      };
    });
}

export interface IPdfResolvedTableThemeStyle {
  themeId: string | null;
  preset?: IPdfTableThemePreset;
  options: Required<IPdfTableThemeOptions>;
  borderColor: string;
  borderWidth: number;
  borderWidths: IPdfTableBorderWidths;
  horizontalLinesOnly: boolean;
  headBgColor: string;
  headTextColor: string;
  headFontWeight: 'normal' | 'bold';
  bodyBgColor: string;
  bodyTextColor: string;
  stripeBgColor?: string;
  bandedColumnBgColor?: string;
  firstColumnBgColor?: string;
  firstColumnFontWeight: 'normal' | 'bold';
  lastColumnBgColor?: string;
  lastColumnFontWeight: 'normal' | 'bold';
  lastRowBgColor?: string;
  lastRowFontWeight: 'normal' | 'bold';
  lastRowTopBorderWidth: number;
}

function isDarkHexColor(hex: string): boolean {
  const clean = hex.replace('#', '').trim();
  if (clean.length !== 6) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  if (Number.isNaN(r) || Number.isNaN(g) || Number.isNaN(b)) return false;
  const lum = 0.299 * r + 0.587 * g + 0.114 * b;
  return lum < 140;
}

/**
 * Resolves a table theme preset ID (`univer*` or legacy ID) + 6 `IPdfTableThemeOptions`
 * (`firstRow`, `lastRow`, `bandedRows`, `bandedColumns`, `firstColumn`, `lastColumn`)
 * into concrete header, body, zebra band, emphasis column/row, and border rules.
 */
export function resolvePdfTableThemeStyle(
  themeId?: string | null,
  themeOptions?: IPdfTableThemeOptions
): IPdfResolvedTableThemeStyle {
  const preset = themeId ? resolvePdfTableThemePreset(themeId) : undefined;
  const options: Required<IPdfTableThemeOptions> = {
    firstRow: themeOptions?.firstRow ?? true,
    lastRow: themeOptions?.lastRow ?? false,
    bandedRows: themeOptions?.bandedRows ?? Boolean(preset?.zebraStripeColor),
    bandedColumns: themeOptions?.bandedColumns ?? false,
    firstColumn: themeOptions?.firstColumn ?? Boolean(preset?.firstColumnBackgroundColor),
    lastColumn: themeOptions?.lastColumn ?? false,
  };

  const borderColor = preset?.borderColor ?? '#E3E5EA';
  const borderWidth = preset?.borderWidth ?? 0.75;
  const borderWidths: IPdfTableBorderWidths = preset?.borderWidths
    ? { ...preset.borderWidths }
    : {
        top: borderWidth,
        right: borderWidth,
        bottom: borderWidth,
        left: borderWidth,
      };
  const horizontalLinesOnly = borderWidths.left === 0 && borderWidths.right === 0;

  const bodyBgColor = preset?.bodyBackgroundColor ?? '#FFFFFF';
  const bodyTextColor = preset?.bodyTextColor ?? '#1E293B';
  const headBgColor = options.firstRow
    ? (preset?.headerBackgroundColor ?? '#F9FAFB')
    : bodyBgColor;
  const headTextColor = options.firstRow
    ? (preset?.headerTextColor ?? '#1B1C1F')
    : bodyTextColor;
  const headFontWeight: 'normal' | 'bold' = options.firstRow ? 'bold' : 'normal';

  const softBandFallback =
    preset?.zebraStripeColor ??
    preset?.firstColumnBackgroundColor ??
    (preset &&
    preset.headerBackgroundColor.toUpperCase() !== '#FFFFFF' &&
    !isDarkHexColor(preset.headerBackgroundColor)
      ? preset.headerBackgroundColor
      : '#F1F5F9');

  const stripeBgColor = options.bandedRows
    ? (preset?.zebraStripeColor ?? softBandFallback)
    : undefined;
  const bandedColumnBgColor = options.bandedColumns ? softBandFallback : undefined;
  const firstColumnBgColor = options.firstColumn
    ? (preset?.firstColumnBackgroundColor ?? softBandFallback)
    : undefined;
  const lastColumnBgColor = options.lastColumn
    ? (preset?.firstColumnBackgroundColor ?? softBandFallback)
    : undefined;
  const lastRowBgColor = options.lastRow
    ? (preset?.lastRowBackgroundColor ?? softBandFallback)
    : undefined;

  return {
    themeId: themeId ?? null,
    ...(preset ? { preset } : {}),
    options,
    borderColor,
    borderWidth,
    borderWidths,
    horizontalLinesOnly,
    headBgColor,
    headTextColor,
    headFontWeight,
    bodyBgColor,
    bodyTextColor,
    ...(stripeBgColor ? { stripeBgColor } : {}),
    ...(bandedColumnBgColor ? { bandedColumnBgColor } : {}),
    ...(firstColumnBgColor ? { firstColumnBgColor } : {}),
    firstColumnFontWeight: options.firstColumn ? 'bold' : 'normal',
    ...(lastColumnBgColor ? { lastColumnBgColor } : {}),
    lastColumnFontWeight: options.lastColumn ? 'bold' : 'normal',
    ...(lastRowBgColor ? { lastRowBgColor } : {}),
    lastRowFontWeight: options.lastRow ? 'bold' : 'normal',
    lastRowTopBorderWidth: options.lastRow ? Math.max(1.1, borderWidth * 1.4) : borderWidth,
  };
}

/**
 * Extracts normalized `{ themeId, themeOptions, preset }` from an `IPdfTableElement`,
 * reading both top-level `themeId`/`themeOptions` and `metadata.tableTheme`/`metadata.themePresetId`.
 */
export function extractPdfTableThemeFromElement(el: {
  themeId?: string | null;
  themeOptions?: IPdfTableThemeOptions;
  showHead?: boolean;
  zebraStripeColor?: string;
  stripedColor?: string;
  metadata?: Record<string, unknown>;
}): {
  themeId: string | null;
  themeOptions: Required<IPdfTableThemeOptions>;
  hasExplicitTheme: boolean;
  preset?: IPdfTableThemePreset;
} {
  const metaTheme = el.metadata?.tableTheme as IPdfTableTheme | undefined;
  const metaPresetId = el.metadata?.themePresetId as string | undefined;
  const rawThemeId =
    el.themeId !== undefined
      ? el.themeId
      : (metaTheme?.styleId ?? metaPresetId ?? null);
  const preset =
    (rawThemeId ? resolvePdfTableThemePreset(rawThemeId) : undefined) ??
    (el.metadata?.tableThemePreset as IPdfTableThemePreset | undefined);
  const mergedOpts = el.themeOptions ?? metaTheme?.options;
  const hasExplicitTheme = Boolean(
    rawThemeId || el.themeOptions || metaTheme || metaPresetId
  );

  const defaultFirstRow =
    mergedOpts?.firstRow !== undefined
      ? mergedOpts.firstRow
      : el.showHead === false
        ? false
        : true;
  const defaultBandedRows =
    mergedOpts?.bandedRows !== undefined
      ? mergedOpts.bandedRows
      : Boolean(el.zebraStripeColor || el.stripedColor || preset?.zebraStripeColor);

  return {
    themeId: rawThemeId ?? null,
    hasExplicitTheme,
    ...(preset ? { preset } : {}),
    themeOptions: {
      firstRow: defaultFirstRow,
      lastRow: mergedOpts?.lastRow ?? false,
      bandedRows: defaultBandedRows,
      bandedColumns: mergedOpts?.bandedColumns ?? false,
      firstColumn: mergedOpts?.firstColumn ?? false,
      lastColumn: mergedOpts?.lastColumn ?? false,
    },
  };
}

/**
 * Builds a synchronized `Partial<IPdfTableElement>` patch for `UpdatePdfElementsCommand`
 * when selecting a `themeId` or toggling any `themeOptions` flag in the UI or Facade.
 */
export function buildPdfTableThemePatch(
  current: IPdfTableElement,
  nextThemeId: string | null,
  nextOptions?: IPdfTableThemeOptions
): Partial<IPdfTableElement> {
  const extracted = extractPdfTableThemeFromElement(current);
  const preset = nextThemeId ? resolvePdfTableThemePreset(nextThemeId) : undefined;
  const isThemeSwitch = nextThemeId !== extracted.themeId && nextOptions === undefined;

  const mergedOptions: Required<IPdfTableThemeOptions> = {
    firstRow: nextOptions?.firstRow ?? extracted.themeOptions.firstRow,
    lastRow: nextOptions?.lastRow ?? extracted.themeOptions.lastRow,
    bandedRows:
      nextOptions?.bandedRows !== undefined
        ? nextOptions.bandedRows
        : isThemeSwitch && preset
          ? Boolean(preset.zebraStripeColor)
          : extracted.themeOptions.bandedRows,
    bandedColumns: nextOptions?.bandedColumns ?? extracted.themeOptions.bandedColumns,
    firstColumn:
      nextOptions?.firstColumn !== undefined
        ? nextOptions.firstColumn
        : isThemeSwitch && preset?.firstColumnBackgroundColor
          ? true
          : extracted.themeOptions.firstColumn,
    lastColumn: nextOptions?.lastColumn ?? extracted.themeOptions.lastColumn,
  };

  const resolved = resolvePdfTableThemeStyle(nextThemeId, mergedOptions);
  const normalizedTheme: IPdfTableTheme = {
    styleId: nextThemeId,
    options: mergedOptions,
  };

  return {
    themeId: nextThemeId,
    themeOptions: mergedOptions,
    ...(preset
      ? {
          borderColor: resolved.borderColor,
          borderWidth: resolved.borderWidth,
          borderWidths: preset.borderWidths ? { ...preset.borderWidths } : undefined,
          zebraStripeColor: resolved.stripeBgColor ?? '',
          stripedColor: resolved.stripeBgColor ?? '',
          headerStyle: {
            ...(current.headerStyle ?? {}),
            backgroundColor: resolved.headBgColor,
            color: resolved.headTextColor,
            fontWeight: resolved.headFontWeight,
          },
          bodyStyle: {
            ...(current.bodyStyle ?? {}),
            backgroundColor: resolved.bodyBgColor,
            color: resolved.bodyTextColor,
          },
        }
      : {
          zebraStripeColor: mergedOptions.bandedRows
            ? (current.zebraStripeColor || current.stripedColor || '#F8FAFC')
            : '',
          stripedColor: mergedOptions.bandedRows
            ? (current.zebraStripeColor || current.stripedColor || '#F8FAFC')
            : '',
        }),
    metadata: {
      ...(current.metadata ?? {}),
      themePresetId: nextThemeId ?? undefined,
      themeMode: 'object',
      tableTheme: normalizedTheme,
      ...(preset ? { tableThemePreset: { ...preset } } : {}),
    },
  };
}

export interface IPdfPageSize {
  /** Page width in PostScript points (pt) */
  width: number;
  /** Page height in PostScript points (pt) */
  height: number;
  preset?:
    | 'A4'
    | 'A4_LANDSCAPE'
    | 'A5'
    | 'LETTER'
    | 'RECEIPT_80MM'
    | 'INVOICE_240_140'
    | 'INVOICE_240_93'
    | 'CUSTOM';
}

export const PDF_PAGE_PRESETS: Record<NonNullable<IPdfPageSize['preset']>, IPdfPageSize> = {
  A4: { width: 595.28, height: 841.89, preset: 'A4' },
  A4_LANDSCAPE: { width: 841.89, height: 595.28, preset: 'A4_LANDSCAPE' },
  A5: { width: 419.53, height: 595.28, preset: 'A5' },
  LETTER: { width: 612, height: 792, preset: 'LETTER' },
  RECEIPT_80MM: { width: mmToPt(80), height: mmToPt(200), preset: 'RECEIPT_80MM' },
  INVOICE_240_140: { width: mmToPt(240), height: mmToPt(140), preset: 'INVOICE_240_140' },
  INVOICE_240_93: { width: mmToPt(240), height: mmToPt(93), preset: 'INVOICE_240_93' },
  CUSTOM: { width: 595.28, height: 841.89, preset: 'CUSTOM' },
};

export interface IPdfSourceDocumentRef {
  id: string;
  fileName?: string;
  mimeType: 'application/pdf';
  /** Base64 Data URI or URL of imported source PDF */
  dataUri?: string;
  pageCount?: number;
}

export interface IPdfResourceBinding {
  id: string;
  type: 'image' | 'pdf' | 'font';
  name?: string;
  mimeType: string;
  dataUri: string;
}

export type PdfPageRotation = 0 | 90 | 180 | 270;

export interface IPdfCropBox {
  left: number;
  top: number;
  width: number;
  height: number;
  leftPt?: number;
  topPt?: number;
  widthPt?: number;
  heightPt?: number;
}

export type IPdfCropBoxInput =
  | {
      left: number;
      top: number;
      width: number;
      height: number;
      leftPt?: number;
      topPt?: number;
      widthPt?: number;
      heightPt?: number;
    }
  | {
      leftPt: number;
      topPt: number;
      widthPt: number;
      heightPt: number;
      left?: number;
      top?: number;
      width?: number;
      height?: number;
    };

export function resolvePdfCropBoxPt(
  cropBox?: Partial<IPdfCropBox> | null
): { left: number; top: number; width: number; height: number } | null {
  if (!cropBox) return null;
  const rawLeft = cropBox.left ?? cropBox.leftPt;
  const rawTop = cropBox.top ?? cropBox.topPt;
  const rawWidth = cropBox.width ?? cropBox.widthPt;
  const rawHeight = cropBox.height ?? cropBox.heightPt;
  if (
    rawLeft === undefined &&
    rawTop === undefined &&
    rawWidth === undefined &&
    rawHeight === undefined
  ) {
    return null;
  }
  return {
    left: Math.max(0, Number(rawLeft) || 0),
    top: Math.max(0, Number(rawTop) || 0),
    width: Math.max(8, Number(rawWidth) || 8),
    height: Math.max(8, Number(rawHeight) || 8),
  };
}

export interface IPdfPage {
  id: string;
  title?: string;
  /** Optional per-page size override; falls back to document.pageSize */
  pageSize?: IPdfPageSize;
  /** 1-based page index in sourceDocumentRef if backed by an imported PDF */
  sourcePageNumber?: number;
  backgroundColor?: string;
  /** Clockwise page rotation in degrees (`0 | 90 | 180 | 270`) */
  rotation?: PdfPageRotation;
  /** Optional page crop box in top-left PostScript points */
  cropBox?: IPdfCropBox;
}

export interface IPdfDisplayList {
  id: string;
  pageId: string;
  operations: Array<Record<string, unknown>>;
}

export interface IPdfTextStory {
  id: string;
  objectId: string;
  text: string;
  blocks: Array<{ id: string; text: string; level?: number; style?: Record<string, unknown> }>;
}

export interface IPdfAssetStore {
  fonts: Record<string, Record<string, unknown>>;
  images: Record<string, Record<string, unknown>>;
  streams?: Record<string, Record<string, unknown>>;
}

export interface IPdfStyleStore {
  text: Record<string, Record<string, unknown>>;
  table: Record<string, Record<string, unknown>>;
}

export interface IPdfDocument {
  pageSize: IPdfPageSize;
  /** Optional printable page margin guides in pt [top, right, bottom, left] */
  margins?: [number, number, number, number];
  pages: Record<string, IPdfPage>;
  pageOrder: string[];
  objects?: Record<string, Record<string, unknown>>;
  displayLists?: Record<string, IPdfDisplayList>;
  textStories?: Record<string, IPdfTextStory>;
  assets?: IPdfAssetStore;
  styles?: IPdfStyleStore;
  native?: Record<string, unknown>;
  sources?: Record<string, unknown>;
  edits?: Record<string, unknown>;
  exportPlan?: Record<string, unknown>;
  metadata?: {
    staticSchemaElements?: IPdfPageElement[];
    taggedPdf?: boolean;
    lang?: string;
    title?: string;
    [key: string]: unknown;
  };
}

export enum PdfElementType {
  TEXT = 'text',
  LIST = 'list',
  IMAGE = 'image',
  SVG = 'svg',
  TABLE = 'table',
  QRCODE = 'qrcode',
  BARCODE = 'barcode',
  SHAPE = 'shape',
  LINE = 'line',
  ELLIPSE = 'ellipse',
  POLYGON = 'polygon',
  STAMP = 'stamp',
  INK = 'ink',
  CHECKBOX = 'checkbox',
  CIRCLE_MARK = 'circleMark',
  RADIO_GROUP = 'radioGroup',
  SELECT = 'select',
  DATE_TIME = 'dateTime',
  SIGNATURE = 'signature',
  ANNOTATION = 'annotation',
  REDACTION = 'redaction',
}

export type PdfInteractionMode = 'select' | 'pan' | 'ink' | 'form' | 'crop';

export type PdfBarcodeFormat =
  | 'CODE128'
  | 'EAN13'
  | 'EAN8'
  | 'UPC'
  | 'UPCA'
  | 'UPCE'
  | 'CODE39'
  | 'ITF14'
  | 'NW7'
  | 'CODABAR'
  | 'JAPANPOST'
  | 'GS1_128'
  | 'DATAMATRIX'
  | 'GS1_DATAMATRIX'
  | 'GS1DATAMATRIX'
  | 'PDF417'
  | 'QRCODE'
  | 'qrcode'
  | 'japanpost'
  | 'ean13'
  | 'ean8'
  | 'code39'
  | 'code128'
  | 'nw7'
  | 'codabar'
  | 'itf14'
  | 'upca'
  | 'upce'
  | 'upc'
  | 'gs1datamatrix'
  | 'gs1-128'
  | 'gs1_128'
  | 'datamatrix'
  | 'pdf417';

export type PdfTextOverflowMode = 'clip' | 'shrink' | 'expand';

export type PdfDateTimeKind = 'date' | 'time' | 'dateTime';

export interface IPdfElementTransform {
  /** X coordinate in pt from top-left of page */
  left: number;
  /** Y coordinate in pt from top-left of page */
  top: number;
  /** Width in pt */
  width: number;
  /** Height in pt */
  height: number;
  /** Clockwise rotation in degrees */
  angle?: number;
  /** Clockwise rotation in degrees (official Pro alias for `angle`) */
  rotation?: number;
  /** Mirror horizontally around element center */
  flipX?: boolean;
  /** Mirror vertically around element center */
  flipY?: boolean;
}

export interface IPdfTextStyle {
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  strikeout?: boolean;
  characterSpacing?: number;
  charSpacing?: number;
  color?: string;
  fill?: string;
  backgroundColor?: string;
  borderColor?: string;
  borderWidth?: number;
  borderRadius?: number;
  textAlign?: 'left' | 'center' | 'right' | 'justify';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  lineHeight?: number;
  indent?: number;
  spacingBefore?: number;
  spacingAfter?: number;
  padding?: number;
}

export type PdfDynamicFontFitMode = 'horizontal' | 'vertical';

export interface IPdfDynamicFontSizeConfig {
  min: number;
  max: number;
  fit?: PdfDynamicFontFitMode;
}

export interface IPdfParagraphStyle {
  align?: 'left' | 'center' | 'right' | 'justify';
  lineHeight?: number;
  indent?: number;
  spacingBefore?: number;
  spacingAfter?: number;
}

export interface IPdfParagraphBlock {
  id?: string;
  text: string;
  style?: Partial<IPdfTextStyle> & IPdfParagraphStyle;
  textStyle?: Partial<IPdfTextStyle>;
  textRuns?: IPdfRichTextSpan[];
}

export const PdfImageSourceType = {
  DATA_URI: 'data-uri',
  URL: 'url',
  RESOURCE: 'resource',
  EMPTY: 'empty',
} as const;

export type PdfImageSourceType = (typeof PdfImageSourceType)[keyof typeof PdfImageSourceType];

export const PdfTableBorderStyle = {
  SOLID: 'solid',
  DASHED: 'dashed',
  DOTTED: 'dotted',
} as const;

export type PdfTableBorderStyle = (typeof PdfTableBorderStyle)[keyof typeof PdfTableBorderStyle];

export interface IPdfTableBorderWidths {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface IPdfTableMerge {
  /** 0-based body row index */
  row: number;
  /** 0-based column index */
  col: number;
  /** Number of spanned rows (>= 1) */
  rowSpan: number;
  /** Number of spanned columns (>= 1) */
  colSpan: number;
}

export interface IPdfTableBorderSide {
  color?: string;
  width?: number;
  style?: PdfTableBorderStyle;
}

export interface IPdfTableBorders {
  top?: IPdfTableBorderSide | null;
  right?: IPdfTableBorderSide | null;
  bottom?: IPdfTableBorderSide | null;
  left?: IPdfTableBorderSide | null;
}

export interface IPdfTablePadding {
  top?: number;
  right?: number;
  bottom?: number;
  left?: number;
}

export interface IPdfTableCellFill {
  color: string;
  opacity?: number;
}

export interface IPdfTableCellStyle extends Omit<IPdfTextStyle, 'fill' | 'padding'> {
  fill?: IPdfTableCellFill | string | null;
  fontColor?: string;
  horizontalAlignment?: number | 'left' | 'center' | 'right' | 'justify' | string;
  borders?: IPdfTableBorders;
  padding?: number | IPdfTablePadding;
  borderStyle?: PdfTableBorderStyle;
  borderWidths?: Partial<IPdfTableBorderWidths>;
}

export interface IPdfRichTextSpan {
  text: string;
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  fill?: string;
  fontSize?: number;
  underline?: boolean;
  strikethrough?: boolean;
  strikeout?: boolean;
  charSpacing?: number;
  characterSpacing?: number;
  code?: boolean;
  backgroundColor?: string;
  linkUrl?: string;
  linkDest?: string;
  linkPageIndex?: number;
}

export type IPdfTextRun = IPdfRichTextSpan;

export interface IPdfTableColumn {
  id: string;
  header: string;
  /** Dataset property key for dynamic row rendering, e.g. 'itemName' */
  field: string;
  /** Relative column width weight (e.g. 1, 2, 3) */
  widthRatio: number;
  align?: 'left' | 'center' | 'right';
  verticalAlign?: PdfTableCellVerticalAlign;
  format?: 'text' | 'number' | 'currency' | 'percent';
  decimals?: number;
  currencySymbol?: string;
  summaryType?: 'none' | 'sum' | 'avg' | 'count';
  /** Optional column-level shrink-to-fit when cell text overflows row height (`T6`) */
  autoFitFontSize?: boolean;
  /** Minimum shrunk font size in points when `autoFitFontSize` is enabled (default `6`) */
  minFontSize?: number;
}

export interface IPdfImageCrop {
  /** Left inset ratio (0..0.9) */
  left: number;
  /** Top inset ratio (0..0.9) */
  top: number;
  /** Right inset ratio (0..0.9) */
  right: number;
  /** Bottom inset ratio (0..0.9) */
  bottom: number;
}

export function normalizeImageCrop(crop?: Partial<IPdfImageCrop> | null): IPdfImageCrop {
  const clampEdge = (v: unknown) => {
    const n = Number(v);
    if (!Number.isFinite(n)) return 0;
    return Math.round(Math.max(0, Math.min(0.9, n)) * 10000) / 10000;
  };
  let left = clampEdge(crop?.left);
  let right = clampEdge(crop?.right);
  let top = clampEdge(crop?.top);
  let bottom = clampEdge(crop?.bottom);
  if (left + right > 0.95) {
    const scale = 0.95 / (left + right);
    left = Math.round(left * scale * 10000) / 10000;
    right = Math.round(right * scale * 10000) / 10000;
  }
  if (top + bottom > 0.95) {
    const scale = 0.95 / (top + bottom);
    top = Math.round(top * scale * 10000) / 10000;
    bottom = Math.round(bottom * scale * 10000) / 10000;
  }
  return { left, top, right, bottom };
}

export interface IPdfLayer {
  id: string;
  name: string;
  visible: boolean;
  locked?: boolean;
  printable?: boolean;
}

export type IPdfLayerConfig = IPdfLayer;

export interface IPdfPageElementBase {
  id: string;
  type: PdfElementType;
  name?: string;
  transform: IPdfElementTransform;
  opacity?: number;
  locked?: boolean;
  hidden?: boolean;
  /** Optional Optional-Content-Group (`/OCProperties`) layer assignment */
  layerId?: string;
  /** Optional accessibility `/Alt` alternate text description (PDF/UA) */
  altText?: string;
  /** Optional report dataset binding path, e.g. 'order.orderNo' or 'items' */
  bindingField?: string;
  /** Optional interactive form field key (`pdfme` Form parity) */
  fieldKey?: string;
  /** Optional explicit AcroForm field name (`/T`) */
  formFieldName?: string;
  required?: boolean;
  /** Optional regex validation pattern for interactive form fields */
  validationPattern?: string;
  /** Optional arithmetic calculation formula across named form fields, e.g. `=qty * price` */
  calcExpression?: string;
  /** Optional numeric formatting mode for calculated/formatted form fields */
  valueFormat?: 'text' | 'number' | 'currency' | 'percent';
  /** Optional decimal precision for calculated/formatted form fields */
  decimals?: number;
  /** Optional external URI action (`/Annot /Subtype /Link`) or `#elementName` internal anchor */
  linkUrl?: string;
  /** Optional internal element name/ID or bookmark destination (`/GoTo`) */
  linkDest?: string;
  /** Optional 0-based internal target page destination (`/Annot /Subtype /Link`) */
  linkPageIndex?: number;
  /** Optional element-level horizontal mirror flag */
  flipX?: boolean;
  /** Optional element-level vertical mirror flag */
  flipY?: boolean;
  /** Optional color space emission mode (`'rgb'` default or print `'cmyk'`) */
  colorType?: PdfColorSpaceType;
  metadata?: Record<string, unknown>;
}

export type IPdfElementBase = IPdfPageElementBase;

export type PdfTextFormatMode = 'plain' | 'inline-markdown';

export interface IPdfTextElement extends IPdfPageElementBase {
  type: PdfElementType.TEXT;
  content: string;
  /** Text formatting mode: `'plain'` (default) or `'inline-markdown'` (`**bold**`, `*italic*`, `~~strike~~`, `` `code` ``, `[label](url|#dest)`) */
  textFormat?: PdfTextFormatMode;
  /** Optional 9-way text anchor alignment */
  anchor?: PdfTextAnchor;
  /** Overflow layout behavior: `'clip'`, `'shrink'` (dynamic font size), or `'expand'` (dynamic height) */
  overflow?: PdfTextOverflowMode;
  /** Automatically shrink font size when text exceeds box dimensions (`pdfme` `dynamicFontSize` parity) */
  autoFitFontSize?: boolean;
  minFontSize?: number;
  /** Bidirectional dynamic font sizing configuration (`{ min, max, fit: 'horizontal' | 'vertical' }`) */
  dynamicFontSize?: IPdfDynamicFontSizeConfig;
  /** Inline mixed-style rich text spans (`@pdfme/schemas` `multiVariableText` parity) */
  richSpans?: IPdfRichTextSpan[];
  /** Multi-column text flow inside the bounding box (`1 | 2 | 3`) */
  columns?: number;
  /** Horizontal gap in points between multi-column text columns (default `12`) */
  columnGapPt?: number;
  /** Explicit variable key list for `multiVariableText` templates */
  variables?: string[];
  /** Required template variable paths validated via `validatePdfTemplateVariables` */
  requiredVariables?: string[];
  style?: IPdfTextStyle;
}

export interface IPdfImageElement extends IPdfPageElementBase {
  type: PdfElementType.IMAGE;
  src?: string;
  resourceId?: string;
  fit?: 'contain' | 'cover' | 'fill';
  /** 9-way object alignment within frame (`'center' | 'top' | 'bottom' | 'left' | 'right' | 'top-left' | 'top-right' | 'bottom-left' | 'bottom-right'`) */
  objectPosition?: string;
  /** Non-destructive display area crop inset ratios (`0..0.9` from each edge) */
  crop?: IPdfImageCrop;
  borderColor?: string;
  borderWidth?: number;
  borderRadius?: number;
}

export interface IPdfTableElement extends IPdfPageElementBase {
  type: PdfElementType.TABLE;
  columns: IPdfTableColumn[];
  /** Sample/static rows when no dynamic dataset rows are supplied */
  rows?: string[][];
  /** Official `univer*` or built-in table theme preset identifier */
  themeId?: string | null;
  /** Official 6-flag table theme region options (`firstRow`, `lastRow`, `bandedRows`, `bandedColumns`, `firstColumn`, `lastColumn`) */
  themeOptions?: IPdfTableThemeOptions;
  /** Whether to display and reserve space for the table header row (`true` by default) */
  showHead?: boolean;
  headerHeight?: number;
  rowHeight?: number;
  borderColor?: string;
  borderWidth?: number;
  /** Table grid line style (`'solid'` default, `'dashed'`, or `'dotted'`) */
  borderStyle?: PdfTableBorderStyle;
  /** Optional per-side cell border widths in PostScript points (`{ top, right, bottom, left }`) */
  borderWidths?: IPdfTableBorderWidths;
  /** Cell span merge descriptors (`row`, `col`, `rowSpan`, `colSpan`) */
  merges?: IPdfTableMerge[];
  /** Per-cell style overrides keyed by `'rowIndex:colIndex'` (e.g. `'0:1'`) */
  cellStyles?: Record<string, IPdfTableCellStyle>;
  stripedColor?: string;
  /** Alternating even/odd body row background fill color */
  zebraStripeColor?: string;
  /** Prevents a table header from rendering alone at the bottom of a page without at least one body row */
  avoidOrphanHeader?: boolean;
  /** Appends a per-page subtotal row at the bottom of each page aggregating only that page's rows */
  showPageSubtotal?: boolean;
  /** Label for the per-page subtotal row (default `'本页小计'`) */
  pageSubtotalLabel?: string;
  /** Appends a grand-total row at the end of the final page aggregating all rows across all pages */
  showGrandTotal?: boolean;
  /** Label for the grand-total row (default `'总计'`) */
  grandTotalLabel?: string;
  /** Repeat header row on continuation pages when paginated (`true` by default when `showHead !== false`) */
  repeatHeader?: boolean;
  /** Table overflow pagination mode (`'auto'` default, or `'none'` to clip to single-page capacity and emit `TABLE_OVERFLOW` diagnostic) */
  pagination?: 'auto' | 'none';
  /** Zebra stripe parity across continuation pages (`'continuous'` global row index default, or `'chunk'` per-page reset) */
  zebraParity?: 'continuous' | 'chunk';
  /** Optional table-level shrink-to-fit for overflowing cell text (`T6`) */
  autoFitFontSize?: boolean;
  /** Minimum shrunk font size in points when `autoFitFontSize` is enabled (default `6`) */
  minFontSize?: number;
  headerStyle?: IPdfTextStyle;
  bodyStyle?: IPdfTextStyle;
}

export interface IPdfQrCodeElement extends IPdfPageElementBase {
  type: PdfElementType.QRCODE;
  content: string;
  foregroundColor?: string;
  backgroundColor?: string;
}

export interface IPdfBarcodeElement extends IPdfPageElementBase {
  type: PdfElementType.BARCODE;
  content: string;
  barcodeFormat?: PdfBarcodeFormat;
  displayValue?: boolean;
  foregroundColor?: string;
  /** Optional explicit bar color alias (falls back to `foregroundColor`) */
  barColor?: string;
  /** Independent human-readable label text color (falls back to `foregroundColor`) */
  textColor?: string;
  backgroundColor?: string;
}

export interface IPdfSvgElement extends IPdfPageElementBase {
  type: PdfElementType.SVG;
  svgContent: string;
}

export interface IPdfCheckboxElement extends IPdfPageElementBase {
  type: PdfElementType.CHECKBOX;
  label: string;
  checked: boolean;
  style?: IPdfTextStyle;
}

export interface IPdfCircleMarkElement extends IPdfPageElementBase {
  type: PdfElementType.CIRCLE_MARK;
  checked?: boolean;
  content?: 'true' | 'false' | string;
  strokeColor?: string;
  strokeWidthMm?: number;
}

export interface IPdfDateTimeElement extends IPdfPageElementBase {
  type: PdfElementType.DATE_TIME;
  dateKind: PdfDateTimeKind;
  format: string;
  value: string;
  fontSize?: number;
  color?: string;
  backgroundColor?: string;
  align?: 'left' | 'center' | 'right';
  characterSpacing?: number;
  locale?: string;
  style?: IPdfTextStyle;
}

export interface IPdfRadioGroupElement extends IPdfPageElementBase {
  type: PdfElementType.RADIO_GROUP;
  options: string[];
  value: string;
  direction?: 'horizontal' | 'vertical';
  style?: IPdfTextStyle;
}

export interface IPdfSelectElement extends IPdfPageElementBase {
  type: PdfElementType.SELECT;
  options: string[];
  value: string;
  placeholder?: string;
  style?: IPdfTextStyle;
}

export interface IPdfShapeElement extends IPdfPageElementBase {
  type: PdfElementType.SHAPE;
  shapeType: 'rect' | 'line' | 'ellipse' | 'highlight';
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  borderRadius?: number;
  startArrow?: boolean;
  endArrow?: boolean;
  dashArray?: number[];
}

export interface IPdfLineElement extends IPdfPageElementBase {
  type: PdfElementType.LINE;
  strokeColor?: string;
  strokeWidth?: number;
  startArrow?: boolean;
  endArrow?: boolean;
  dashArray?: number[];
}

export interface IPdfEllipseElement extends IPdfPageElementBase {
  type: PdfElementType.ELLIPSE;
  strokeColor?: string;
  strokeWidth?: number;
  fillColor?: string;
  dashArray?: number[];
}

export interface IPdfPolygonPoint {
  /** Normalized X coordinate (0..1 relative to bounding box width) */
  x: number;
  /** Normalized Y coordinate (0..1 relative to bounding box height) */
  y: number;
}

export interface IPdfPolygonElement extends IPdfPageElementBase {
  type: PdfElementType.POLYGON;
  /** Explicit normalized vertices (0..1 relative to bounding box) */
  points?: IPdfPolygonPoint[];
  /** Regular polygon vertex count preset (e.g. 3, 5, 6, 8) when `points` is omitted */
  sides?: number;
  /** Optional star inner-radius ratio (0..1) when generating star presets */
  innerRadiusRatio?: number;
  strokeColor?: string;
  strokeWidth?: number;
  fillColor?: string;
  dashArray?: number[];
}

/**
 * Resolves normalized `0..1` vertices for an `IPdfPolygonElement`, supporting explicit `points`
 * or regular polygon / star presets via `sides` and `innerRadiusRatio`.
 */
export function resolvePolygonNormalizedPoints(
  points?: IPdfPolygonPoint[],
  sides?: number,
  innerRadiusRatio?: number
): IPdfPolygonPoint[] {
  if (Array.isArray(points) && points.length >= 3) {
    return points.map((p) => ({
      x: Math.round(Math.max(0, Math.min(1, Number(p.x) || 0)) * 10000) / 10000,
      y: Math.round(Math.max(0, Math.min(1, Number(p.y) || 0)) * 10000) / 10000,
    }));
  }
  const n = Math.max(3, Math.min(24, Math.floor(sides ?? 6)));
  const starRatio =
    innerRadiusRatio !== undefined && innerRadiusRatio > 0 && innerRadiusRatio < 1
      ? innerRadiusRatio
      : null;
  const totalVertices = starRatio ? n * 2 : n;
  const out: IPdfPolygonPoint[] = [];
  for (let i = 0; i < totalVertices; i++) {
    const angle = -Math.PI / 2 + (i * 2 * Math.PI) / totalVertices;
    const radius = starRatio && i % 2 === 1 ? 0.5 * starRatio : 0.5;
    out.push({
      x: Math.round((0.5 + radius * Math.cos(angle)) * 10000) / 10000,
      y: Math.round((0.5 + radius * Math.sin(angle)) * 10000) / 10000,
    });
  }
  return out;
}

export interface IPdfListElement extends IPdfPageElementBase {
  type: PdfElementType.LIST;
  listType: 'bullet' | 'ordered' | 'check' | 'unordered';
  presetId?: PdfListPresetId;
  /** Synchronized alias for `presetId` (`PdfListPresetId`) */
  listPreset?: PdfListPresetId;
  overflow?: 'clip' | 'expand';
  /** Starting sequence number for `'ordered'` lists (`1` by default) */
  startNumber?: number;
  /** Per-item nesting indentation level (`0..8`) */
  itemLevels?: number[];
  /** Optional per-item checklist task completion state */
  itemChecked?: boolean[];
  items: string[];
  style?: IPdfTextStyle;
}

export interface IPdfStampElement extends IPdfPageElementBase {
  type: PdfElementType.STAMP;
  stampShape?: 'oval' | 'circle' | 'rect' | 'pill';
  preset?: string;
  primaryText: string;
  secondaryText?: string;
  signer?: string;
  dateText?: string;
  svgContent?: string;
  color?: string;
}

export interface IPdfInkPoint {
  /** Normalized X (0..width in pt relative to element left) */
  x: number;
  /** Normalized Y (0..height in pt relative to element top) */
  y: number;
}

export interface IPdfInkElement extends IPdfPageElementBase {
  type: PdfElementType.INK;
  paths: IPdfInkPoint[][];
  strokeColor: string;
  strokeWidth: number;
}

export const PdfAnnotationType = {
  TEXT: 'text',
  POPUP: 'popup',
  LINK: 'link',
  FREE_TEXT: 'freeText',
  LINE: 'line',
  SQUARE: 'square',
  CIRCLE: 'circle',
  POLYGON: 'polygon',
  POLYLINE: 'polyline',
  HIGHLIGHT: 'highlight',
  UNDERLINE: 'underline',
  STRIKEOUT: 'strikeout',
  SQUIGGLY: 'squiggly',
  STAMP: 'stamp',
  INK: 'ink',
  FILE_ATTACHMENT: 'fileAttachment',
  WIDGET: 'widget',
  STICKY_NOTE: 'stickyNote',
} as const;

export type PdfAnnotationType = (typeof PdfAnnotationType)[keyof typeof PdfAnnotationType];

export interface IPdfAnnotationMarkupInput {
  color?: string;
  opacity?: number;
  quads?: readonly unknown[];
}

export interface IPdfAnnotationInkStroke {
  color?: string;
  width?: number;
  opacity?: number;
}

export interface IPdfAnnotationInkInput {
  paths: ReadonlyArray<ReadonlyArray<{ x: number; y: number }>>;
  stroke?: IPdfAnnotationInkStroke;
}

export type PdfAnnotationReviewStatus =
  | 'open'
  | 'accepted'
  | 'rejected'
  | 'completed'
  | 'cancelled';

export type PdfAnnotationStatus = PdfAnnotationReviewStatus | 'resolved';

export interface IPdfAnnotationReply {
  id: string;
  author: string;
  content: string;
  createdAt: string;
}

export interface IPdfCommentThread {
  id: string;
  pageId?: string;
  elementId?: string;
  author: string;
  content: string;
  createdAt?: string;
  reviewStatus?: PdfAnnotationReviewStatus;
  replies?: IPdfAnnotationReply[];
}

export interface IPdfAnnotationElement extends IPdfPageElementBase {
  type: PdfElementType.ANNOTATION;
  annotationType: PdfAnnotationType;
  color?: string;
  opacity?: number;
  author?: string;
  comment?: string;
  contents?: string;
  markup?: IPdfAnnotationMarkupInput;
  ink?: IPdfAnnotationInkInput;
  status?: PdfAnnotationStatus;
  reviewStatus?: PdfAnnotationReviewStatus;
  replies?: IPdfAnnotationReply[];
}

export interface IPdfSignatureElement extends IPdfPageElementBase {
  type: PdfElementType.SIGNATURE;
  label?: string;
  signerName?: string;
  signedAt?: string;
  reason?: string;
  signatureDataUri?: string;
  style?: IPdfTextStyle;
}

export interface IPdfRedactionElement extends IPdfPageElementBase {
  type: PdfElementType.REDACTION;
  fillColor?: string;
  overlayLabel?: string;
}

export type IPdfPageElement =
  | IPdfTextElement
  | IPdfListElement
  | IPdfImageElement
  | IPdfSvgElement
  | IPdfTableElement
  | IPdfQrCodeElement
  | IPdfBarcodeElement
  | IPdfShapeElement
  | IPdfLineElement
  | IPdfEllipseElement
  | IPdfPolygonElement
  | IPdfStampElement
  | IPdfInkElement
  | IPdfCheckboxElement
  | IPdfCircleMarkElement
  | IPdfRadioGroupElement
  | IPdfSelectElement
  | IPdfDateTimeElement
  | IPdfSignatureElement
  | IPdfAnnotationElement
  | IPdfRedactionElement;

export type IPdfElement = IPdfPageElement;

export interface IPdfNativeTextSpan {
  id: string;
  pageId: string;
  pageIndex: number;
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  fontSize: number;
  suppressed?: boolean;
  /** True when injected by OCR `searchable` mode so exporter emits invisible `3 Tr` searchable text */
  ocrSearchable?: boolean;
  confidence?: number;
}

export interface IPdfBookmarkItem {
  id: string;
  title: string;
  /** 0-based target page index */
  pageIndex: number;
  /** Optional vertical offset in pt from top of target page */
  topOffsetPt?: number;
  /** Optional vertical offset alias in pt from top of target page */
  topPt?: number;
  children?: IPdfBookmarkItem[];
}

export type PdfBatesPosition = 'topRight' | 'topLeft' | 'bottomRight' | 'bottomLeft';

export interface IPdfBatesConfig {
  enabled?: boolean;
  prefix?: string;
  suffix?: string;
  startNumber?: number;
  digits?: number;
  position?: PdfBatesPosition;
}

export interface IPdfHeaderFooterConfig {
  enabled?: boolean;
  headerLeft?: string;
  headerCenter?: string;
  headerRight?: string;
  footerLeft?: string;
  footerCenter?: string;
  footerRight?: string;
  fontSize?: number;
  color?: string;
  marginPt?: number;
  skipFirstPage?: boolean;
}

export interface IPdfWatermarkConfig {
  enabled?: boolean;
  text?: string;
  fontSize?: number;
  color?: string;
  opacity?: number;
  angle?: number;
  tiled?: boolean;
}

export interface IPdfAttachment {
  id: string;
  fileName: string;
  mimeType: string;
  dataBase64: string;
  description?: string;
}

export interface IPdfSecurityPermissionFlags {
  print?: boolean;
  highResPrint?: boolean;
  modify?: boolean;
  copy?: boolean;
  annotate?: boolean;
  fillForms?: boolean;
  assemble?: boolean;
}

export interface IPdfSecurityConfig {
  enabled?: boolean;
  /** Open password (user password) required to open the PDF */
  userPassword?: string;
  /** Permissions/master password (owner password) */
  ownerPassword?: string;
  /** Granular PDF Standard Security Handler permission flags */
  permissions?: IPdfSecurityPermissionFlags;
  /** RC4 encryption key length in bits (`40` for V=1/R=2, `128` default for PDF 1.4+ V=2/R=3) */
  keyLength?: 40 | 128;
}

export interface IPdfSecurityPermissions {
  openPasswordHash?: string;
  ownerPasswordHash?: string;
  allowPrint?: boolean;
  allowCopy?: boolean;
  allowModify?: boolean;
  allowAnnotate?: boolean;
}

export interface IPdfSignerInfo {
  signerName: string;
  certificateSubject?: string;
  certificateIssuer?: string;
  certificateSerial?: string;
  certificateFingerprintSha256?: string;
  reason?: string;
  location?: string;
  contactInfo?: string;
  signedAt?: string;
}

export interface IPdfSignatureEnvelope {
  version: 1;
  algorithm: 'SHA-256';
  contentDigestHex: string;
  envelopeDigestHex: string;
  signerName: string;
  certificateSubject: string;
  certificateIssuer: string;
  certificateSerial: string;
  certificateFingerprintSha256: string;
  reason?: string;
  location?: string;
  contactInfo?: string;
  signedAt: string;
}

export interface IPdfDurableEditState {
  /** Page ID -> Element ID -> Element definition */
  elementsByPage: Record<string, Record<string, IPdfPageElement>>;
  /** Page ID -> z-order Element ID array (bottom to top) */
  elementOrderByPage: Record<string, string[]>;
  /** Optional source object suppression list when editing imported PDFs */
  suppressedSourceIds?: string[];
  /** Extracted native text spans from imported base PDF pages */
  nativeTextSpansByPage?: Record<string, IPdfNativeTextSpan[]>;
}

export interface IPdfDatasetField {
  key: string;
  label: string;
  type: 'text' | 'number' | 'image' | 'qrcode' | 'barcode' | 'table';
  sampleValue?: unknown;
  /** Child columns if type === 'table' */
  columns?: Array<{ field: string; header: string; align?: 'left' | 'center' | 'right'; widthRatio?: number }>;
}

export interface IPdfDatasetSchema {
  code: string;
  name: string;
  fields: IPdfDatasetField[];
}

export interface IPdfUnitMetadata {
  datasets?: IPdfDatasetSchema[];
  sampleData?: Record<string, unknown>;
  /** Semi-transparent diagonal anti-tamper watermark text stamped across exported pages */
  watermarkText?: string;
  /** Structured watermark configuration */
  watermarkConfig?: IPdfWatermarkConfig;
  /** Structured page header & footer configuration */
  headerFooterConfig?: IPdfHeaderFooterConfig;
  /** Static overlay elements (`pdfme` `BlankPdf.staticSchema` parity) stamped on every physical output page */
  staticSchemaElements?: IPdfPageElement[];
  /** Default document color space emission mode (`'rgb'` default or `'cmyk'`) */
  colorType?: PdfColorSpaceType;
  /** Strip imported base PDF background on export/print (needle-printer physical pre-printed form mode) */
  excludeBasePdfOnExport?: boolean;
  /** Starting page number offset for `{{page}} / {{totalPages}}` tokens */
  startPageNumber?: number;
  /** Extracted native text spans from imported base PDF pages */
  nativeTextSpansByPage?: Record<string, IPdfNativeTextSpan[]>;
  /** Navigable PDF outline bookmark tree (`/Outlines`) */
  bookmarks?: IPdfBookmarkItem[];
  /** Automatic legal & archive Bates numbering configuration */
  batesConfig?: IPdfBatesConfig;
  /** Embedded file attachments (`/EmbeddedFiles`) */
  attachments?: IPdfAttachment[];
  /** Standard PDF password encryption & permission configuration (`/Standard` RC4) */
  security?: IPdfSecurityConfig;
  /** Document security & permission restrictions */
  securityPermissions?: IPdfSecurityPermissions;
  /** Digital signature SHA-256 envelope */
  signatureEnvelope?: IPdfSignatureEnvelope;
  /** Emit PDF/A-1b XMP Dublin Core metadata & `/OutputIntents` */
  pdfACompliant?: boolean;
  /** Emit PDF/UA `/MarkInfo << /Marked true >>` & `/StructTreeRoot` tagged accessibility tree */
  accessibilityTagged?: boolean;
  /** Alias for `accessibilityTagged`: emit PDF/UA tagged structure tree */
  taggedPdf?: boolean;
  /** Primary document natural language tag (BCP-47, e.g. `'zh-CN'` or `'en-US'`) */
  lang?: string;
  /** Optional threaded review comments */
  commentThreads?: IPdfCommentThread[];
  /** True after `sanitizePdfUnit` strips hidden metadata */
  sanitized?: boolean;
  [key: string]: unknown;
}

export type IPdfDocumentMetadata = IPdfUnitMetadata;

export interface IPdfDocumentShell {
  id: string;
  title?: string;
  pageDirectory?: Array<{ id: string; index: number; width: number; height: number }>;
  [key: string]: unknown;
}

export interface IPdfUnitFragmentIndex {
  pageFragmentIds?: Record<string, string>;
  sharedFragmentIds?: string[];
  assetIndexResourceId?: string;
  documentShellResourceId?: string;
}

export interface IPdfFragmentArtifactBinding {
  kind: string;
  fileId: string;
  mimeType?: string;
  byteLength?: number;
  checksum?: string;
}

export interface IPdfCapabilityReport {
  decisions: Array<Record<string, unknown>>;
  generatedAt?: string;
  generator?: string;
  metadata?: Record<string, unknown>;
}

/**
 * Core Univer PDF Unit Snapshot Contract (`IPdfUnitData` / `IPdfDocumentData`).
 * Decouples immutable `document` & `sourceDocumentRef` baseline from `editState` & `resourceBindings`.
 */
export interface IPdfUnitData {
  schema: typeof UNIVER_PDF_SCHEMA;
  schemaVersion: typeof UNIVER_PDF_SCHEMA_VERSION;
  id: string;
  rev: number;
  name: string;
  locale?: LocaleType;
  sourceDocumentRef?: IPdfSourceDocumentRef;
  document: IPdfDocument;
  documentShell?: IPdfDocumentShell;
  editState: IPdfDurableEditState;
  fragmentBindings?: Record<string, IPdfFragmentArtifactBinding>;
  capabilityReport?: IPdfCapabilityReport;
  fragmentIndex?: IPdfUnitFragmentIndex;
  /** Optional named PDF Optional Content Group (`/OCProperties`) layers */
  layers?: IPdfLayer[];
  /** Optional navigable PDF outline bookmark tree (`/Outlines`) */
  bookmarks?: IPdfBookmarkItem[];
  /** Optional embedded file attachments (`/Names /EmbeddedFiles`) */
  attachments?: IPdfAttachment[];
  /** Optional standard PDF password encryption & permissions (`/Standard` RC4) */
  security?: IPdfSecurityConfig;
  /** Optional document security & permission restrictions */
  securityPermissions?: IPdfSecurityPermissions;
  /** Optional deterministic SHA-256 digital signature envelope */
  signatureEnvelope?: IPdfSignatureEnvelope;
  /** Emit PDF/A-1b XMP Dublin Core metadata & `/OutputIntents` */
  pdfACompliant?: boolean;
  /** Emit PDF/UA `/MarkInfo << /Marked true >>` & `/StructTreeRoot` tagged accessibility tree */
  accessibilityTagged?: boolean;
  /** Optional in-memory saved version snapshots */
  versions?: IPdfVersionSnapshot[];
  resourceBindings?: Record<string, IPdfResourceBinding>;
  metadata?: IPdfUnitMetadata;
}

export type IPdfDocumentData = IPdfUnitData;

export interface IPdfVersionSnapshot {
  id: string;
  unitId: string;
  label: string;
  createdAt: string;
  summary?: string;
  snapshot: IPdfUnitData;
}
