import type { ICellData, IRange, IWorkbookData, IWorksheetData } from '@univerjs/core';
import type {
  ISheetChartDataLabels,
  ISheetChartErrorBarConfig,
  ISheetChartErrorBarsShorthand,
  ISheetChartSeries,
  ISheetChartTrendlineObject,
  ISheetFloatingChart,
  SheetChartDataLabelPosition,
  SheetChartLegendPosition,
  SheetChartLegendPositionInput,
  SheetChartTrendlineType,
  SheetFloatingChartType,
} from '../types/sheet-report';
import { colIndexToLetter, parseA1Range } from '../utils/sheet-dataset-engine';

/**
 * Native OOXML chart (`xl/charts/chartN.xml`) mapping for the common chart families that
 * `ISheetFloatingChart` can represent losslessly: column / bar / line (standard & smooth,
 * clustered / stacked / percent stacked) / area (standard / stacked / percent stacked),
 * pie and doughnut, with column- or row-oriented series, explicit `ISheetChartSeries[]`
 * (non-contiguous, cross-sheet, custom header `nameRef` or literal `name`, per-series color,
 * smooth curve, marker visibility), data labels (`<c:dLbls>`), multi-level category axes
 * (`<c:multiLvlStrRef>`), theme/preset/system colors + transforms (`lumMod`/`lumOff`/`tint`/`shade`),
 * and legend visibility/position.
 */

const EMU_PER_PIXEL = 9525;
const DEFAULT_COLUMN_WIDTH = 88;
const DEFAULT_ROW_HEIGHT = 24;
const MAX_COLUMN_INDEX = 16383;
const MAX_ROW_INDEX = 1048575;
const NS = '(?:[\\w-]+:)?';

const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const DRAWING_MAIN_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * Office default accent colors written explicitly into series / data points so consumers
 * that do not resolve theme-based automatic fills still render visible bars, lines, areas and slices.
 */
const DEFAULT_SERIES_COLORS = ['4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646'];

/**
 * Standard Office OOXML `<a:clrScheme>` fallback palette used when `xl/theme/theme1.xml` is absent.
 */
export const DEFAULT_XLSX_THEME_COLORS: Readonly<Record<string, string>> = Object.freeze({
  dk1: '#000000',
  lt1: '#FFFFFF',
  dk2: '#44546A',
  lt2: '#E7E6E6',
  accent1: '#4472C4',
  accent2: '#ED7D31',
  accent3: '#A5A5A5',
  accent4: '#FFC000',
  accent5: '#5B9BD5',
  accent6: '#70AD47',
  hlink: '#0563C1',
  folHlink: '#954F72',
  tx1: '#000000',
  bg1: '#FFFFFF',
  tx2: '#44546A',
  bg2: '#E7E6E6',
});

/** Common OOXML `ST_PresetColorVal` (`<a:prstClr val="..."/>`) hex lookup (lowercased keys) */
const OOXML_PRESET_COLORS: Readonly<Record<string, string>> = {
  aliceblue: 'F0F8FF',
  antiquewhite: 'FAEBD7',
  aqua: '00FFFF',
  aquamarine: '7FFFD4',
  azure: 'F0FFFF',
  beige: 'F5F5DC',
  bisque: 'FFE4C4',
  black: '000000',
  blanchedalmond: 'FFEBCD',
  blue: '0000FF',
  blueviolet: '8A2BE2',
  brown: 'A52A2A',
  burlywood: 'DEB887',
  cadetblue: '5F9EA0',
  chartreuse: '7FFF00',
  chocolate: 'D2691E',
  coral: 'FF7F50',
  cornflowerblue: '6495ED',
  cornsilk: 'FFF8DC',
  crimson: 'DC143C',
  cyan: '00FFFF',
  darkblue: '00008B',
  darkcyan: '008B8B',
  darkgoldenrod: 'B8860B',
  darkgray: 'A9A9A9',
  darkgreen: '006400',
  darkgrey: 'A9A9A9',
  darkkhaki: 'BDB76B',
  darkmagenta: '8B008B',
  darkolivegreen: '556B2F',
  darkorange: 'FF8C00',
  darkorchid: '9932CC',
  darkred: '8B0000',
  darksalmon: 'E9967A',
  darkseagreen: '8FBC8F',
  darkslateblue: '483D8B',
  darkslategray: '2F4F4F',
  darkslategrey: '2F4F4F',
  darkturquoise: '00CED1',
  darkviolet: '9400D3',
  deeppink: 'FF1493',
  deepskyblue: '00BFFF',
  dimgray: '696969',
  dimgrey: '696969',
  dkblue: '00008B',
  dkcyan: '008B8B',
  dkgoldenrod: 'B8860B',
  dkgray: 'A9A9A9',
  dkgreen: '006400',
  dkgrey: 'A9A9A9',
  dkkhaki: 'BDB76B',
  dkmagenta: '8B008B',
  dkolivegreen: '556B2F',
  dkorange: 'FF8C00',
  dkorchid: '9932CC',
  dkred: '8B0000',
  dksalmon: 'E9967A',
  dkseagreen: '8FBC8F',
  dkslateblue: '483D8B',
  dkslategray: '2F4F4F',
  dkslategrey: '2F4F4F',
  dkturquoise: '00CED1',
  dkviolet: '9400D3',
  dodgerblue: '1E90FF',
  firebrick: 'B22222',
  floralwhite: 'FFFAF0',
  forestgreen: '228B22',
  fuchsia: 'FF00FF',
  gainsboro: 'DCDCDC',
  ghostwhite: 'F8F8FF',
  gold: 'FFD700',
  goldenrod: 'DAA520',
  gray: '808080',
  green: '008000',
  greenyellow: 'ADFF2F',
  grey: '808080',
  honeydew: 'F0FFF0',
  hotpink: 'FF69B4',
  indianred: 'CD5C5C',
  indigo: '4B0082',
  ivory: 'FFFFF0',
  khaki: 'F0E68C',
  lavender: 'E6E6FA',
  lavenderblush: 'FFF0F5',
  lawngreen: '7CFC00',
  lemonchiffon: 'FFFACD',
  lightblue: 'ADD8E6',
  lightcoral: 'F08080',
  lightcyan: 'E0FFFF',
  lightgoldenrodyellow: 'FAFAD2',
  lightgray: 'D3D3D3',
  lightgreen: '90EE90',
  lightgrey: 'D3D3D3',
  lightpink: 'FFB6C1',
  lightsalmon: 'FFA07A',
  lightseagreen: '20B2AA',
  lightskyblue: '87CEFA',
  lightslategray: '778899',
  lightslategrey: '778899',
  lightsteelblue: 'B0C4DE',
  lightyellow: 'FFFFE0',
  lime: '00FF00',
  limegreen: '32CD32',
  linen: 'FAF0E6',
  ltblue: 'ADD8E6',
  ltcoral: 'F08080',
  ltcyan: 'E0FFFF',
  ltgoldenrodyellow: 'FAFAD2',
  ltgray: 'D3D3D3',
  ltgreen: '90EE90',
  ltgrey: 'D3D3D3',
  ltpink: 'FFB6C1',
  ltsalmon: 'FFA07A',
  ltseagreen: '20B2AA',
  ltskyblue: '87CEFA',
  ltslategray: '778899',
  ltslategrey: '778899',
  ltsteelblue: 'B0C4DE',
  ltyellow: 'FFFFE0',
  magenta: 'FF00FF',
  maroon: '800000',
  medaquamarine: '66CDAA',
  medblue: '0000CD',
  mediumaquamarine: '66CDAA',
  mediumblue: '0000CD',
  mediumorchid: 'BA55D3',
  mediumpurple: '9370DB',
  mediumseagreen: '3CB371',
  mediumslateblue: '7B68EE',
  mediumspringgreen: '00FA9A',
  mediumturquoise: '48D1CC',
  mediumvioletred: 'C71585',
  medorchid: 'BA55D3',
  medpurple: '9370DB',
  medseagreen: '3CB371',
  medslateblue: '7B68EE',
  medspringgreen: '00FA9A',
  medturquoise: '48D1CC',
  medvioletred: 'C71585',
  midnightblue: '191970',
  mintcream: 'F5FFFA',
  mistyrose: 'FFE4E1',
  moccasin: 'FFE4B5',
  navajowhite: 'FFDEAD',
  navy: '000080',
  oldlace: 'FDF5E6',
  olive: '808000',
  olivedrab: '6B8E23',
  orange: 'FFA500',
  orangered: 'FF4500',
  orchid: 'DA70D6',
  palegoldenrod: 'EEE8AA',
  palegreen: '98FB98',
  paleturquoise: 'AFEEEE',
  palevioletred: 'DB7093',
  papayawhip: 'FFEFD5',
  peachpuff: 'FFDAB9',
  peru: 'CD853F',
  pink: 'FFC0CB',
  plum: 'DDA0DD',
  powderblue: 'B0E0E6',
  purple: '800080',
  rebeccapurple: '663399',
  red: 'FF0000',
  rosybrown: 'BC8F8F',
  royalblue: '4169E1',
  saddlebrown: '8B4513',
  salmon: 'FA8072',
  sandybrown: 'F4A460',
  seagreen: '2E8B57',
  seashell: 'FFF5EE',
  sienna: 'A0522D',
  silver: 'C0C0C0',
  skyblue: '87CEEB',
  slateblue: '6A5ACD',
  slategray: '708090',
  slategrey: '708090',
  snow: 'FFFAFA',
  springgreen: '00FF7F',
  steelblue: '4682B4',
  tan: 'D2B48C',
  teal: '008080',
  thistle: 'D8BFD8',
  tomato: 'FF6347',
  turquoise: '40E0D0',
  violet: 'EE82EE',
  wheat: 'F5DEB3',
  white: 'FFFFFF',
  whitesmoke: 'F5F5F5',
  yellow: 'FFFF00',
  yellowgreen: '9ACD32',
};

const OOXML_SYSTEM_COLORS: Readonly<Record<string, string>> = {
  windowtext: '000000',
  window: 'FFFFFF',
  windowframe: '646464',
  menutext: '000000',
  menu: 'F0F0F0',
  menubar: 'F0F0F0',
  menuhighlight: '0078D7',
  captiontext: '000000',
  activecaption: '99B4D1',
  inactivecaption: 'BFCDDB',
  inactivecaptiontext: '000000',
  activeborder: 'B4B4B4',
  inactiveborder: 'F4F7FC',
  appworkspace: 'ABABAB',
  highlight: '0078D7',
  highlighttext: 'FFFFFF',
  hotlight: '0066CC',
  btntext: '000000',
  btnface: 'F0F0F0',
  btnshadow: 'A0A0A0',
  btnhighlight: 'FFFFFF',
  graytext: '6D6D6D',
  infotext: '000000',
  infobk: 'FFFFE1',
  scrollbar: 'C8C8C8',
  background: '000000',
  '3ddkshadow': '696969',
  '3dlight': 'E3E3E3',
};

const THEME_SLOTS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const;

const VALID_DLBL_POSITIONS = new Set<SheetChartDataLabelPosition>([
  'bestFit',
  'b',
  'ctr',
  'inBase',
  'inEnd',
  'l',
  'outEnd',
  'r',
  't',
]);

function defaultSeriesColor(index: number): string {
  return DEFAULT_SERIES_COLORS[index % DEFAULT_SERIES_COLORS.length];
}

function normalizeRgbHex6(raw: string | undefined): string | null {
  if (!raw) return null;
  const clean = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return clean.toUpperCase();
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return clean
      .split('')
      .map((ch) => ch + ch)
      .join('')
      .toUpperCase();
  }
  if (/^[0-9a-fA-F]{8}$/.test(clean)) return clean.slice(-6).toUpperCase();
  return null;
}

function rgbToHsl(r255: number, g255: number, b255: number): { h: number; s: number; l: number } {
  const r = r255 / 255;
  const g = g255 / 255;
  const b = b255 / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) {
    return { h: 0, s: 0, l };
  }
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === r) {
    h = ((g - b) / d + (g < b ? 6 : 0)) / 6;
  } else if (max === g) {
    h = ((b - r) / d + 2) / 6;
  } else {
    h = ((r - g) / d + 4) / 6;
  }
  return { h, s, l };
}

function hslToRgb(h: number, s: number, lInput: number): { r: number; g: number; b: number } {
  const l = Math.max(0, Math.min(1, lInput));
  const sClamped = Math.max(0, Math.min(1, s));
  if (sClamped === 0) {
    const gray = Math.round(l * 255);
    return { r: gray, g: gray, b: gray };
  }
  const hue2rgb = (p: number, q: number, tIn: number): number => {
    let t = tIn;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + sClamped) : l + sClamped - l * sClamped;
  const p = 2 * l - q;
  return {
    r: Math.round(hue2rgb(p, q, h + 1 / 3) * 255),
    g: Math.round(hue2rgb(p, q, h) * 255),
    b: Math.round(hue2rgb(p, q, h - 1 / 3) * 255),
  };
}

function parseOoxmlFixedPercent(rawVal: string | undefined): number | null {
  if (!rawVal) return null;
  const trimmed = rawVal.trim();
  if (trimmed.endsWith('%')) {
    const num = Number.parseFloat(trimmed.slice(0, -1));
    return Number.isFinite(num) ? num / 100 : null;
  }
  const num = Number(trimmed);
  return Number.isFinite(num) ? num / 100000 : null;
}

export interface IOoxmlColorTransformSpec {
  lumMod?: number;
  lumOff?: number;
  tint?: number;
  shade?: number;
}

/**
 * Applies DrawingML child color transforms (`<a:lumMod/>`, `<a:lumOff/>`, `<a:tint/>`, `<a:shade/>`)
 * in document order onto a 6-digit RGB hex color (`RRGGBB` or `#RRGGBB`), returning `#RRGGBB`.
 */
export function applyOoxmlColorTransforms(
  baseHex: string,
  transforms: string | IOoxmlColorTransformSpec | undefined
): string {
  const hex6 = normalizeRgbHex6(baseHex) ?? '000000';
  if (!transforms) {
    return `#${hex6}`;
  }
  const innerXml =
    typeof transforms === 'string'
      ? transforms
      : [
          transforms.lumMod !== undefined ? `<a:lumMod val="${transforms.lumMod}"/>` : '',
          transforms.lumOff !== undefined ? `<a:lumOff val="${transforms.lumOff}"/>` : '',
          transforms.tint !== undefined ? `<a:tint val="${transforms.tint}"/>` : '',
          transforms.shade !== undefined ? `<a:shade val="${transforms.shade}"/>` : '',
        ].join('');
  if (innerXml.trim() === '') {
    return `#${hex6}`;
  }
  let r = Number.parseInt(hex6.slice(0, 2), 16);
  let g = Number.parseInt(hex6.slice(2, 4), 16);
  let b = Number.parseInt(hex6.slice(4, 6), 16);

  const transformRe = new RegExp(
    `<${NS}(lumMod|lumOff|tint|shade)\\b[^>]*\\bval="([^"]*)"[^>]*/?>`,
    'g'
  );
  let hslState: { h: number; s: number; l: number } | null = null;
  const flushHsl = () => {
    if (hslState) {
      const rgb = hslToRgb(hslState.h, hslState.s, hslState.l);
      r = rgb.r;
      g = rgb.g;
      b = rgb.b;
      hslState = null;
    }
  };

  for (const m of innerXml.matchAll(transformRe)) {
    const kind = m[1];
    const factor = parseOoxmlFixedPercent(m[2]);
    if (factor === null) continue;
    if (kind === 'lumMod') {
      if (!hslState) hslState = rgbToHsl(r, g, b);
      hslState.l *= factor;
    } else if (kind === 'lumOff') {
      if (!hslState) hslState = rgbToHsl(r, g, b);
      hslState.l += factor;
    } else if (kind === 'shade') {
      flushHsl();
      const f = Math.max(0, Math.min(1, factor));
      r = Math.round(r * f);
      g = Math.round(g * f);
      b = Math.round(b * f);
    } else if (kind === 'tint') {
      flushHsl();
      const f = Math.max(0, Math.min(1, factor));
      r = Math.round(r * f + 255 * (1 - f));
      g = Math.round(g * f + 255 * (1 - f));
      b = Math.round(b * f + 255 * (1 - f));
    }
  }
  flushHsl();

  const toHex2 = (n: number) =>
    Math.max(0, Math.min(255, Math.round(n)))
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `#${toHex2(r)}${toHex2(g)}${toHex2(b)}`;
}

/**
 * Parses `xl/theme/theme1.xml` `<a:clrScheme>` slots (`dk1`, `lt1`, `dk2`, `lt2`, `accent1`..`accent6`,
 * `hlink`, `folHlink`) plus OOXML aliases (`tx1`->`dk1`, `bg1`->`lt1`, `tx2`->`dk2`, `bg2`->`lt2`),
 * falling back to `DEFAULT_XLSX_THEME_COLORS` when absent.
 */
export function parseXlsxThemeColors(themeXml?: string): Record<string, string> {
  const map: Record<string, string> = { ...DEFAULT_XLSX_THEME_COLORS };
  if (!themeXml) return map;
  const clrScheme = tagBlock(themeXml, 'clrScheme') ?? themeXml;

  for (const slot of THEME_SLOTS) {
    const slotInner = tagBlock(clrScheme, slot);
    if (!slotInner) continue;
    const srgb = slotInner.match(new RegExp(`<${NS}srgbClr\\b[^>]*\\bval="([0-9A-Fa-f]{6})"`))?.[1];
    if (srgb) {
      map[slot] = `#${srgb.toUpperCase()}`;
      continue;
    }
    const sysMatch = slotInner.match(new RegExp(`<${NS}sysClr\\b([^>]*)/?>`));
    if (sysMatch) {
      const attrs = sysMatch[1];
      const lastClr = attrs.match(/\blastClr="([0-9A-Fa-f]{6})"/)?.[1];
      const valName = attrs.match(/\bval="([^"]+)"/)?.[1]?.toLowerCase();
      const resolved = lastClr ?? (valName ? OOXML_SYSTEM_COLORS[valName] : undefined);
      if (resolved) {
        map[slot] = `#${resolved.toUpperCase()}`;
      }
    }
  }

  map.tx1 = map.dk1;
  map.bg1 = map.lt1;
  map.tx2 = map.dk2;
  map.bg2 = map.lt2;
  return map;
}

function resolveThemeSlotHex(
  slotRaw: string | undefined,
  themeColors?: Record<string, string>
): string | undefined {
  if (!slotRaw) return undefined;
  const theme = themeColors ?? DEFAULT_XLSX_THEME_COLORS;
  const direct = theme[slotRaw];
  if (direct) return normalizeRgbHex6(direct) ?? undefined;
  const lower = slotRaw.trim().toLowerCase();
  const aliasMap: Record<string, string> = {
    tx1: 'dk1',
    bg1: 'lt1',
    tx2: 'dk2',
    bg2: 'lt2',
  };
  const canonical = aliasMap[lower] ?? lower;
  for (const [k, v] of Object.entries(theme)) {
    if (k.toLowerCase() === canonical) {
      return normalizeRgbHex6(v) ?? undefined;
    }
  }
  return undefined;
}

interface IResolvedSolidFillResult {
  color?: string;
  isThemeOrTransformed?: boolean;
  droppedTag?: string;
}

function resolveSolidFillXml(
  solidFillInner: string | undefined,
  themeColors?: Record<string, string>
): IResolvedSolidFillResult {
  if (!solidFillInner) return {};
  const colorTagMatch = solidFillInner.match(
    new RegExp(
      `<${NS}(srgbClr|schemeClr|prstClr|sysClr|[A-Za-z]+Clr)\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NS}\\1>)`
    )
  );
  if (!colorTagMatch) return {};

  const tagName = colorTagMatch[1];
  const attrs = colorTagMatch[2] ?? '';
  const inner = colorTagMatch[3] ?? '';
  const hasTransform = Boolean(
    inner && new RegExp(`<${NS}(?:lumMod|lumOff|tint|shade)\\b`).test(inner)
  );

  if (tagName === 'srgbClr') {
    const val = attrs.match(/\bval="([0-9A-Fa-f]{6})"/)?.[1];
    if (!val) {
      return { droppedTag: `srgbClr(${attrs.trim()})` };
    }
    return {
      color: applyOoxmlColorTransforms(val, inner),
      isThemeOrTransformed: hasTransform,
    };
  }

  if (tagName === 'schemeClr') {
    const val = attrs.match(/\bval="([^"]+)"/)?.[1];
    const baseHex = resolveThemeSlotHex(val, themeColors);
    if (!baseHex) {
      return { droppedTag: `schemeClr(val="${val ?? ''}")` };
    }
    return {
      color: applyOoxmlColorTransforms(baseHex, inner),
      isThemeOrTransformed: true,
    };
  }

  if (tagName === 'prstClr') {
    const val = attrs.match(/\bval="([^"]+)"/)?.[1];
    const baseHex = val ? OOXML_PRESET_COLORS[val.trim().toLowerCase()] : undefined;
    if (!baseHex) {
      return { droppedTag: `prstClr(val="${val ?? ''}")` };
    }
    return {
      color: applyOoxmlColorTransforms(baseHex, inner),
      isThemeOrTransformed: true,
    };
  }

  if (tagName === 'sysClr') {
    const lastClr = attrs.match(/\blastClr="([0-9A-Fa-f]{6})"/)?.[1];
    const val = attrs.match(/\bval="([^"]+)"/)?.[1];
    const baseHex = lastClr ?? (val ? OOXML_SYSTEM_COLORS[val.trim().toLowerCase()] : undefined);
    if (!baseHex) {
      return { droppedTag: `sysClr(val="${val ?? ''}")` };
    }
    return {
      color: applyOoxmlColorTransforms(baseHex, inner),
      isThemeOrTransformed: true,
    };
  }

  return { droppedTag: tagName };
}

function solidFillXml(rgb: string): string {
  return `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
}

export const XLSX_CHART_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
export const XLSX_CHART_REL_TYPE = `${REL_NS}/chart`;

type NativeGrouping = 'clustered' | 'stacked' | 'percentStacked' | 'standard';

interface INativeChartSpec {
  group:
    | 'barChart'
    | 'lineChart'
    | 'areaChart'
    | 'pieChart'
    | 'doughnutChart'
    | 'scatterChart'
    | 'bubbleChart'
    | 'radarChart'
    | 'comboChart';
  barDir?: 'col' | 'bar';
  grouping?: NativeGrouping;
  defaultSmooth?: boolean;
}

const NATIVE_CHART_SPECS: Partial<Record<SheetFloatingChartType, INativeChartSpec>> = {
  column: { group: 'barChart', barDir: 'col', grouping: 'clustered' },
  columnStacked: { group: 'barChart', barDir: 'col', grouping: 'stacked' },
  columnPercentStacked: { group: 'barChart', barDir: 'col', grouping: 'percentStacked' },
  bar: { group: 'barChart', barDir: 'bar', grouping: 'clustered' },
  barStacked: { group: 'barChart', barDir: 'bar', grouping: 'stacked' },
  barPercentStacked: { group: 'barChart', barDir: 'bar', grouping: 'percentStacked' },
  line: { group: 'lineChart', grouping: 'standard' },
  lineStacked: { group: 'lineChart', grouping: 'stacked' },
  linePercentStacked: { group: 'lineChart', grouping: 'percentStacked' },
  lineSmooth: { group: 'lineChart', grouping: 'standard', defaultSmooth: true },
  lineStackedSmooth: { group: 'lineChart', grouping: 'stacked', defaultSmooth: true },
  linePercentStackedSmooth: { group: 'lineChart', grouping: 'percentStacked', defaultSmooth: true },
  area: { group: 'areaChart', grouping: 'standard' },
  areaStacked: { group: 'areaChart', grouping: 'stacked' },
  areaPercentStacked: { group: 'areaChart', grouping: 'percentStacked' },
  pie: { group: 'pieChart' },
  doughnut: { group: 'doughnutChart' },
  scatter: { group: 'scatterChart' },
  bubble: { group: 'bubbleChart' },
  radar: { group: 'radarChart' },
  combo: { group: 'comboChart' },
};

export const NATIVE_XLSX_CHART_TYPES: readonly SheetFloatingChartType[] = Object.freeze(
  Object.keys(NATIVE_CHART_SPECS) as SheetFloatingChartType[]
);

const LEGEND_POS_TO_OOXML: Record<SheetChartLegendPositionInput, string> = {
  right: 'r',
  top: 't',
  bottom: 'b',
  left: 'l',
  topRight: 'tr',
  r: 'r',
  t: 't',
  b: 'b',
  l: 'l',
  none: 'r',
};

const OOXML_TO_LEGEND_POS: Record<string, SheetChartLegendPosition> = {
  r: 'right',
  t: 'top',
  b: 'bottom',
  l: 'left',
  tr: 'topRight',
};

export function isXlsxNativeChartType(chartType: SheetFloatingChartType | undefined): boolean {
  if (!chartType) return false;
  if (chartType === 'dualAxis') return true;
  return Boolean(NATIVE_CHART_SPECS[chartType]);
}

function isOneDimensionalRange(range: IRange): boolean {
  return range.startColumn === range.endColumn || range.startRow === range.endRow;
}

export type XlsxChartBuildFailureCode =
  | 'CHART_REF_SHEET_MISSING'
  | 'UNSUPPORTED_CHART'
  | 'CHART_BUILD_SKIPPED';

export interface IXlsxChartBuildFailure {
  code: XlsxChartBuildFailureCode;
  message: string;
  ref?: string;
}

export type IXlsxChartBuildResult =
  | { ok: true; xml: string }
  | { ok: false; reason: IXlsxChartBuildFailure };

function findSheet(
  workbook: Partial<IWorkbookData> | null | undefined,
  idOrName: string | undefined
): Partial<IWorksheetData> | undefined {
  if (!idOrName || !workbook) return undefined;
  const sheets = workbook.sheets ?? {};
  if (sheets[idOrName]) return sheets[idOrName];
  return Object.values(sheets).find((sh) => sh?.name === idOrName || sh?.id === idOrName);
}

/**
 * Validates whether a template chart can be exported as a native OOXML chart against `workbook`.
 * Returns `null` when exportable, or a structured `IXlsxChartBuildFailure` (`UNSUPPORTED_CHART`,
 * `CHART_REF_SHEET_MISSING`, or `CHART_BUILD_SKIPPED`).
 */
export function validateXlsxChartExportability(
  chart: Partial<ISheetFloatingChart> | undefined,
  workbook?: Partial<IWorkbookData> | null
): IXlsxChartBuildFailure | null {
  if (!chart || !isXlsxNativeChartType(chart.chartType)) {
    return {
      code: 'UNSUPPORTED_CHART',
      message: `图表类型 ${chart?.chartType ?? 'unknown'} 暂不支持原生 OOXML 图表导出`,
    };
  }

  const checkSheetExists = (
    sheetName: string | undefined,
    rawRef: string
  ): IXlsxChartBuildFailure | null => {
    if (!workbook || sheetName === undefined) return null;
    if (!findSheet(workbook, sheetName)) {
      return {
        code: 'CHART_REF_SHEET_MISSING',
        message: `图表数据引用指向不存在的工作表 "${sheetName}": ${rawRef}`,
        ref: rawRef,
      };
    }
    return null;
  };

  if (workbook && chart.sourceSheetId && chart.sourceSheetId.trim() !== '') {
    if (!findSheet(workbook, chart.sourceSheetId)) {
      return {
        code: 'CHART_REF_SHEET_MISSING',
        message: `图表 sourceSheetId 指向不存在的工作表 "${chart.sourceSheetId}"`,
        ref: chart.sourceSheetId,
      };
    }
  }

  const rawDataRange = (chart as { dataRange?: string }).dataRange;
  if (typeof rawDataRange === 'string' && rawDataRange.trim() !== '') {
    const parsedData = parseQualifiedRangeRef(rawDataRange);
    if (!parsedData) {
      return {
        code: 'CHART_BUILD_SKIPPED',
        message: `图表 dataRange 引用无效: ${rawDataRange}`,
        ref: rawDataRange,
      };
    }
    const missingData = checkSheetExists(parsedData.sheetName, rawDataRange);
    if (missingData) return missingData;
  }

  if (Array.isArray(chart.series) && chart.series.length > 0) {
    for (const s of chart.series) {
      if (!s || typeof s.valueRange !== 'string' || s.valueRange.trim() === '') {
        return {
          code: 'CHART_BUILD_SKIPPED',
          message: '图表系列缺少有效的 valueRange',
          ref: s?.valueRange,
        };
      }
      const val = parseQualifiedRangeRef(s.valueRange);
      if (!val || !isOneDimensionalRange(val.range)) {
        return {
          code: 'CHART_BUILD_SKIPPED',
          message: `图表系列 valueRange 无效或不是一维区间: ${s.valueRange}`,
          ref: s.valueRange,
        };
      }
      const missingVal = checkSheetExists(val.sheetName, s.valueRange);
      if (missingVal) return missingVal;

      const rawCat = s.categoryRange !== undefined ? s.categoryRange : chart.categoryRange;
      if (rawCat && rawCat.trim() !== '') {
        const cat = parseQualifiedRangeRef(rawCat);
        if (!cat) {
          return {
            code: 'CHART_BUILD_SKIPPED',
            message: `图表分类区间 categoryRange 无效: ${rawCat}`,
            ref: rawCat,
          };
        }
        const missingCat = checkSheetExists(cat.sheetName, rawCat);
        if (missingCat) return missingCat;
      }

      if (typeof s.nameRef === 'string' && s.nameRef.trim() !== '') {
        const tx = parseQualifiedRangeRef(s.nameRef);
        if (!tx) {
          return {
            code: 'CHART_BUILD_SKIPPED',
            message: `图表系列标题引用 nameRef 无效: ${s.nameRef}`,
            ref: s.nameRef,
          };
        }
        const missingTx = checkSheetExists(tx.sheetName, s.nameRef);
        if (missingTx) return missingTx;
      }
    }
    return null;
  }

  const effectiveValRange =
    chart.valueRange && chart.valueRange.trim() !== '' ? chart.valueRange : rawDataRange;
  if (!effectiveValRange || effectiveValRange.trim() === '') {
    return {
      code: 'CHART_BUILD_SKIPPED',
      message: '图表缺少有效的 valueRange 数据区间',
      ref: chart.valueRange,
    };
  }
  const valParsed = parseQualifiedRangeRef(effectiveValRange);
  if (!valParsed) {
    return {
      code: 'CHART_BUILD_SKIPPED',
      message: `图表 valueRange 无效: ${effectiveValRange}`,
      ref: effectiveValRange,
    };
  }
  const missingVal = checkSheetExists(valParsed.sheetName, effectiveValRange);
  if (missingVal) return missingVal;

  if (chart.categoryRange && chart.categoryRange.trim() !== '') {
    const catParsed = parseQualifiedRangeRef(chart.categoryRange);
    if (!catParsed) {
      return {
        code: 'CHART_BUILD_SKIPPED',
        message: `图表 categoryRange 无效: ${chart.categoryRange}`,
        ref: chart.categoryRange,
      };
    }
    const missingCat = checkSheetExists(catParsed.sheetName, chart.categoryRange);
    if (missingCat) return missingCat;
  }

  return null;
}

/** Whether a template chart is written as a native XLSX chart by the browser exporter */
export function isXlsxNativeExportableChart(
  chart: Partial<ISheetFloatingChart> | undefined,
  workbook?: Partial<IWorkbookData> | null
): boolean {
  return validateXlsxChartExportability(chart, workbook) === null;
}

function escapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function unescapeXml(str: string): string {
  return str
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

function tagBlock(xml: string | undefined, name: string): string | undefined {
  if (!xml) return undefined;
  return xml.match(new RegExp(`<${NS}${name}\\b[^>]*>([\\s\\S]*?)</${NS}${name}>`))?.[1];
}

function tagVal(xml: string | undefined, name: string): string | undefined {
  if (!xml) return undefined;
  return xml.match(new RegExp(`<${NS}${name}\\b[^>]*\\bval="([^"]*)"`))?.[1];
}

/**
 * Parses an OOXML `CT_Boolean` element (`<c:smooth/>` without `@val` defaults to `true`;
 * `val="1"|"true"` -> `true`; `val="0"|"false"` -> `false`; absent tag -> `undefined`).
 */
function parseOoxmlBoolTag(xml: string | undefined, name: string): boolean | undefined {
  if (!xml) return undefined;
  const m = xml.match(new RegExp(`<${NS}${name}\\b([^>]*)(?:/>|>[\\s\\S]*?</${NS}${name}>)`));
  if (!m) return undefined;
  const valMatch = m[1].match(/\bval="([^"]*)"/);
  if (!valMatch) return true;
  const v = valMatch[1].trim().toLowerCase();
  if (v === '0' || v === 'false') return false;
  if (v === '1' || v === 'true') return true;
  return Boolean(v);
}

function refFormula(block: string | undefined): string | undefined {
  const f = block?.match(new RegExp(`<${NS}f>([\\s\\S]*?)</${NS}f>`))?.[1];
  return f ? unescapeXml(f).trim() : undefined;
}

export interface IQualifiedRange {
  sheetName?: string;
  range: IRange;
}

function stripOuterParens(raw: string): string {
  let trimmed = raw.trim();
  while (trimmed.startsWith('(') && trimmed.endsWith(')')) {
    let depth = 0;
    let inQuotes = false;
    let wrapsAll = true;
    for (let i = 0; i < trimmed.length; i++) {
      const ch = trimmed[i];
      if (ch === "'") {
        inQuotes = !inQuotes;
      } else if (!inQuotes) {
        if (ch === '(') depth++;
        else if (ch === ')') {
          depth--;
          if (depth === 0 && i < trimmed.length - 1) {
            wrapsAll = false;
            break;
          }
        }
      }
    }
    if (!wrapsAll || depth !== 0) break;
    trimmed = trimmed.slice(1, -1).trim();
  }
  return trimmed;
}

/** Parses `'Sheet 1'!$A$2:$A$9`, `('Sheet 1'!$A$2:$A$9)`, `Sheet1!B2` or `B2:C9` (single area only) */
export function parseQualifiedRangeRef(ref: string | undefined): IQualifiedRange | null {
  if (!ref) return null;
  const trimmed = stripOuterParens(ref);
  if (!trimmed) return null;
  const m = trimmed.match(/^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/);
  const sheetName = m ? (m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]) : undefined;
  const range = parseA1Range(m ? m[3] : trimmed);
  return range ? { sheetName, range } : null;
}

export function formatQualifiedRangeRef(sheetName: string | undefined, range: IRange): string {
  const start = `$${colIndexToLetter(range.startColumn)}$${range.startRow + 1}`;
  const end = `$${colIndexToLetter(range.endColumn)}$${range.endRow + 1}`;
  const a1 = start === end ? start : `${start}:${end}`;
  return sheetName ? `'${sheetName.replace(/'/g, "''")}'!${a1}` : a1;
}

export interface IXlsxChartParseWarning {
  code: 'CHART_THEME_COLOR_DROPPED' | 'CHART_ELEMENT_DROPPED';
  message: string;
  count?: number;
}

export interface IXlsxChartParseOptions {
  themeColors?: Record<string, string>;
  warningsOut?: IXlsxChartParseWarning[];
}

export interface IXlsxChartPartInfo {
  chartType: SheetFloatingChartType;
  title: string;
  categoryRange: string;
  valueRange: string;
  palette?: string[];
  smooth?: boolean;
  showLegend?: boolean;
  legendPosition?: SheetChartLegendPosition;
  legendOverlay?: boolean;
  seriesOrientation?: 'columns' | 'rows';
  hasSeriesHeader?: boolean;
  series?: ISheetChartSeries[];
  secondarySeriesIndices?: number[];
  comboLineSeriesIndices?: number[];
  trendline?: ISheetChartTrendlineObject;
  errorBars?: ISheetChartErrorBarsShorthand;
  dataLabels?: ISheetChartDataLabels;
  showDataLabels?: boolean;
  multiLevelCategoryAxis?: boolean;
  multiLevelCategories?: boolean;
  plotVisibleOnly?: boolean;
  yAxisScale?: 'log';
  logBase?: number;
  valueAxisScale?: 'linear' | 'log';
  valueAxisLogBase?: number;
  radarFill?: boolean;
}

function parseOoxmlDataLabels(
  dLblsBlock: string | undefined,
  allowAllFalseOverride = false
): ISheetChartDataLabels | undefined {
  if (!dLblsBlock) return undefined;
  const withoutDLbl = dLblsBlock.replace(
    new RegExp(`<${NS}dLbl\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${NS}dLbl>)`, 'g'),
    ''
  );
  if (parseOoxmlBoolTag(withoutDLbl, 'delete') === true) {
    return undefined;
  }
  const showVal = parseOoxmlBoolTag(withoutDLbl, 'showVal');
  const showCatName = parseOoxmlBoolTag(withoutDLbl, 'showCatName');
  const showSerName = parseOoxmlBoolTag(withoutDLbl, 'showSerName');
  const showPercent = parseOoxmlBoolTag(withoutDLbl, 'showPercent');
  const showLegendKey = parseOoxmlBoolTag(withoutDLbl, 'showLegendKey');
  const rawPos = tagVal(withoutDLbl, 'dLblPos') as SheetChartDataLabelPosition | undefined;
  const position = rawPos && VALID_DLBL_POSITIONS.has(rawPos) ? rawPos : undefined;

  const hasAnyTrue =
    showVal === true ||
    showCatName === true ||
    showSerName === true ||
    showPercent === true ||
    showLegendKey === true;
  const hasAnyDefined =
    showVal !== undefined ||
    showCatName !== undefined ||
    showSerName !== undefined ||
    showPercent !== undefined ||
    showLegendKey !== undefined;

  if (!hasAnyTrue && !position && !(allowAllFalseOverride && hasAnyDefined)) {
    return undefined;
  }

  const out: ISheetChartDataLabels = {};
  if (showVal !== undefined) out.showVal = showVal;
  if (showCatName !== undefined) out.showCatName = showCatName;
  if (showSerName !== undefined) out.showSerName = showSerName;
  if (showPercent !== undefined) out.showPercent = showPercent;
  if (showLegendKey !== undefined) out.showLegendKey = showLegendKey;
  if (position !== undefined) out.position = position;
  return out;
}

function buildOoxmlDataLabelsXml(dl: ISheetChartDataLabels | undefined): string {
  if (!dl) return '';
  const posXml =
    dl.position && VALID_DLBL_POSITIONS.has(dl.position)
      ? `<c:dLblPos val="${dl.position}"/>`
      : '';
  return `<c:dLbls>${posXml}<c:showLegendKey val="${dl.showLegendKey ? 1 : 0}"/><c:showVal val="${dl.showVal ? 1 : 0}"/><c:showCatName val="${dl.showCatName ? 1 : 0}"/><c:showSerName val="${dl.showSerName ? 1 : 0}"/><c:showPercent val="${dl.showPercent ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>`;
}

function buildOoxmlTrendlineXml(
  rawTrendline: SheetChartTrendlineType | ISheetChartTrendlineObject | undefined
): string {
  if (!rawTrendline || rawTrendline === 'none') return '';
  const spec: ISheetChartTrendlineObject =
    typeof rawTrendline === 'string' ? { type: rawTrendline } : rawTrendline;
  const ooxmlType =
    spec.type === 'linear'
      ? 'linear'
      : spec.type === 'exponential'
        ? 'exp'
        : spec.type === 'polynomial'
          ? 'poly'
          : spec.type === 'movingAvg' || spec.type === 'movingAverage'
            ? 'movAvg'
            : null;
  if (!ooxmlType) return '';
  const orderXml =
    ooxmlType === 'poly'
      ? `<c:order val="${Math.max(2, Math.min(6, Math.round(Number(spec.order) || 2)))}"/>`
      : '';
  const periodXml =
    ooxmlType === 'movAvg'
      ? `<c:period val="${Math.max(2, Math.round(Number(spec.period) || 2))}"/>`
      : '';
  const dispRSqrXml = `<c:dispRSqr val="${spec.displayRSqr ? 1 : 0}"/>`;
  const dispEqXml = `<c:dispEq val="${spec.displayEquation ? 1 : 0}"/>`;
  return `<c:trendline><c:trendlineType val="${ooxmlType}"/>${orderXml}${periodXml}${dispRSqrXml}${dispEqXml}</c:trendline>`;
}

function parseOoxmlTrendlineBlock(
  trendlineBlock: string
): ISheetChartTrendlineObject | null {
  const rawType = tagVal(trendlineBlock, 'trendlineType');
  let type: ISheetChartTrendlineObject['type'] | null = null;
  if (rawType === 'linear') type = 'linear';
  else if (rawType === 'exp') type = 'exponential';
  else if (rawType === 'poly') type = 'polynomial';
  else if (rawType === 'movAvg') type = 'movingAvg';
  if (!type) return null;

  const out: ISheetChartTrendlineObject = { type };
  if (type === 'polynomial') {
    const ord = Number(tagVal(trendlineBlock, 'order'));
    out.order = Number.isFinite(ord) && ord >= 2 ? ord : 2;
  }
  if (type === 'movingAvg') {
    const per = Number(tagVal(trendlineBlock, 'period'));
    out.period = Number.isFinite(per) && per >= 2 ? per : 2;
  }
  const dispEq = parseOoxmlBoolTag(trendlineBlock, 'dispEq');
  const dispRSqr = parseOoxmlBoolTag(trendlineBlock, 'dispRSqr');
  if (dispEq !== undefined) out.displayEquation = dispEq;
  if (dispRSqr !== undefined) out.displayRSqr = dispRSqr;
  return out;
}

function buildOoxmlErrorBarsXml(
  rawErrBars: ISheetChartErrorBarConfig[] | ISheetChartErrorBarsShorthand | undefined,
  serIdx: number
): string {
  if (!rawErrBars) return '';
  const mapValType = (vt: string): 'percentage' | 'fixedVal' | 'stdDev' => {
    if (vt === 'percentage') return 'percentage';
    if (vt === 'stdDev' || vt === 'stdev') return 'stdDev';
    return 'fixedVal';
  };
  if (Array.isArray(rawErrBars)) {
    return rawErrBars
      .filter((eb) => eb.seriesIndex === serIdx || eb.seriesIndex === undefined)
      .map((eb) => {
        const vt = mapValType(eb.valueType);
        const valTag =
          eb.value !== undefined && Number.isFinite(Number(eb.value))
            ? `<c:val val="${Number(eb.value)}"/>`
            : vt === 'percentage'
              ? '<c:val val="10"/>'
              : vt === 'stdDev'
                ? '<c:val val="1"/>'
                : '<c:val val="5"/>';
        return `<c:errBars><c:errDir val="${eb.direction ?? 'y'}"/><c:errBarType val="${eb.type ?? 'both'}"/><c:errValType val="${vt}"/><c:noEndCap val="0"/>${valTag}</c:errBars>`;
      })
      .join('');
  }
  const vt = mapValType(rawErrBars.type);
  const defaultVal = vt === 'percentage' ? 10 : vt === 'stdDev' ? 1 : 5;
  const numVal =
    rawErrBars.value !== undefined && Number.isFinite(Number(rawErrBars.value))
      ? Number(rawErrBars.value)
      : defaultVal;
  return `<c:errBars><c:errDir val="${rawErrBars.direction ?? 'y'}"/><c:errBarType val="${rawErrBars.barType ?? 'both'}"/><c:errValType val="${vt}"/><c:noEndCap val="0"/><c:val val="${numVal}"/></c:errBars>`;
}

function parseOoxmlErrorBarsBlock(
  errBarsBlock: string
): ISheetChartErrorBarsShorthand | null {
  const rawVt = tagVal(errBarsBlock, 'errValType');
  if (rawVt !== 'percentage' && rawVt !== 'fixedVal' && rawVt !== 'stdDev') {
    return null;
  }
  const out: ISheetChartErrorBarsShorthand = { type: rawVt };
  const rawVal = tagVal(errBarsBlock, 'val');
  if (rawVal !== undefined) {
    const num = Number(rawVal);
    if (Number.isFinite(num)) out.value = num;
  }
  return out;
}

function resolveChartType(group: string, groupXmlWithoutSer: string): SheetFloatingChartType | null {
  if (group === 'pieChart') return 'pie';
  if (group === 'doughnutChart') return 'doughnut';
  if (group === 'scatterChart') return 'scatter';
  if (group === 'bubbleChart') return 'bubble';
  if (group === 'radarChart') return 'radar';
  const grouping =
    tagVal(groupXmlWithoutSer, 'grouping') ?? (group === 'barChart' ? 'clustered' : 'standard');
  const suffix =
    grouping === 'stacked'
      ? 'Stacked'
      : grouping === 'percentStacked'
        ? 'PercentStacked'
        : grouping === 'clustered' || grouping === 'standard'
          ? ''
          : null;
  if (suffix === null) return null;
  if (group === 'barChart') {
    const base = tagVal(groupXmlWithoutSer, 'barDir') === 'bar' ? 'bar' : 'column';
    return `${base}${suffix}` as SheetFloatingChartType;
  }
  if (group === 'lineChart') return `line${suffix}` as SheetFloatingChartType;
  if (group === 'areaChart') return `area${suffix}` as SheetFloatingChartType;
  return null;
}

type ParsedSeriesTx =
  | { kind: 'none' }
  | { kind: 'ref'; parsed: IQualifiedRange; ref: string }
  | { kind: 'literal'; text: string };

interface IParsedOoxmlSeries {
  order: number;
  val: IQualifiedRange;
  valRef: string;
  cat: IQualifiedRange | null;
  catRef: string;
  bubbleSize?: IQualifiedRange | null;
  bubbleSizeRef?: string;
  isMultiLvlCat: boolean;
  tx: ParsedSeriesTx;
  color?: string;
  colorFromThemeOrTransform?: boolean;
  rawSmooth?: boolean;
  showMarker?: boolean;
  dataLabels?: ISheetChartDataLabels;
  dPtColors?: string[];
  dPtFromThemeOrTransform?: boolean;
  fromComboLine?: boolean;
  fromSecondaryAxis?: boolean;
}

function extractPrimarySolidFillFromSpPr(
  spPrXml: string | undefined,
  preferLineStroke: boolean
): string | undefined {
  if (!spPrXml) return undefined;
  const lnBlock = tagBlock(spPrXml, 'ln');
  const spPrWithoutLn = spPrXml.replace(
    new RegExp(`<${NS}ln\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${NS}ln>)`, 'g'),
    ''
  );
  if (preferLineStroke) {
    return tagBlock(lnBlock, 'solidFill') ?? tagBlock(spPrWithoutLn, 'solidFill');
  }
  return tagBlock(spPrWithoutLn, 'solidFill') ?? tagBlock(lnBlock, 'solidFill');
}

/**
 * Maps one native chart part into the neutral `ISheetFloatingChart` shape.
 * Returns `null` (caller keeps `UNSUPPORTED_CHART`) for combo/secondary-axis plots, 3D or other
 * unsupported families, 2D series `<c:val>` ranges, or multi-area union references.
 */
export function parseXlsxChartPart(
  chartXml: string,
  options?: IXlsxChartParseOptions
): IXlsxChartPartInfo | null {
  const chartBody = tagBlock(chartXml, 'chart');
  const plotArea = tagBlock(chartBody, 'plotArea');
  if (!chartBody || !plotArea) return null;

  const groupMatches = Array.from(
    plotArea.matchAll(new RegExp(`<${NS}(\\w+Chart)\\b[^>]*>([\\s\\S]*?)</${NS}\\1>`, 'g'))
  );
  if (groupMatches.length === 0 || groupMatches.length > 2) return null;

  const isCombo =
    groupMatches.length === 2 &&
    new Set(groupMatches.map((m) => m[1])).has('barChart') &&
    new Set(groupMatches.map((m) => m[1])).has('lineChart');
  if (groupMatches.length === 2 && !isCombo) return null;

  // Identify any secondary right value axes (`axPos val="r"` or `crosses val="max"`)
  const secondaryAxisIds = new Set<string>();
  for (const valAxMatch of plotArea.matchAll(
    new RegExp(`<${NS}valAx\\b[^>]*>([\\s\\S]*?)</${NS}valAx>`, 'g')
  )) {
    const axBody = valAxMatch[1];
    const axId = tagVal(axBody, 'axId');
    const axPos = tagVal(axBody, 'axPos');
    const crosses = tagVal(axBody, 'crosses');
    if (axId && (axPos === 'r' || crosses === 'max')) {
      secondaryAxisIds.add(axId);
    }
  }

  const primaryGroup = groupMatches[0][1];
  const primaryGroupXml = groupMatches[0][2];
  const primaryGroupXmlWithoutSer = primaryGroupXml.replace(
    new RegExp(`<${NS}ser\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${NS}ser>)`, 'g'),
    ''
  );
  const chartType: SheetFloatingChartType | null = isCombo
    ? 'combo'
    : resolveChartType(primaryGroup, primaryGroupXmlWithoutSer);
  if (!chartType) return null;

  const radarStyle =
    primaryGroup === 'radarChart' ? tagVal(primaryGroupXmlWithoutSer, 'radarStyle') : undefined;
  const radarFill = radarStyle === 'marker' ? false : undefined;

  let groupDataLabels: ISheetChartDataLabels | undefined;
  let droppedTrendlines = 0;
  let droppedErrBars = 0;
  let parsedTrendline: ISheetChartTrendlineObject | undefined;
  let parsedErrorBars: ISheetChartErrorBarsShorthand | undefined;
  const droppedColors: string[] = [];

  const parsedSeries: IParsedOoxmlSeries[] = [];
  let serXmlIdx = 0;

  for (const gm of groupMatches) {
    const group = gm[1];
    const groupXml = gm[2];
    const groupXmlWithoutSer = groupXml.replace(
      new RegExp(`<${NS}ser\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${NS}ser>)`, 'g'),
      ''
    );
    const groupSmooth =
      group === 'lineChart' || group === 'scatterChart'
        ? parseOoxmlBoolTag(groupXmlWithoutSer, 'smooth') ??
          (group === 'scatterChart' &&
          (tagVal(groupXmlWithoutSer, 'scatterStyle') ?? '').startsWith('smooth')
            ? true
            : undefined)
        : undefined;
    const groupMarker =
      group === 'lineChart' ? parseOoxmlBoolTag(groupXmlWithoutSer, 'marker') : undefined;
    const gDLbls = parseOoxmlDataLabels(tagBlock(groupXmlWithoutSer, 'dLbls'), false);
    if (!groupDataLabels && gDLbls) {
      groupDataLabels = gDLbls;
    }
    const groupAxIds = Array.from(
      groupXmlWithoutSer.matchAll(new RegExp(`<${NS}axId\\b[^>]*\\bval="([^"]+)"`, 'g'))
    ).map((m) => m[1]);
    const groupUsesSecondaryAxis = groupAxIds.some((id) => secondaryAxisIds.has(id));

    for (const serMatch of groupXml.matchAll(
      new RegExp(`<${NS}ser\\b[^>]*>([\\s\\S]*?)</${NS}ser>`, 'g')
    )) {
      const ser = serMatch[1];
      const orderRaw = Number(tagVal(ser, 'order'));
      const order = Number.isFinite(orderRaw) ? orderRaw : serXmlIdx;
      serXmlIdx++;

      for (const tlMatch of ser.matchAll(
        new RegExp(`<${NS}trendline\\b[^>]*>([\\s\\S]*?)</${NS}trendline>`, 'g')
      )) {
        const tl = parseOoxmlTrendlineBlock(tlMatch[1]);
        if (tl) {
          if (!parsedTrendline) parsedTrendline = tl;
        } else {
          droppedTrendlines++;
        }
      }
      for (const ebMatch of ser.matchAll(
        new RegExp(`<${NS}errBars\\b[^>]*>([\\s\\S]*?)</${NS}errBars>`, 'g')
      )) {
        const eb = parseOoxmlErrorBarsBlock(ebMatch[1]);
        if (eb) {
          if (!parsedErrorBars) parsedErrorBars = eb;
        } else {
          droppedErrBars++;
        }
      }

      const isXY = group === 'scatterChart' || group === 'bubbleChart';
      const valBlock = isXY ? (tagBlock(ser, 'yVal') ?? tagBlock(ser, 'val')) : tagBlock(ser, 'val');
      const val = parseQualifiedRangeRef(refFormula(valBlock));
      if (!val || !isOneDimensionalRange(val.range)) return null;
      const valRef = formatQualifiedRangeRef(val.sheetName, val.range);

      const catBlock = isXY ? (tagBlock(ser, 'xVal') ?? tagBlock(ser, 'cat')) : tagBlock(ser, 'cat');
      let cat: IQualifiedRange | null = null;
      let catRef = '';
      let isMultiLvlCat = false;
      if (catBlock) {
        const multiLvlBlock = tagBlock(catBlock, 'multiLvlStrRef');
        if (multiLvlBlock !== undefined) {
          isMultiLvlCat = true;
        }
        const catFormula = refFormula(multiLvlBlock ?? catBlock);
        if (catFormula !== undefined) {
          cat = parseQualifiedRangeRef(catFormula);
          if (!cat) return null;
          catRef = formatQualifiedRangeRef(cat.sheetName, cat.range);
        }
      }

      let bubbleSize: IQualifiedRange | null = null;
      let bubbleSizeRef: string | undefined;
      if (group === 'bubbleChart') {
        const bBlock = tagBlock(ser, 'bubbleSize');
        const bFormula = refFormula(bBlock);
        if (bFormula !== undefined) {
          bubbleSize = parseQualifiedRangeRef(bFormula);
          if (bubbleSize) {
            bubbleSizeRef = formatQualifiedRangeRef(bubbleSize.sheetName, bubbleSize.range);
          }
        }
      }

      const dPtColors: string[] = [];
      let dPtFromThemeOrTransform = false;
      if (group === 'pieChart' || group === 'doughnutChart') {
        for (const dPtMatch of ser.matchAll(
          new RegExp(`<${NS}dPt\\b[^>]*>([\\s\\S]*?)</${NS}dPt>`, 'g')
        )) {
          const dPtSpPr = tagBlock(dPtMatch[1], 'spPr');
          const fillInner = extractPrimarySolidFillFromSpPr(dPtSpPr, false);
          const resolved = resolveSolidFillXml(fillInner, options?.themeColors);
          if (resolved.color) {
            dPtColors.push(resolved.color);
            if (resolved.isThemeOrTransformed) {
              dPtFromThemeOrTransform = true;
            }
          } else if (resolved.droppedTag) {
            droppedColors.push(resolved.droppedTag);
          }
        }
      }

      const serDataLabels = parseOoxmlDataLabels(
        tagBlock(ser, 'dLbls'),
        groupDataLabels !== undefined
      );

      const serDirectXml = ser.replace(
        new RegExp(
          `<${NS}(?:dPt|dLbls|trendline|errBars)\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${NS}(?:dPt|dLbls|trendline|errBars)>)`,
          'g'
        ),
        ''
      );

      const txBlock = tagBlock(serDirectXml, 'tx');
      let tx: ParsedSeriesTx = { kind: 'none' };
      if (txBlock) {
        const txFormula = refFormula(txBlock);
        if (txFormula !== undefined) {
          const txParsed = parseQualifiedRangeRef(txFormula);
          if (!txParsed) return null;
          tx = {
            kind: 'ref',
            parsed: txParsed,
            ref: formatQualifiedRangeRef(txParsed.sheetName ?? val.sheetName, txParsed.range),
          };
        } else {
          const richRuns = Array.from(
            txBlock.matchAll(new RegExp(`<${NS}t>([\\s\\S]*?)</${NS}t>`, 'g'))
          ).map((m) => unescapeXml(m[1]));
          const vBody = tagBlock(txBlock, 'v');
          const literal =
            richRuns.length > 0 ? richRuns.join('') : vBody !== undefined ? unescapeXml(vBody) : '';
          if (literal !== '') {
            tx = { kind: 'literal', text: literal };
          }
        }
      }

      const serSpPr = tagBlock(serDirectXml, 'spPr');
      const preferStroke =
        group === 'lineChart' || group === 'scatterChart' || (group === 'radarChart' && radarFill === false);
      const fillInner = extractPrimarySolidFillFromSpPr(serSpPr, preferStroke);
      const resolvedSerColor = resolveSolidFillXml(fillInner, options?.themeColors);
      if (resolvedSerColor.droppedTag) {
        droppedColors.push(resolvedSerColor.droppedTag);
      }
      const color = resolvedSerColor.color;

      const rawSmooth =
        group === 'lineChart' || group === 'scatterChart'
          ? (parseOoxmlBoolTag(serDirectXml, 'smooth') ?? groupSmooth)
          : undefined;

      let showMarker: boolean | undefined;
      if (group === 'lineChart') {
        const markerBlock = tagBlock(serDirectXml, 'marker');
        const symbolVal = tagVal(markerBlock, 'symbol');
        if (symbolVal === 'none') {
          showMarker = false;
        } else if (symbolVal) {
          showMarker = true;
        } else if (groupMarker === false) {
          showMarker = false;
        }
      }

      parsedSeries.push({
        order,
        val,
        valRef,
        cat,
        catRef,
        ...(bubbleSizeRef ? { bubbleSize, bubbleSizeRef } : {}),
        isMultiLvlCat,
        tx,
        color,
        colorFromThemeOrTransform: resolvedSerColor.isThemeOrTransformed,
        rawSmooth,
        showMarker,
        ...(serDataLabels ? { dataLabels: serDataLabels } : {}),
        ...(dPtColors.length > 0 ? { dPtColors, dPtFromThemeOrTransform } : {}),
        ...(isCombo && group === 'lineChart' ? { fromComboLine: true } : {}),
        ...(groupUsesSecondaryAxis ? { fromSecondaryAxis: true } : {}),
      });
    }
  }

  if (parsedSeries.length === 0) return null;
  parsedSeries.sort((a, b) => a.order - b.order);

  if (options?.warningsOut) {
    if (droppedColors.length > 0) {
      options.warningsOut.push({
        code: 'CHART_THEME_COLOR_DROPPED',
        count: droppedColors.length,
        message: `图表中有 ${droppedColors.length} 处无法解析的颜色节点（${droppedColors.join(', ')}）已回退默认配色`,
      });
    }
    const droppedElemCount = droppedTrendlines + droppedErrBars;
    if (droppedElemCount > 0) {
      const parts: string[] = [];
      if (droppedTrendlines > 0) parts.push(`trendline×${droppedTrendlines}`);
      if (droppedErrBars > 0) parts.push(`errBars×${droppedErrBars}`);
      options.warningsOut.push({
        code: 'CHART_ELEMENT_DROPPED',
        count: droppedElemCount,
        message: `图表导入未保留扩展统计元素（${parts.join(', ')}）`,
      });
    }
  }

  // Determine orientation & contiguous rectangle eligibility
  const first = parsedSeries[0];
  const firstSheet = first.val.sheetName;
  const sameSheetAndCat = parsedSeries.every(
    (s) => s.val.sheetName === firstSheet && s.catRef === first.catRef
  );

  const isSingle1x1 =
    parsedSeries.length === 1 &&
    first.val.range.startRow === first.val.range.endRow &&
    first.val.range.startColumn === first.val.range.endColumn;

  const preferRowForSingle1x1 =
    isSingle1x1 &&
    ((first.tx.kind === 'ref' &&
      first.tx.parsed.range.startRow === first.val.range.startRow &&
      first.tx.parsed.range.startColumn === first.val.range.startColumn - 1) ||
      (first.tx.kind !== 'ref' &&
        first.cat !== null &&
        first.cat.range.startRow === first.cat.range.endRow &&
        first.cat.range.endColumn > first.cat.range.startColumn));

  const isContiguousCols =
    !preferRowForSingle1x1 &&
    sameSheetAndCat &&
    parsedSeries.every(
      (s, i) =>
        s.val.range.startColumn === s.val.range.endColumn &&
        s.val.range.startRow === first.val.range.startRow &&
        s.val.range.endRow === first.val.range.endRow &&
        (i === 0 || s.val.range.startColumn === parsedSeries[i - 1].val.range.startColumn + 1)
    );

  const isContiguousRows =
    !isContiguousCols &&
    sameSheetAndCat &&
    parsedSeries.every(
      (s, i) =>
        s.val.range.startRow === s.val.range.endRow &&
        s.val.range.startColumn === first.val.range.startColumn &&
        s.val.range.endColumn === first.val.range.endColumn &&
        (i === 0 || s.val.range.startRow === parsedSeries[i - 1].val.range.startRow + 1)
    );

  const inferredOrientation: 'columns' | 'rows' =
    isContiguousRows ||
    parsedSeries.every(
      (s) => s.val.range.startRow === s.val.range.endRow && s.val.range.endColumn > s.val.range.startColumn
    )
      ? 'rows'
      : 'columns';

  const matchesAdjacentHeader = (s: IParsedOoxmlSeries, orient: 'columns' | 'rows'): boolean => {
    const expRow = orient === 'rows' ? s.val.range.startRow : s.val.range.startRow - 1;
    const expCol = orient === 'rows' ? s.val.range.startColumn - 1 : s.val.range.startColumn;
    if (expRow < 0 || expCol < 0) {
      return s.tx.kind === 'none';
    }
    if (s.tx.kind !== 'ref') return false;
    return (
      (s.tx.parsed.sheetName ?? s.val.sheetName) === s.val.sheetName &&
      s.tx.parsed.range.startRow === expRow &&
      s.tx.parsed.range.endRow === expRow &&
      s.tx.parsed.range.startColumn === expCol &&
      s.tx.parsed.range.endColumn === expCol
    );
  };

  const allStandardHeader =
    (isContiguousCols || isContiguousRows) &&
    parsedSeries.every((s) => matchesAdjacentHeader(s, inferredOrientation));
  const allNoHeader = parsedSeries.every((s) => s.tx.kind === 'none');

  // Smoothness evaluation for `<c:lineChart>` / `<c:scatterChart>`
  const isSmoothCapable = primaryGroup === 'lineChart' || primaryGroup === 'scatterChart';
  const effSmoothFlags = isSmoothCapable
    ? parsedSeries.map((s) => Boolean(s.rawSmooth))
    : [];
  const allSmooth = isSmoothCapable && effSmoothFlags.length > 0 && effSmoothFlags.every(Boolean);
  const anySmooth = isSmoothCapable && effSmoothFlags.some(Boolean);
  const hasMixedSmooth = anySmooth && !allSmooth;

  const anyMarkerHidden = parsedSeries.some((s) => s.showMarker === false);
  const anySeriesDataLabels = parsedSeries.some((s) => s.dataLabels !== undefined);
  const anyCustomBubbleSize = parsedSeries.some(
    (s) => s.bubbleSizeRef !== undefined && s.bubbleSizeRef !== s.valRef
  );
  const multiLevelCategoryAxis = parsedSeries.some((s) => s.isMultiLvlCat);

  const comboLineIndices: number[] = [];
  const secondaryIndices: number[] = [];
  parsedSeries.forEach((s, idx) => {
    if (s.fromComboLine) comboLineIndices.push(idx);
    if (s.fromSecondaryAxis) secondaryIndices.push(idx);
  });

  // Palette / custom color detection
  let palette: string[] | undefined;
  if (primaryGroup === 'pieChart' || primaryGroup === 'doughnutChart') {
    const sliceColors = first.dPtColors;
    if (
      sliceColors &&
      (first.dPtFromThemeOrTransform ||
        sliceColors.some((c, i) => c.slice(1).toUpperCase() !== defaultSeriesColor(i)))
    ) {
      palette = sliceColors;
    }
  } else {
    const anyCustomSeriesColor = parsedSeries.some(
      (s, i) =>
        s.color !== undefined &&
        (s.colorFromThemeOrTransform || s.color.slice(1).toUpperCase() !== defaultSeriesColor(i))
    );
    if (anyCustomSeriesColor) {
      palette = parsedSeries.map((s, i) => s.color ?? `#${defaultSeriesColor(i)}`);
    }
  }

  const needsExplicitSeries =
    !(isContiguousCols || isContiguousRows) ||
    !(allStandardHeader || allNoHeader) ||
    hasMixedSmooth ||
    anyMarkerHidden ||
    anySeriesDataLabels ||
    anyCustomBubbleSize;

  const categoryRange = first.catRef;
  let valueRange: string;
  if (isContiguousCols) {
    valueRange = formatQualifiedRangeRef(firstSheet, {
      startRow: first.val.range.startRow,
      endRow: first.val.range.endRow,
      startColumn: first.val.range.startColumn,
      endColumn: parsedSeries[parsedSeries.length - 1].val.range.endColumn,
    });
  } else if (isContiguousRows) {
    valueRange = formatQualifiedRangeRef(firstSheet, {
      startRow: first.val.range.startRow,
      endRow: parsedSeries[parsedSeries.length - 1].val.range.endRow,
      startColumn: first.val.range.startColumn,
      endColumn: first.val.range.endColumn,
    });
  } else if (parsedSeries.every((s) => s.val.sheetName === firstSheet)) {
    valueRange = formatQualifiedRangeRef(firstSheet, {
      startRow: Math.min(...parsedSeries.map((s) => s.val.range.startRow)),
      endRow: Math.max(...parsedSeries.map((s) => s.val.range.endRow)),
      startColumn: Math.min(...parsedSeries.map((s) => s.val.range.startColumn)),
      endColumn: Math.max(...parsedSeries.map((s) => s.val.range.endColumn)),
    });
  } else {
    valueRange = first.valRef;
  }

  const series: ISheetChartSeries[] | undefined = needsExplicitSeries
    ? parsedSeries.map((s, i) => {
        const item: ISheetChartSeries = {
          valueRange: s.valRef,
        };
        if (s.catRef !== categoryRange) {
          item.categoryRange = s.catRef;
          if (primaryGroup === 'scatterChart' || primaryGroup === 'bubbleChart') {
            item.xValueRange = s.catRef;
          }
        }
        if (s.bubbleSizeRef) {
          item.bubbleSizeRange = s.bubbleSizeRef;
        }
        if (s.tx.kind === 'literal') {
          item.name = s.tx.text;
        } else if (s.tx.kind === 'ref') {
          item.nameRef = s.tx.ref;
        } else {
          item.nameRef = null;
        }
        if (s.color) {
          item.color = s.color;
        }
        if (hasMixedSmooth) {
          item.smooth = effSmoothFlags[i];
        }
        if (s.showMarker === false) {
          item.showMarker = false;
        }
        if (s.dataLabels) {
          item.dataLabels = s.dataLabels;
        }
        return item;
      })
    : undefined;

  // Chart title lives in `<c:chart>` before `<c:plotArea>` (axis titles are ignored)
  const plotAreaPos = chartBody.search(new RegExp(`<${NS}plotArea\\b`));
  const head = plotAreaPos >= 0 ? chartBody.slice(0, plotAreaPos) : '';
  const titleXml = tagBlock(head, 'title');
  let title = '';
  if (titleXml) {
    const runs = Array.from(titleXml.matchAll(new RegExp(`<${NS}t>([\\s\\S]*?)</${NS}t>`, 'g'))).map(
      (m) => unescapeXml(m[1])
    );
    title = runs.length > 0 ? runs.join('') : unescapeXml(tagBlock(titleXml, 'v') ?? '');
  }

  // Legend lives in `<c:chart>` outside `<c:plotArea>`
  const chartBodyWithoutPlotArea = chartBody.replace(
    new RegExp(`<${NS}plotArea\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${NS}plotArea>)`, 'g'),
    ''
  );
  const legendXml = tagBlock(chartBodyWithoutPlotArea, 'legend');
  const selfClosingLegend =
    legendXml === undefined && new RegExp(`<${NS}legend\\b[^>]*/>`).test(chartBodyWithoutPlotArea);
  let showLegend = false;
  let legendPosition: SheetChartLegendPosition | undefined;
  let legendOverlay: boolean | undefined;
  if (legendXml !== undefined) {
    const isDeleted = parseOoxmlBoolTag(legendXml, 'delete') === true;
    if (!isDeleted) {
      showLegend = true;
      const posCode = tagVal(legendXml, 'legendPos') ?? 'r';
      legendPosition = OOXML_TO_LEGEND_POS[posCode] ?? 'right';
      if (parseOoxmlBoolTag(legendXml, 'overlay') === true) {
        legendOverlay = true;
      }
    }
  } else if (selfClosingLegend) {
    showLegend = true;
    legendPosition = 'right';
  }

  const plotVisOnly = parseOoxmlBoolTag(chartBodyWithoutPlotArea, 'plotVisOnly');
  let logBase = Number.NaN;
  for (const valAxMatch of plotArea.matchAll(
    new RegExp(`<${NS}valAx\\b[^>]*>([\\s\\S]*?)</${NS}valAx>`, 'g')
  )) {
    const candidate = Number(tagVal(valAxMatch[1], 'logBase'));
    if (Number.isFinite(candidate) && candidate >= 2) {
      logBase = candidate;
      break;
    }
  }

  return {
    chartType,
    title,
    categoryRange,
    valueRange,
    ...(palette ? { palette } : {}),
    ...(allSmooth ? { smooth: true } : {}),
    showLegend,
    ...(showLegend && legendPosition ? { legendPosition } : {}),
    ...(showLegend && legendOverlay ? { legendOverlay: true } : {}),
    ...(inferredOrientation === 'rows' ? { seriesOrientation: 'rows' as const } : {}),
    ...(!needsExplicitSeries && allNoHeader ? { hasSeriesHeader: false } : {}),
    ...(series ? { series } : {}),
    ...(comboLineIndices.length > 0 ? { comboLineSeriesIndices: comboLineIndices } : {}),
    ...(secondaryIndices.length > 0 ? { secondarySeriesIndices: secondaryIndices } : {}),
    ...(parsedTrendline ? { trendline: parsedTrendline } : {}),
    ...(parsedErrorBars ? { errorBars: parsedErrorBars } : {}),
    ...(groupDataLabels ? { dataLabels: groupDataLabels } : {}),
    ...(groupDataLabels?.showVal ? { showDataLabels: true } : {}),
    ...(multiLevelCategoryAxis
      ? { multiLevelCategoryAxis: true, multiLevelCategories: true }
      : {}),
    ...(plotVisOnly === false ? { plotVisibleOnly: false } : {}),
    ...(Number.isFinite(logBase) && logBase >= 2
      ? {
          yAxisScale: 'log' as const,
          logBase,
          valueAxisScale: 'log' as const,
          valueAxisLogBase: logBase,
        }
      : {}),
    ...(radarFill !== undefined ? { radarFill } : {}),
  };
}

/** Alias for `parseXlsxChartPart` */
export const parseXlsxChartPartXml = parseXlsxChartPart;

export type IXlsxSheetGeometry = Pick<
  Partial<IWorksheetData>,
  'columnData' | 'rowData' | 'defaultColumnWidth' | 'defaultRowHeight'
>;

type SheetGeometry = IXlsxSheetGeometry;

function columnPx(sheet: SheetGeometry, c: number): number {
  const col = sheet.columnData?.[c];
  if (col?.hd === 1) return 0;
  return col?.w ?? sheet.defaultColumnWidth ?? DEFAULT_COLUMN_WIDTH;
}

function rowPx(sheet: SheetGeometry, r: number): number {
  const row = sheet.rowData?.[r];
  if (row?.hd === 1) return 0;
  return row?.h ?? sheet.defaultRowHeight ?? DEFAULT_ROW_HEIGHT;
}

export interface IXlsxAnchorCell {
  col: number;
  colOffEmu: number;
  row: number;
  rowOffEmu: number;
}

export interface IXlsxCellAnchorPoint {
  col: number;
  colOffEmu?: number;
  row: number;
  rowOffEmu?: number;
}

/** Reads `<xdr:from>` / `<xdr:to>` keeping raw EMU offsets */
export function readXlsxAnchorCell(anchorBody: string, tag: 'from' | 'to'): IXlsxAnchorCell | undefined {
  const sub = tagBlock(anchorBody, tag);
  if (!sub) return undefined;
  const num = (name: string) =>
    Number(sub.match(new RegExp(`<${NS}${name}>(-?\\d+)</${NS}${name}>`))?.[1] ?? 0);
  return { col: num('col'), colOffEmu: num('colOff'), row: num('row'), rowOffEmu: num('rowOff') };
}

/** Converts a cell anchor into sheet content pixels (the overlay coordinate space of `ISheetFloatingChart`) */
export function anchorCellToSheetPx(
  sheet: SheetGeometry,
  cell: IXlsxCellAnchorPoint
): { x: number; y: number } {
  let x = 0;
  for (let c = 0; c < cell.col; c++) x += columnPx(sheet, c);
  let y = 0;
  for (let r = 0; r < cell.row; r++) y += rowPx(sheet, r);
  return {
    x: x + (cell.colOffEmu ?? 0) / EMU_PER_PIXEL,
    y: y + (cell.rowOffEmu ?? 0) / EMU_PER_PIXEL,
  };
}

/** Inverse of `anchorCellToSheetPx` using the same column/row metrics */
export function sheetPxToAnchorCell(sheet: SheetGeometry, x: number, y: number): IXlsxAnchorCell {
  let col = 0;
  let accX = 0;
  while (col < MAX_COLUMN_INDEX && accX + columnPx(sheet, col) <= x) {
    accX += columnPx(sheet, col);
    col++;
  }
  let row = 0;
  let accY = 0;
  while (row < MAX_ROW_INDEX && accY + rowPx(sheet, row) <= y) {
    accY += rowPx(sheet, row);
    row++;
  }
  return {
    col,
    colOffEmu: Math.max(0, Math.round((x - accX) * EMU_PER_PIXEL)),
    row,
    rowOffEmu: Math.max(0, Math.round((y - accY) * EMU_PER_PIXEL)),
  };
}

function anchorCellXml(tag: 'from' | 'to', cell: IXlsxAnchorCell): string {
  return `<xdr:${tag}><xdr:col>${cell.col}</xdr:col><xdr:colOff>${cell.colOffEmu}</xdr:colOff><xdr:row>${cell.row}</xdr:row><xdr:rowOff>${cell.rowOffEmu}</xdr:rowOff></xdr:${tag}>`;
}

/** Builds the `<xdr:oneCellAnchor>` / `<xdr:twoCellAnchor>` graphic frame that hosts a chart part */
export function buildXlsxChartAnchorXml(
  chart: ISheetFloatingChart,
  sheet: SheetGeometry,
  frameId: number,
  relId: string
): string {
  const left = Math.max(0, Number(chart.left) || 0);
  const top = Math.max(0, Number(chart.top) || 0);
  const width = Math.max(1, Number(chart.width) || 480);
  const height = Math.max(1, Number(chart.height) || 288);
  const from = sheetPxToAnchorCell(sheet, left, top);
  const descrAttr = chart.pivotId ? ` descr="${escapeXml(`yudao-pivot:${chart.pivotId}`)}"` : '';
  const frameXml = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${frameId}" name="${escapeXml(chart.title || `Chart ${frameId}`)}"${descrAttr}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart xmlns:c="${CHART_NS}" r:id="${relId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
  if (chart.anchorType === 'twoCell') {
    const to = sheetPxToAnchorCell(sheet, left + width, top + height);
    return `<xdr:twoCellAnchor>${anchorCellXml('from', from)}${anchorCellXml('to', to)}${frameXml}<xdr:clientData/></xdr:twoCellAnchor>`;
  }
  return `<xdr:oneCellAnchor>${anchorCellXml('from', from)}<xdr:ext cx="${Math.round(width * EMU_PER_PIXEL)}" cy="${Math.round(height * EMU_PER_PIXEL)}"/>${frameXml}<xdr:clientData/></xdr:oneCellAnchor>`;
}

function extractCellValue(cell: ICellData | null | undefined): unknown {
  if (!cell) return undefined;
  if (cell.v !== undefined && cell.v !== null) return cell.v;
  const ds = cell.p?.body?.dataStream;
  if (typeof ds === 'string') {
    return ds.replace(/\r\n/g, '').replace(/\r$/g, '').replace(/\r/g, '\n');
  }
  return undefined;
}

function cellsInRange(sheet: Partial<IWorksheetData> | undefined, range: IRange): Array<unknown> {
  const out: unknown[] = [];
  for (let r = range.startRow; r <= range.endRow; r++) {
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      out.push(extractCellValue(sheet?.cellData?.[r]?.[c]));
    }
  }
  return out;
}

function cacheXml(kind: 'num' | 'str', values: unknown[]): string {
  const pts = values
    .map((v, idx) =>
      v === undefined || v === null || v === '' || (kind === 'num' && !Number.isFinite(Number(v)))
        ? ''
        : `<c:pt idx="${idx}"><c:v>${escapeXml(String(kind === 'num' ? Number(v) : v))}</c:v></c:pt>`
    )
    .join('');
  return kind === 'num'
    ? `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${pts}</c:numCache>`
    : `<c:strCache><c:ptCount val="${values.length}"/>${pts}</c:strCache>`;
}

function buildMultiLevelCacheXml(
  catSheet: Partial<IWorksheetData> | undefined,
  range: IRange,
  isRowOriented: boolean
): string {
  const numRows = range.endRow - range.startRow + 1;
  const numCols = range.endColumn - range.startColumn + 1;
  const lvlsXml: string[] = [];

  if (isRowOriented && numRows >= 2) {
    const ptCount = numCols;
    // Innermost level first (bottom row -> top row) per ECMA-376 CT_MultiLvlStrData
    for (let r = range.endRow; r >= range.startRow; r--) {
      const pts: string[] = [];
      for (let c = range.startColumn; c <= range.endColumn; c++) {
        const val = extractCellValue(catSheet?.cellData?.[r]?.[c]);
        if (val !== undefined && val !== null && val !== '') {
          pts.push(`<c:pt idx="${c - range.startColumn}"><c:v>${escapeXml(String(val))}</c:v></c:pt>`);
        }
      }
      lvlsXml.push(`<c:lvl>${pts.join('')}</c:lvl>`);
    }
    return `<c:multiLvlStrCache><c:ptCount val="${ptCount}"/>${lvlsXml.join('')}</c:multiLvlStrCache>`;
  }

  const ptCount = numRows;
  // Innermost level first (rightmost column -> leftmost column) per ECMA-376 CT_MultiLvlStrData
  for (let c = range.endColumn; c >= range.startColumn; c--) {
    const pts: string[] = [];
    for (let r = range.startRow; r <= range.endRow; r++) {
      const val = extractCellValue(catSheet?.cellData?.[r]?.[c]);
      if (val !== undefined && val !== null && val !== '') {
        pts.push(`<c:pt idx="${r - range.startRow}"><c:v>${escapeXml(String(val))}</c:v></c:pt>`);
      }
    }
    lvlsXml.push(`<c:lvl>${pts.join('')}</c:lvl>`);
  }
  return `<c:multiLvlStrCache><c:ptCount val="${ptCount}"/>${lvlsXml.join('')}</c:multiLvlStrCache>`;
}

function resolveExplicitOrBaseSheet(
  workbook: Partial<IWorkbookData>,
  explicitSheetName: string | undefined,
  fallbackSheet: Partial<IWorksheetData> | undefined,
  rawRef: string
):
  | { ok: true; sheet: Partial<IWorksheetData> | undefined; sheetName: string | undefined }
  | { ok: false; failure: IXlsxChartBuildFailure } {
  if (explicitSheetName !== undefined) {
    const found = findSheet(workbook, explicitSheetName);
    if (!found) {
      return {
        ok: false,
        failure: {
          code: 'CHART_REF_SHEET_MISSING',
          message: `图表数据引用指向不存在的工作表 "${explicitSheetName}": ${rawRef}`,
          ref: rawRef,
        },
      };
    }
    return { ok: true, sheet: found, sheetName: found.name ?? explicitSheetName };
  }
  return { ok: true, sheet: fallbackSheet, sheetName: fallbackSheet?.name };
}

function buildCategoryXml(
  rawCatRange: string | undefined,
  baseSheet: Partial<IWorksheetData> | undefined,
  workbook: Partial<IWorkbookData>,
  options: { isRowOriented: boolean; multiLevelCategoryAxis?: boolean }
): { ok: true; xml: string } | { ok: false; failure: IXlsxChartBuildFailure } {
  if (!rawCatRange || rawCatRange.trim() === '') return { ok: true, xml: '' };
  const cat = parseQualifiedRangeRef(rawCatRange);
  if (!cat) {
    return {
      ok: false,
      failure: {
        code: 'CHART_BUILD_SKIPPED',
        message: `图表分类区间 categoryRange 无效: ${rawCatRange}`,
        ref: rawCatRange,
      },
    };
  }
  const sheetRes = resolveExplicitOrBaseSheet(workbook, cat.sheetName, baseSheet, rawCatRange);
  if (!sheetRes.ok) return sheetRes;

  const catSheet = sheetRes.sheet;
  const catName = sheetRes.sheetName;
  const numCols = cat.range.endColumn - cat.range.startColumn + 1;
  const numRows = cat.range.endRow - cat.range.startRow + 1;

  const useMultiLvl =
    (numCols >= 2 && numRows >= 2) ||
    (!options.isRowOriented && numCols >= 2) ||
    (options.isRowOriented && numRows >= 2) ||
    (options.multiLevelCategoryAxis === true && (numCols >= 2 || numRows >= 2));

  const qualifiedRef = escapeXml(formatQualifiedRangeRef(catName, cat.range));
  if (useMultiLvl) {
    const mlCache = buildMultiLevelCacheXml(catSheet, cat.range, options.isRowOriented);
    return {
      ok: true,
      xml: `<c:cat><c:multiLvlStrRef><c:f>${qualifiedRef}</c:f>${mlCache}</c:multiLvlStrRef></c:cat>`,
    };
  }

  const catValues = cellsInRange(catSheet, cat.range);
  const catIsNumeric = catValues.length > 0 && catValues.every((v) => typeof v === 'number');
  const catKind = catIsNumeric ? 'num' : 'str';
  return {
    ok: true,
    xml: `<c:cat><c:${catKind}Ref><c:f>${qualifiedRef}</c:f>${cacheXml(catKind, catValues)}</c:${catKind}Ref></c:cat>`,
  };
}

function buildImplicitHeaderTxXml(
  valSheet: Partial<IWorksheetData> | undefined,
  valName: string | undefined,
  sliceRange: IRange,
  isRowOriented: boolean
): string {
  const hRow = isRowOriented ? sliceRange.startRow : sliceRange.startRow - 1;
  const hCol = isRowOriented ? sliceRange.startColumn - 1 : sliceRange.startColumn;
  if (hRow < 0 || hCol < 0) return '';
  const header = extractCellValue(valSheet?.cellData?.[hRow]?.[hCol]);
  if (header === undefined || header === null || header === '') return '';
  return `<c:tx><c:strRef><c:f>${escapeXml(
    formatQualifiedRangeRef(valName, { startRow: hRow, endRow: hRow, startColumn: hCol, endColumn: hCol })
  )}</c:f>${cacheXml('str', [header])}</c:strRef></c:tx>`;
}

/**
 * Builds `xl/charts/chartN.xml` with explicit structured failure reasons (`CHART_REF_SHEET_MISSING`,
 * `UNSUPPORTED_CHART`, `CHART_BUILD_SKIPPED`). Never silently rewrites a missing sheet reference!
 */
export function buildXlsxChartPartXmlWithResult(
  chart: ISheetFloatingChart,
  ownerSheet: Partial<IWorksheetData>,
  workbook: Partial<IWorkbookData>
): IXlsxChartBuildResult {
  if (!chart) {
    return {
      ok: false,
      reason: {
        code: 'UNSUPPORTED_CHART',
        message: '图表配置为空，无法导出原生 OOXML 图表',
      },
    };
  }
  const effectiveChartType: SheetFloatingChartType =
    chart.chartType === 'dualAxis' ? 'combo' : chart.chartType;
  const spec = NATIVE_CHART_SPECS[effectiveChartType];
  if (!spec) {
    return {
      ok: false,
      reason: {
        code: 'UNSUPPORTED_CHART',
        message: `图表类型 ${chart.chartType} 暂不支持原生 OOXML 导出`,
      },
    };
  }

  let baseSheet: Partial<IWorksheetData> | undefined = ownerSheet;
  if (chart.sourceSheetId && chart.sourceSheetId.trim() !== '') {
    const resolvedSource = findSheet(workbook, chart.sourceSheetId);
    if (!resolvedSource) {
      return {
        ok: false,
        reason: {
          code: 'CHART_REF_SHEET_MISSING',
          message: `图表 sourceSheetId 指向不存在的工作表 "${chart.sourceSheetId}"`,
          ref: chart.sourceSheetId,
        },
      };
    }
    baseSheet = resolvedSource;
  }

  const rawDataRange = chart.dataRange;
  if (typeof rawDataRange === 'string' && rawDataRange.trim() !== '') {
    const parsedDataRange = parseQualifiedRangeRef(rawDataRange);
    if (!parsedDataRange) {
      return {
        ok: false,
        reason: {
          code: 'CHART_BUILD_SKIPPED',
          message: `图表 dataRange 引用无效: ${rawDataRange}`,
          ref: rawDataRange,
        },
      };
    }
    const dataSheetCheck = resolveExplicitOrBaseSheet(
      workbook,
      parsedDataRange.sheetName,
      baseSheet,
      rawDataRange
    );
    if (!dataSheetCheck.ok) {
      return { ok: false, reason: dataSheetCheck.failure };
    }
  }

  interface IBuiltSeriesEntry {
    idx: number;
    xml: string;
    asComboBarXml?: string;
    asComboLineXml?: string;
    smooth: boolean;
    showMarker?: boolean;
  }

  const builtSeries: IBuiltSeriesEntry[] = [];

  const convertCatToXValXml = (catXml: string): string => {
    if (!catXml) return '';
    return catXml.replace(/^<c:cat>/, '<c:xVal>').replace(/<\/c:cat>$/, '</c:xVal>');
  };

  const buildBubbleSizeXml = (
    rawBubbleRange: string | undefined,
    fallbackSheetName: string | undefined,
    fallbackRange: IRange,
    fallbackValues: unknown[]
  ): { ok: true; xml: string } | { ok: false; failure: IXlsxChartBuildFailure } => {
    if (rawBubbleRange && rawBubbleRange.trim() !== '') {
      const bParsed = parseQualifiedRangeRef(rawBubbleRange);
      if (!bParsed || !isOneDimensionalRange(bParsed.range)) {
        return {
          ok: false,
          failure: {
            code: 'CHART_BUILD_SKIPPED',
            message: `气泡图 bubbleSizeRange 无效: ${rawBubbleRange}`,
            ref: rawBubbleRange,
          },
        };
      }
      const bSheetRes = resolveExplicitOrBaseSheet(
        workbook,
        bParsed.sheetName,
        baseSheet,
        rawBubbleRange
      );
      if (!bSheetRes.ok) return bSheetRes;
      const bVals = cellsInRange(bSheetRes.sheet, bParsed.range);
      return {
        ok: true,
        xml: `<c:bubbleSize><c:numRef><c:f>${escapeXml(
          formatQualifiedRangeRef(bSheetRes.sheetName, bParsed.range)
        )}</c:f>${cacheXml('num', bVals)}</c:numRef></c:bubbleSize>`,
      };
    }
    return {
      ok: true,
      xml: `<c:bubbleSize><c:numRef><c:f>${escapeXml(
        formatQualifiedRangeRef(fallbackSheetName, fallbackRange)
      )}</c:f>${cacheXml('num', fallbackValues)}</c:numRef></c:bubbleSize>`,
    };
  };

  const appendSeriesXml = (
    idx: number,
    txXml: string,
    catXml: string,
    valSheetName: string | undefined,
    sliceRange: IRange,
    valValues: unknown[],
    serCfg?: ISheetChartSeries,
    bubbleSizeXml = ''
  ) => {
    const isXY = spec.group === 'scatterChart' || spec.group === 'bubbleChart';
    const valTag = isXY ? 'yVal' : 'val';
    const valXml = `<c:${valTag}><c:numRef><c:f>${escapeXml(
      formatQualifiedRangeRef(valSheetName, sliceRange)
    )}</c:f>${cacheXml('num', valValues)}</c:numRef></c:${valTag}>`;
    const effectiveCatOrXXml = isXY ? convertCatToXValXml(catXml) : catXml;
    const color =
      normalizeRgbHex6(serCfg?.color) ??
      normalizeRgbHex6(chart.palette?.[idx]) ??
      defaultSeriesColor(idx);
    const serSmooth = Boolean(serCfg?.smooth ?? chart.smooth ?? spec.defaultSmooth);

    const trendlineXml = idx === 0 ? buildOoxmlTrendlineXml(chart.trendline) : '';
    const errBarsXml = buildOoxmlErrorBarsXml(chart.errorBars, idx);
    const serDLblsXml = buildOoxmlDataLabelsXml(serCfg?.dataLabels);

    const barStyleXml = `<c:spPr>${solidFillXml(color)}</c:spPr><c:invertIfNegative val="0"/>`;
    const markerXml =
      serCfg?.showMarker === false ? '<c:marker><c:symbol val="none"/></c:marker>' : '';
    const lineStyleXml = `<c:spPr><a:ln w="28575" cap="rnd">${solidFillXml(color)}<a:round/></a:ln></c:spPr>${markerXml}`;

    let styleXml = '';
    if (spec.group === 'barChart') {
      styleXml = barStyleXml;
    } else if (spec.group === 'lineChart' || spec.group === 'scatterChart') {
      styleXml = lineStyleXml;
    } else if (spec.group === 'radarChart') {
      styleXml =
        chart.radarFill === false
          ? `<c:spPr><a:noFill/><a:ln w="28575" cap="rnd">${solidFillXml(color)}</a:ln></c:spPr>`
          : `<c:spPr>${solidFillXml(color)}<a:ln w="22225">${solidFillXml(color)}</a:ln></c:spPr>`;
    } else if (spec.group === 'areaChart' || spec.group === 'bubbleChart') {
      styleXml = `<c:spPr>${solidFillXml(color)}</c:spPr>`;
    } else if (spec.group === 'comboChart') {
      styleXml = barStyleXml;
    } else {
      // Pie / doughnut: one color per slice, white separators; no series-level fill.
      styleXml = valValues
        .map((_, p) => {
          const sliceColor =
            normalizeRgbHex6(chart.palette?.[p]) ??
            (p === 0 ? normalizeRgbHex6(serCfg?.color) : null) ??
            defaultSeriesColor(p);
          return `<c:dPt><c:idx val="${p}"/><c:bubble3D val="0"/><c:spPr>${solidFillXml(sliceColor)}<a:ln w="12700">${solidFillXml('FFFFFF')}</a:ln></c:spPr></c:dPt>`;
        })
        .join('');
    }

    const lineExtra =
      spec.group === 'lineChart' || spec.group === 'scatterChart'
        ? `<c:smooth val="${serSmooth ? 1 : 0}"/>`
        : '';
    const bubbleExtra = spec.group === 'bubbleChart' ? `${bubbleSizeXml}<c:bubble3D val="0"/>` : '';

    const xml = `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/>${txXml}${styleXml}${serDLblsXml}${trendlineXml}${errBarsXml}${effectiveCatOrXXml}${valXml}${bubbleExtra}${lineExtra}</c:ser>`;
    const asComboBarXml =
      spec.group === 'comboChart'
        ? `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/>${txXml}${barStyleXml}${serDLblsXml}${trendlineXml}${errBarsXml}${catXml}${valXml}</c:ser>`
        : undefined;
    const asComboLineXml =
      spec.group === 'comboChart'
        ? `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/>${txXml}${lineStyleXml}${serDLblsXml}${trendlineXml}${errBarsXml}${catXml}${valXml}<c:smooth val="${serSmooth ? 1 : 0}"/></c:ser>`
        : undefined;

    builtSeries.push({
      idx,
      xml,
      asComboBarXml,
      asComboLineXml,
      smooth: serSmooth,
      showMarker: serCfg?.showMarker,
    });
  };

  if (Array.isArray(chart.series) && chart.series.length > 0) {
    for (let idx = 0; idx < chart.series.length; idx++) {
      const serCfg = chart.series[idx];
      if (!serCfg || typeof serCfg.valueRange !== 'string' || serCfg.valueRange.trim() === '') {
        return {
          ok: false,
          reason: {
            code: 'CHART_BUILD_SKIPPED',
            message: `图表第 ${idx + 1} 个系列缺少有效的 valueRange`,
            ref: serCfg?.valueRange,
          },
        };
      }
      const valParsed = parseQualifiedRangeRef(serCfg.valueRange);
      if (!valParsed || !isOneDimensionalRange(valParsed.range)) {
        return {
          ok: false,
          reason: {
            code: 'CHART_BUILD_SKIPPED',
            message: `图表系列 valueRange 无效或不是一维区间: ${serCfg.valueRange}`,
            ref: serCfg.valueRange,
          },
        };
      }
      const valSheetRes = resolveExplicitOrBaseSheet(
        workbook,
        valParsed.sheetName,
        baseSheet,
        serCfg.valueRange
      );
      if (!valSheetRes.ok) {
        return { ok: false, reason: valSheetRes.failure };
      }
      const valSheet = valSheetRes.sheet;
      const valName = valSheetRes.sheetName;
      const valValues = cellsInRange(valSheet, valParsed.range);

      const isRow =
        (valParsed.range.startRow === valParsed.range.endRow &&
          valParsed.range.endColumn > valParsed.range.startColumn) ||
        (valParsed.range.startRow === valParsed.range.endRow &&
          valParsed.range.startColumn === valParsed.range.endColumn &&
          chart.seriesOrientation === 'rows');

      const rawCat =
        serCfg.xValueRange !== undefined
          ? serCfg.xValueRange
          : serCfg.categoryRange !== undefined
            ? serCfg.categoryRange
            : chart.categoryRange;
      const catRes = buildCategoryXml(rawCat, baseSheet, workbook, {
        isRowOriented: isRow,
        multiLevelCategoryAxis: Boolean(chart.multiLevelCategories ?? chart.multiLevelCategoryAxis),
      });
      if (!catRes.ok) {
        return { ok: false, reason: catRes.failure };
      }

      let bubbleSizeXml = '';
      if (spec.group === 'bubbleChart') {
        const bRes = buildBubbleSizeXml(serCfg.bubbleSizeRange, valName, valParsed.range, valValues);
        if (!bRes.ok) return { ok: false, reason: bRes.failure };
        bubbleSizeXml = bRes.xml;
      }

      let txXml = '';
      if (typeof serCfg.nameRef === 'string' && serCfg.nameRef.trim() !== '') {
        const txParsed = parseQualifiedRangeRef(serCfg.nameRef);
        if (!txParsed) {
          return {
            ok: false,
            reason: {
              code: 'CHART_BUILD_SKIPPED',
              message: `图表系列标题引用 nameRef 无效: ${serCfg.nameRef}`,
              ref: serCfg.nameRef,
            },
          };
        }
        const txSheetRes = resolveExplicitOrBaseSheet(
          workbook,
          txParsed.sheetName,
          valSheet,
          serCfg.nameRef
        );
        if (!txSheetRes.ok) {
          return { ok: false, reason: txSheetRes.failure };
        }
        const txSheet = txSheetRes.sheet;
        const txSheetName = txSheetRes.sheetName;
        const txVals = cellsInRange(txSheet, txParsed.range);
        const cached =
          txVals[0] !== undefined && txVals[0] !== null && txVals[0] !== ''
            ? [txVals[0]]
            : serCfg.name
              ? [serCfg.name]
              : txVals;
        txXml = `<c:tx><c:strRef><c:f>${escapeXml(
          formatQualifiedRangeRef(txSheetName, txParsed.range)
        )}</c:f>${cacheXml('str', cached)}</c:strRef></c:tx>`;
      } else if (serCfg.name !== undefined && serCfg.name !== '') {
        txXml = `<c:tx><c:v>${escapeXml(serCfg.name)}</c:v></c:tx>`;
      } else if (serCfg.nameRef !== null && serCfg.nameRef !== '' && chart.hasSeriesHeader !== false) {
        txXml = buildImplicitHeaderTxXml(valSheet, valName, valParsed.range, isRow);
      }

      appendSeriesXml(idx, txXml, catRes.xml, valName, valParsed.range, valValues, serCfg, bubbleSizeXml);
    }
  } else {
    const effectiveValueRange =
      chart.valueRange && chart.valueRange.trim() !== '' ? chart.valueRange : rawDataRange;
    if (!effectiveValueRange || effectiveValueRange.trim() === '') {
      return {
        ok: false,
        reason: {
          code: 'CHART_BUILD_SKIPPED',
          message: '图表缺少有效的 valueRange 数据区间',
          ref: chart.valueRange,
        },
      };
    }
    const val = parseQualifiedRangeRef(effectiveValueRange);
    if (!val) {
      return {
        ok: false,
        reason: {
          code: 'CHART_BUILD_SKIPPED',
          message: `图表 valueRange 无效: ${effectiveValueRange}`,
          ref: effectiveValueRange,
        },
      };
    }
    const valSheetRes = resolveExplicitOrBaseSheet(
      workbook,
      val.sheetName,
      baseSheet,
      effectiveValueRange
    );
    if (!valSheetRes.ok) {
      return { ok: false, reason: valSheetRes.failure };
    }

    const isRows = chart.seriesOrientation === 'rows';
    const catRes = buildCategoryXml(chart.categoryRange, baseSheet, workbook, {
      isRowOriented: isRows,
      multiLevelCategoryAxis: Boolean(chart.multiLevelCategories ?? chart.multiLevelCategoryAxis),
    });
    if (!catRes.ok) {
      return { ok: false, reason: catRes.failure };
    }
    const sharedCatXml = catRes.xml;

    const valSheet = valSheetRes.sheet;
    const valName = valSheetRes.sheetName;

    if (spec.group === 'bubbleChart' && !isRows && val.range.endColumn - val.range.startColumn + 1 === 2) {
      // 2-column valueRange on bubble chart: col 0 = Y, col 1 = BubbleSize
      const yRange: IRange = {
        startRow: val.range.startRow,
        endRow: val.range.endRow,
        startColumn: val.range.startColumn,
        endColumn: val.range.startColumn,
      };
      const szRange: IRange = {
        startRow: val.range.startRow,
        endRow: val.range.endRow,
        startColumn: val.range.endColumn,
        endColumn: val.range.endColumn,
      };
      const txXml =
        chart.hasSeriesHeader === false
          ? ''
          : buildImplicitHeaderTxXml(valSheet, valName, yRange, false);
      const yVals = cellsInRange(valSheet, yRange);
      const bRes = buildBubbleSizeXml(
        formatQualifiedRangeRef(valName, szRange),
        valName,
        yRange,
        yVals
      );
      if (!bRes.ok) return { ok: false, reason: bRes.failure };
      appendSeriesXml(0, txXml, sharedCatXml, valName, yRange, yVals, undefined, bRes.xml);
    } else if (isRows) {
      for (let r = val.range.startRow; r <= val.range.endRow; r++) {
        const idx = r - val.range.startRow;
        const rowRange: IRange = {
          startRow: r,
          endRow: r,
          startColumn: val.range.startColumn,
          endColumn: val.range.endColumn,
        };
        const txXml =
          chart.hasSeriesHeader === false
            ? ''
            : buildImplicitHeaderTxXml(valSheet, valName, rowRange, true);
        const rowValues = cellsInRange(valSheet, rowRange);
        let bXml = '';
        if (spec.group === 'bubbleChart') {
          const bRes = buildBubbleSizeXml(undefined, valName, rowRange, rowValues);
          if (!bRes.ok) return { ok: false, reason: bRes.failure };
          bXml = bRes.xml;
        }
        appendSeriesXml(idx, txXml, sharedCatXml, valName, rowRange, rowValues, undefined, bXml);
      }
    } else {
      for (let c = val.range.startColumn; c <= val.range.endColumn; c++) {
        const idx = c - val.range.startColumn;
        const colRange: IRange = {
          startRow: val.range.startRow,
          endRow: val.range.endRow,
          startColumn: c,
          endColumn: c,
        };
        const txXml =
          chart.hasSeriesHeader === false
            ? ''
            : buildImplicitHeaderTxXml(valSheet, valName, colRange, false);
        const colValues = cellsInRange(valSheet, colRange);
        let bXml = '';
        if (spec.group === 'bubbleChart') {
          const bRes = buildBubbleSizeXml(undefined, valName, colRange, colValues);
          if (!bRes.ok) return { ok: false, reason: bRes.failure };
          bXml = bRes.xml;
        }
        appendSeriesXml(idx, txXml, sharedCatXml, valName, colRange, colValues, undefined, bXml);
      }
    }
  }

  const catAxId = 500000001;
  const valAxId = 500000002;
  const catAx2Id = 500000003;
  const valAx2Id = 500000004;
  const isPie = spec.group === 'pieChart' || spec.group === 'doughnutChart';
  const isXYAxes = spec.group === 'scatterChart' || spec.group === 'bubbleChart';
  const effectiveDataLabels: ISheetChartDataLabels | undefined =
    chart.dataLabels ?? (chart.showDataLabels ? { showVal: true } : undefined);
  const chartDLblsXml = buildOoxmlDataLabelsXml(effectiveDataLabels);
  const seriesXml = builtSeries.map((s) => s.xml);
  const serSmoothFlags = builtSeries.map((s) => s.smooth);
  const serMarkerFlags = builtSeries.map((s) => s.showMarker);

  let groupXml: string;
  let useSecondaryRightAxis = false;

  if (spec.group === 'comboChart') {
    const n = builtSeries.length;
    const lineSet =
      chart.comboLineSeriesIndices && chart.comboLineSeriesIndices.length > 0
        ? new Set(chart.comboLineSeriesIndices)
        : chart.secondarySeriesIndices && chart.secondarySeriesIndices.length > 0
          ? new Set(chart.secondarySeriesIndices)
          : new Set(n >= 2 ? [n - 1] : []);
    const secSet =
      chart.secondarySeriesIndices && chart.secondarySeriesIndices.length > 0
        ? new Set(chart.secondarySeriesIndices)
        : lineSet;
    const barEntries = builtSeries.filter((s) => !lineSet.has(s.idx));
    const lineEntries = builtSeries.filter((s) => lineSet.has(s.idx));
    useSecondaryRightAxis = secSet.size > 0 && lineEntries.length > 0 && barEntries.length > 0;

    const lineCatAxRef = useSecondaryRightAxis ? catAx2Id : catAxId;
    const lineValAxRef = useSecondaryRightAxis ? valAx2Id : valAxId;
    const barXml =
      barEntries.length > 0
        ? `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${barEntries.map((s) => s.asComboBarXml).join('')}${chartDLblsXml}<c:gapWidth val="150"/><c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:barChart>`
        : '';
    const lineAllSmooth = lineEntries.length > 0 && lineEntries.every((s) => s.smooth);
    const lineAnyMarker = lineEntries.some((s) => s.showMarker !== false);
    const lineXml =
      lineEntries.length > 0
        ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${lineEntries.map((s) => s.asComboLineXml).join('')}${barEntries.length === 0 ? chartDLblsXml : ''}<c:marker val="${lineAnyMarker ? 1 : 0}"/><c:smooth val="${lineAllSmooth ? 1 : 0}"/><c:axId val="${lineCatAxRef}"/><c:axId val="${lineValAxRef}"/></c:lineChart>`
        : '';
    groupXml = `${barXml}${lineXml}`;
  } else if (spec.group === 'barChart') {
    const stacked = spec.grouping === 'stacked' || spec.grouping === 'percentStacked';
    groupXml = `<c:barChart><c:barDir val="${spec.barDir}"/><c:grouping val="${spec.grouping}"/><c:varyColors val="0"/>${seriesXml.join('')}${chartDLblsXml}<c:gapWidth val="150"/>${stacked ? '<c:overlap val="100"/>' : ''}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:barChart>`;
  } else if (spec.group === 'lineChart') {
    const allSmooth = serSmoothFlags.length > 0 && serSmoothFlags.every(Boolean);
    const anyMarkerShown = serMarkerFlags.some((m) => m !== false);
    groupXml = `<c:lineChart><c:grouping val="${spec.grouping}"/><c:varyColors val="0"/>${seriesXml.join('')}${chartDLblsXml}<c:marker val="${anyMarkerShown ? 1 : 0}"/><c:smooth val="${allSmooth ? 1 : 0}"/><c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:lineChart>`;
  } else if (spec.group === 'areaChart') {
    groupXml = `<c:areaChart><c:grouping val="${spec.grouping}"/><c:varyColors val="0"/>${seriesXml.join('')}${chartDLblsXml}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:areaChart>`;
  } else if (spec.group === 'scatterChart') {
    const allSmooth = serSmoothFlags.length > 0 && serSmoothFlags.every(Boolean);
    groupXml = `<c:scatterChart><c:scatterStyle val="${allSmooth ? 'smoothMarker' : 'lineMarker'}"/><c:varyColors val="0"/>${seriesXml.join('')}${chartDLblsXml}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:scatterChart>`;
  } else if (spec.group === 'bubbleChart') {
    groupXml = `<c:bubbleChart><c:varyColors val="0"/>${seriesXml.join('')}${chartDLblsXml}<c:bubbleScale val="100"/><c:showNegBubbles val="0"/><c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:bubbleChart>`;
  } else if (spec.group === 'radarChart') {
    groupXml = `<c:radarChart><c:radarStyle val="${chart.radarFill === false ? 'marker' : 'filled'}"/><c:varyColors val="0"/>${seriesXml.join('')}${chartDLblsXml}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:radarChart>`;
  } else {
    groupXml = `<c:${spec.group}><c:varyColors val="1"/>${seriesXml.join('')}${chartDLblsXml}<c:firstSliceAng val="0"/>${spec.group === 'doughnutChart' ? '<c:holeSize val="50"/>' : ''}</c:${spec.group}>`;
  }

  const horizontal = spec.barDir === 'bar';
  const isLogAxis = (chart.valueAxisScale ?? chart.yAxisScale) === 'log';
  const rawLogBase = chart.valueAxisLogBase ?? chart.logBase;
  const logBase = isLogAxis
    ? Math.min(1000, Math.max(2, Number(rawLogBase) || 10))
    : undefined;
  let axesXml = '';
  if (!isPie) {
    if (isXYAxes) {
      axesXml =
        `<c:valAx><c:axId val="${catAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${valAxId}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>` +
        `<c:valAx><c:axId val="${valAxId}"/><c:scaling>${logBase ? `<c:logBase val="${logBase}"/>` : ''}<c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${catAxId}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;
    } else {
      const secondaryAxesXml = useSecondaryRightAxis
        ? `<c:catAx><c:axId val="${catAx2Id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="t"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="none"/><c:crossAx val="${valAx2Id}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>` +
          `<c:valAx><c:axId val="${valAx2Id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="r"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${catAx2Id}"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>`
        : '';
      axesXml =
        `<c:catAx><c:axId val="${catAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? 'l' : 'b'}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${valAxId}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
        `<c:valAx><c:axId val="${valAxId}"/><c:scaling>${logBase ? `<c:logBase val="${logBase}"/>` : ''}<c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? 'b' : 'l'}"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${catAxId}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>` +
        secondaryAxesXml;
    }
  }

  const titleXml = chart.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeXml(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : '';

  const hideLegend = chart.showLegend === false || chart.legendPosition === 'none';
  const legendXml = hideLegend
    ? ''
    : `<c:legend><c:legendPos val="${LEGEND_POS_TO_OOXML[chart.legendPosition ?? 'right'] ?? 'r'}"/><c:overlay val="${chart.legendOverlay ? 1 : 0}"/></c:legend>`;

  return {
    ok: true,
    xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${DRAWING_MAIN_NS}" xmlns:r="${REL_NS}"><c:roundedCorners val="0"/><c:chart>${titleXml}<c:plotArea><c:layout/>${groupXml}${axesXml}</c:plotArea>${legendXml}<c:plotVisOnly val="${chart.plotVisibleOnly === false ? 0 : 1}"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`,
  };
}

/**
 * Builds `xl/charts/chartN.xml` for a native-exportable `ISheetFloatingChart`.
 * Returns `null` when unsupported or referencing a missing sheet / invalid range.
 */
export function buildXlsxChartPartXml(
  chart: ISheetFloatingChart,
  ownerSheet: Partial<IWorksheetData>,
  workbook: Partial<IWorkbookData>
): string | null {
  const res = buildXlsxChartPartXmlWithResult(chart, ownerSheet, workbook);
  return res.ok ? res.xml : null;
}
