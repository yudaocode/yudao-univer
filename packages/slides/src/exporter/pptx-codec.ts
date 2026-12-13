import { generateRandomId, Tools } from '@univerjs/core';
import {
  createDefaultSlideLayouts,
  createDefaultSlideMasters,
  createDefaultSlideUnitData,
  syncTextAndParagraphs,
} from '../models/slide-unit-model';
import {
  renderSlideChartToSvg,
  renderSlideMediaToSvgDataUri,
  renderSlideSmartArtToSvgDataUri,
  resolveChartPalette,
  resolveConnectorEndpoints,
  svgToDataUri,
} from '../renderers/slide-vector-renderers';
import {
  compileSlidesWithDataset,
  type ICompileSlideTemplateOptions,
} from '../template/slide-template-engine';
import {
  getDefaultSmartArtUrnForLayout,
  type ISlideAnimation,
  type ISlideBackground,
  type ISlideChartElement,
  type ISlideChartSeries,
  type ISlideCommentThread,
  type ISlideConnectorElement,
  type ISlideDeckPermissionConfig,
  type ISlideElement,
  type ISlideElementAction,
  type ISlideGroupElement,
  type ISlideImageElement,
  type ISlideLayout,
  type ISlideMaster,
  type ISlideMediaBookmark,
  type ISlideMediaElement,
  type ISlidePage,
  type ISlideParagraph,
  type ISlideSection,
  type ISlideShapeElement,
  type ISlideShowSettings,
  type ISlideSize,
  type ISlideSmartArtElement,
  type ISlideTableCell,
  type ISlideTableElement,
  type ISlideTextElement,
  type ISlideTheme,
  type ISlideTransition,
  type ISlideUnitData,
  type ISmartArtData,
  type ISmartArtDataNode,
  rebuildSmartArtPresentationShapes,
  resolveSmartArtCategoryAndLayout,
  ShapeTypeEnum,
  SLIDE_SIZE_PRESETS,
  SLIDE_THEME_PRESETS,
  type SlideAnimationCategory,
  type SlideAnimationEffect,
  type SlideAnimationTrigger,
  type SlideChartType,
  type SlideConnectorKind,
  type SlideDirection,
  type SlideShapeKind,
  type SlideTextWarpPreset,
  type SlideTransitionType,
  SmartArtDirectionEnum,
  SmartArtNodeRoleEnum,
  SmartArtTextFontSizeModeEnum,
  smartArtDataToItems,
  smartArtItemsToData,
} from '../types/slide-data';
import {
  decryptPptxBytes,
  encryptPptxBytes,
  type IPptxEncryptionOptions,
  isEncryptedPptxBytes,
} from './pptx-encryption';
import { type IZipFileEntry, packZipSync, unpackZipSync } from './zip-codec';

export const EMU_PER_PT = 12700;

export function ptToEmu(pt: number): number {
  return Math.round((Number.isFinite(pt) ? pt : 0) * EMU_PER_PT);
}

export function emuToPt(emu: number): number {
  return Number(((Number.isFinite(emu) ? emu : 0) / EMU_PER_PT).toFixed(2));
}

export interface IPptxExportOptions {
  /** Optional datasets compiled via `compileSlidesWithDataset` prior to OpenXML serialization */
  datasets?: Record<string, unknown>;
  templateOptions?: ICompileSlideTemplateOptions;
  /** Document author written to `docProps/core.xml` */
  author?: string;
  /** Optional password to encrypt the exported `.pptx` inside an OLE2 `EncryptionInfo` + `EncryptedPackage` container */
  password?: string;
  encryptionOptions?: IPptxEncryptionOptions;
}

export interface IPptxImportOptions {
  unitId?: string;
  name?: string;
  /** Password required when importing an encrypted `.pptx` container */
  password?: string;
}

function escapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function unescapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

function normalizeHex6(color: string | undefined, fallback = '000000'): string {
  if (!color) return fallback;
  const trimmed = color.trim();
  const hexMatch = trimmed.match(/^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{3})$/);
  if (hexMatch) {
    const h = hexMatch[1];
    if (h.length === 3) {
      return `${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}`.toUpperCase();
    }
    return h.toUpperCase();
  }
  const rgbMatch = trimmed.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgbMatch) {
    const toH = (v: string) => Math.max(0, Math.min(255, Number(v))).toString(16).padStart(2, '0');
    return `${toH(rgbMatch[1])}${toH(rgbMatch[2])}${toH(rgbMatch[3])}`.toUpperCase();
  }
  return fallback;
}

function base64ToUint8Array(b64: string): Uint8Array {
  const clean = b64.replace(/\s+/g, '');
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(clean, 'base64'));
  }
  const bin = atob(clean);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function uint8ArrayToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let bin = '';
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
  return btoa(bin);
}

// 1x1 transparent PNG fallback for non-dataURL external URLs in offline export
const FALLBACK_1X1_PNG = base64ToUint8Array(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
);

function decodeImageSource(src: string): { bytes: Uint8Array; ext: 'png' | 'jpeg' | 'gif' | 'svg'; mime: string } {
  if (src.startsWith('data:')) {
    const commaIdx = src.indexOf(',');
    if (commaIdx > 0) {
      const header = src.slice(5, commaIdx);
      const payload = src.slice(commaIdx + 1);
      const isBase64 = /;base64/i.test(header);
      const mime = header.split(';')[0] || 'image/png';
      const bytes = isBase64
        ? base64ToUint8Array(payload)
        : new TextEncoder().encode(decodeURIComponent(payload));
      if (mime.includes('svg')) return { bytes, ext: 'svg', mime: 'image/svg+xml' };
      if (mime.includes('jpeg') || mime.includes('jpg')) return { bytes, ext: 'jpeg', mime: 'image/jpeg' };
      if (mime.includes('gif')) return { bytes, ext: 'gif', mime: 'image/gif' };
      return { bytes, ext: 'png', mime: 'image/png' };
    }
  }
  return { bytes: FALLBACK_1X1_PNG, ext: 'png', mime: 'image/png' };
}

const SHAPE_TO_OOXML_PRST: Record<SlideShapeKind, string> = {
  rect: 'rect',
  roundRect: 'roundRect',
  ellipse: 'ellipse',
  triangle: 'triangle',
  diamond: 'diamond',
  parallelogram: 'parallelogram',
  pentagon: 'pentagon',
  hexagon: 'hexagon',
  octagon: 'octagon',
  star5: 'star5',
  star: 'star5',
  rightArrow: 'rightArrow',
  arrowRight: 'rightArrow',
  leftArrow: 'leftArrow',
  chevron: 'chevron',
  callout: 'wedgeRectCallout',
  cloud: 'cloud',
  plus: 'mathPlus',
  custom: 'rect',
};

const TEXT_WARP_TO_OOXML: Record<Exclude<SlideTextWarpPreset, 'none'>, string> = {
  archUp: 'textArchUp',
  archDown: 'textArchDown',
  wave: 'textWave1',
  inflate: 'textInflate',
  slantUp: 'textSlantUp',
};

const OOXML_TO_TEXT_WARP: Record<string, SlideTextWarpPreset> = {
  textNoShape: 'none',
  textPlain: 'none',
  textArchUp: 'archUp',
  textArchUpPour: 'archUp',
  textCurveUp: 'archUp',
  archUp: 'archUp',
  textArchDown: 'archDown',
  textArchDownPour: 'archDown',
  textCurveDown: 'archDown',
  archDown: 'archDown',
  textWave1: 'wave',
  textWave2: 'wave',
  textDoubleWave1: 'wave',
  wave: 'wave',
  textInflate: 'inflate',
  textInflateBottom: 'inflate',
  textInflateTop: 'inflate',
  inflate: 'inflate',
  textSlantUp: 'slantUp',
  textCanUp: 'slantUp',
  slantUp: 'slantUp',
};

const OOXML_PRST_TO_SHAPE: Record<string, SlideShapeKind> = {
  rect: 'rect',
  roundRect: 'roundRect',
  ellipse: 'ellipse',
  triangle: 'triangle',
  rtTriangle: 'triangle',
  diamond: 'diamond',
  parallelogram: 'parallelogram',
  pentagon: 'pentagon',
  hexagon: 'hexagon',
  octagon: 'octagon',
  star5: 'star5',
  rightArrow: 'rightArrow',
  leftArrow: 'leftArrow',
  chevron: 'chevron',
  homePlate: 'chevron',
  wedgeRectCallout: 'callout',
  wedgeRoundRectCallout: 'callout',
  cloud: 'cloud',
  mathPlus: 'plus',
  plus: 'plus',
};

function mapAlignToOoxml(align?: string): string {
  if (align === 'center') return 'ctr';
  if (align === 'right') return 'r';
  if (align === 'justify') return 'just';
  return 'l';
}

function mapOoxmlToAlign(algn?: string): 'left' | 'center' | 'right' | 'justify' {
  if (algn === 'ctr') return 'center';
  if (algn === 'r') return 'right';
  if (algn === 'just') return 'justify';
  return 'left';
}

function extractPrimaryFontName(fontStack: string | undefined, fallback = 'PingFang SC'): string {
  if (!fontStack) return fallback;
  const first = fontStack.split(',')[0]?.trim().replace(/^['"]|['"]$/g, '');
  return first || fallback;
}

function buildThemeXml(theme: ISlideTheme): string {
  const c = theme.colors;
  const major = escapeXml(extractPrimaryFontName(theme.majorFont, 'PingFang SC'));
  const minor = escapeXml(extractPrimaryFontName(theme.minorFont, 'PingFang SC'));
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${escapeXml(theme.name)}">
  <a:themeElements>
    <a:clrScheme name="${escapeXml(theme.name)}">
      <a:dk1><a:srgbClr val="${normalizeHex6(c.text, '0F172A')}"/></a:dk1>
      <a:lt1><a:srgbClr val="${normalizeHex6(c.background, 'FFFFFF')}"/></a:lt1>
      <a:dk2><a:srgbClr val="${normalizeHex6(c.secondary, '1E293B')}"/></a:dk2>
      <a:lt2><a:srgbClr val="${normalizeHex6(c.primary, '1D4ED8')}"/></a:lt2>
      <a:accent1><a:srgbClr val="${normalizeHex6(c.accent1, '2563EB')}"/></a:accent1>
      <a:accent2><a:srgbClr val="${normalizeHex6(c.accent2, '0EA5E9')}"/></a:accent2>
      <a:accent3><a:srgbClr val="${normalizeHex6(c.accent3, '10B981')}"/></a:accent3>
      <a:accent4><a:srgbClr val="${normalizeHex6(c.accent4, 'F59E0B')}"/></a:accent4>
      <a:accent5><a:srgbClr val="${normalizeHex6(c.accent5, '8B5CF6')}"/></a:accent5>
      <a:accent6><a:srgbClr val="${normalizeHex6(c.accent6, 'EC4899')}"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink>
      <a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="UniverSlidesFontScheme">
      <a:majorFont>
        <a:latin typeface="${major}"/>
        <a:ea typeface="${major}"/>
        <a:cs typeface="${major}"/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="${minor}"/>
        <a:ea typeface="${minor}"/>
        <a:cs typeface="${minor}"/>
      </a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="UniverSlidesFmtScheme">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;
}

function buildChartXml(chart: ISlideChartElement, theme: ISlideTheme): string {
  const palette = resolveChartPalette(chart.colors, theme);
  const categories = chart.categories.length > 0 ? chart.categories : ['Q1', 'Q2', 'Q3', 'Q4'];
  const series =
    chart.series.length > 0
      ? chart.series
      : [{ name: 'Series 1', values: categories.map((_, i) => (i + 1) * 20) }];

  const buildSerXml = (s: ISlideChartSeries, idx: number, includeCatVal = true, isScatter = false): string => {
    const clr = normalizeHex6(s.color || palette[idx % palette.length], '2563EB');
    const ptCount = categories.length;
    const catCachePts = categories
      .map((cat, i) => `<c:pt idx="${i}"><c:v>${escapeXml(cat)}</c:v></c:pt>`)
      .join('');
    const valCachePts = categories
      .map((_, i) => `<c:pt idx="${i}"><c:v>${Number.isFinite(Number(s.values[i])) ? Number(s.values[i]) : 0}</c:v></c:pt>`)
      .join('');

    if (isScatter) {
      const xPts = categories.map((_, i) => `<c:pt idx="${i}"><c:v>${i + 1}</c:v></c:pt>`).join('');
      return `<c:ser>
        <c:idx val="${idx}"/><c:order val="${idx}"/>
        <c:tx><c:v>${escapeXml(s.name)}</c:v></c:tx>
        <c:spPr><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill></c:spPr>
        <c:xVal><c:numLit><c:ptCount val="${ptCount}"/>${xPts}</c:numLit></c:xVal>
        <c:yVal><c:numLit><c:ptCount val="${ptCount}"/>${valCachePts}</c:numLit></c:yVal>
      </c:ser>`;
    }

    return `<c:ser>
      <c:idx val="${idx}"/><c:order val="${idx}"/>
      <c:tx><c:v>${escapeXml(s.name)}</c:v></c:tx>
      <c:spPr><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="${clr}"/></a:solidFill></a:ln></c:spPr>
      ${
        includeCatVal
          ? `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${ptCount + 1}</c:f><c:strCache><c:ptCount val="${ptCount}"/>${catCachePts}</c:strCache></c:strRef></c:cat>
      <c:val><c:numRef><c:f>Sheet1!$B$2:$B$${ptCount + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${ptCount}"/>${valCachePts}</c:numCache></c:numRef></c:val>`
          : ''
      }
    </c:ser>`;
  };

  const catAxId = '110001';
  const valAxId = '110002';
  const axesXml = `<c:catAx>
      <c:axId val="${catAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling>
      <c:delete val="0"/><c:axPos val="b"/><c:crossAx val="${valAxId}"/>
    </c:catAx>
    <c:valAx>
      <c:axId val="${valAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling>
      <c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="${catAxId}"/>
    </c:valAx>`;

  let plotInnerXml = '';
  const ct = chart.chartType;

  if (ct === 'pie') {
    plotInnerXml = `<c:pieChart><c:varyColors val="1"/>${buildSerXml(series[0], 0)}</c:pieChart>`;
  } else if (ct === 'pie3d') {
    plotInnerXml = `<c:pie3DChart><c:varyColors val="1"/>${buildSerXml(series[0], 0)}</c:pie3DChart>`;
  } else if (ct === 'doughnut' || ct === 'sunburst') {
    plotInnerXml = `<c:doughnutChart><c:varyColors val="1"/>${buildSerXml(series[0], 0)}<c:holeSize val="54"/></c:doughnutChart>`;
  } else if (ct === 'line') {
    plotInnerXml = `<c:lineChart><c:grouping val="standard"/>${series.map((s, i) => buildSerXml(s, i)).join('')}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:lineChart>${axesXml}`;
  } else if (ct === 'area') {
    plotInnerXml = `<c:areaChart><c:grouping val="standard"/>${series.map((s, i) => buildSerXml(s, i)).join('')}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:areaChart>${axesXml}`;
  } else if (ct === 'radar') {
    plotInnerXml = `<c:radarChart><c:radarStyle val="marker"/>${series.map((s, i) => buildSerXml(s, i)).join('')}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:radarChart>${axesXml}`;
  } else if (ct === 'scatter' || ct === 'bubble') {
    const valXAx = `<c:valAx><c:axId val="${catAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="${valAxId}"/></c:valAx>
    <c:valAx><c:axId val="${valAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="${catAxId}"/></c:valAx>`;
    plotInnerXml = `<c:scatterChart><c:scatterStyle val="lineMarker"/>${series.map((s, i) => buildSerXml(s, i, true, true)).join('')}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:scatterChart>${valXAx}`;
  } else if (ct === 'combo') {
    const colItems = series
      .map((s, idx) => ({ s, idx }))
      .filter((x) => (x.s.seriesType ?? (x.idx === series.length - 1 && series.length > 1 ? 'line' : 'column')) === 'column');
    const lineItems = series
      .map((s, idx) => ({ s, idx }))
      .filter((x) => (x.s.seriesType ?? (x.idx === series.length - 1 && series.length > 1 ? 'line' : 'column')) === 'line');
    plotInnerXml = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${colItems.map(({ s, idx }) => buildSerXml(s, idx)).join('')}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:barChart>
    <c:lineChart><c:grouping val="standard"/>${lineItems.map(({ s, idx }) => buildSerXml(s, idx)).join('')}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:lineChart>${axesXml}`;
  } else if (ct === 'column3d' || ct === 'bar3d') {
    const barDir = ct === 'bar3d' ? 'bar' : 'col';
    plotInnerXml = `<c:bar3DChart><c:barDir val="${barDir}"/><c:grouping val="clustered"/>${series.map((s, i) => buildSerXml(s, i)).join('')}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:bar3DChart>${axesXml}`;
  } else {
    const barDir = ct === 'bar' || ct === 'barStacked' ? 'bar' : 'col';
    const grouping = ct === 'columnStacked' || ct === 'barStacked' ? 'stacked' : 'clustered';
    plotInnerXml = `<c:barChart><c:barDir val="${barDir}"/><c:grouping val="${grouping}"/>${series.map((s, i) => buildSerXml(s, i)).join('')}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:barChart>${axesXml}`;
  }

  const titleXml = chart.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1300" b="1"/><a:t>${escapeXml(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : `<c:autoTitleDeleted val="1"/>`;

  const legendXml =
    chart.showLegend !== false
      ? `<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>`
      : '';

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart>
    ${titleXml}
    <c:plotArea>
      <c:layout/>
      ${plotInnerXml}
    </c:plotArea>
    ${legendXml}
    <c:plotVisOnly val="1"/>
  </c:chart>
</c:chartSpace>`;
}

function buildTextBodyXml(el: ISlideTextElement, theme: ISlideTheme): string {
  const anchor = el.verticalAlign === 'middle' ? 'ctr' : el.verticalAlign === 'bottom' ? 'b' : 't';
  const pad = ptToEmu(el.paddingPt ?? 6);
  const synced = syncTextAndParagraphs(el);
  const paragraphs: ISlideParagraph[] =
    synced.paragraphs && synced.paragraphs.length > 0
      ? synced.paragraphs
      : [{ runs: [{ text: synced.text || '' }], align: synced.align, bullet: synced.bullet }];

  const pXml = paragraphs
    .map((p) => {
      const algn = mapAlignToOoxml(p.align ?? el.align);
      const lvl = Math.max(0, Math.min(8, p.level ?? 0));
      const bulletVal = p.bullet ?? el.bullet;
      let bulletXml = '<a:buNone/>';
      if (bulletVal === 'number') {
        bulletXml = '<a:buAutoNum type="arabicPeriod"/>';
      } else if (bulletVal) {
        const ch = bulletVal === 'square' ? '▪' : '•';
        bulletXml = `<a:buChar char="${ch}"/>`;
      }

      const runs = p.runs.length > 0 ? p.runs : [{ text: '' }];
      const rXml = runs
        .map((r) => {
          const sz = Math.round((r.fontSize ?? el.fontSize ?? 18) * 100);
          const isBold =
            r.bold ??
            (el.fontWeight === 'bold' || (typeof el.fontWeight === 'number' && el.fontWeight >= 600));
          const isItalic = r.italic ?? el.italic ?? false;
          const isUnderline = r.underline ?? el.underline ?? false;
          const hex = normalizeHex6(r.color ?? el.color ?? theme.colors.text, '0F172A');
          const fontName = escapeXml(extractPrimaryFontName(r.fontFamily ?? el.fontFamily ?? theme.minorFont));

          let fillXml = `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
          let effectXml = '';
          if (el.wordArt?.enabled) {
            const g1 = normalizeHex6(el.wordArt.gradientFrom, '2563EB');
            const g2 = normalizeHex6(el.wordArt.gradientTo, '10B981');
            const ang = Math.round((el.wordArt.gradientAngleDeg ?? 0) * 60000);
            fillXml = `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${g1}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${g2}"/></a:gs></a:gsLst><a:lin ang="${ang}" scaled="1"/></a:gradFill>`;
            if (el.wordArt.shadowColor) {
              effectXml = `<a:effectLst><a:outerShdw blurRad="${ptToEmu(el.wordArt.shadowBlur ?? 4)}" dist="${ptToEmu(Math.hypot(el.wordArt.shadowOffsetX ?? 0, el.wordArt.shadowOffsetY ?? 3))}"><a:srgbClr val="${normalizeHex6(el.wordArt.shadowColor, '0F172A')}"><a:alpha val="55000"/></a:srgbClr></a:outerShdw></a:effectLst>`;
            }
          }

          return `<a:r>
            <a:rPr lang="zh-CN" altLang="en-US" sz="${sz}"${isBold ? ' b="1"' : ''}${isItalic ? ' i="1"' : ''}${isUnderline ? ' u="sng"' : ''} dirty="0">
              ${fillXml}
              ${effectXml}
              <a:latin typeface="${fontName}"/><a:ea typeface="${fontName}"/>
            </a:rPr>
            <a:t>${escapeXml(r.text)}</a:t>
          </a:r>`;
        })
        .join('');

      return `<a:p><a:pPr algn="${algn}" lvl="${lvl}">${bulletXml}</a:pPr>${rXml}</a:p>`;
    })
    .join('');

  const warpXml =
    el.textWarp && el.textWarp !== 'none'
      ? `<a:prstTxWarp prst="${TEXT_WARP_TO_OOXML[el.textWarp]}"><a:avLst/></a:prstTxWarp>`
      : '';
  const bodyPrXml = warpXml
    ? `<a:bodyPr wrap="square" lIns="${pad}" tIns="${pad}" rIns="${pad}" bIns="${pad}" anchor="${anchor}">${warpXml}</a:bodyPr>`
    : `<a:bodyPr wrap="square" lIns="${pad}" tIns="${pad}" rIns="${pad}" bIns="${pad}" anchor="${anchor}"/>`;

  return `<p:txBody>
    ${bodyPrXml}
    <a:lstStyle/>
    ${pXml}
  </p:txBody>`;
}

function buildTransitionXml(tr?: ISlideTransition): string {
  if (!tr || tr.type === 'none') return '';
  const durMs = tr.durationMs ?? 500;
  const spd = durMs <= 300 ? 'fast' : durMs >= 800 ? 'slow' : 'med';
  const advAttr =
    tr.advanceAfterMs && tr.advanceAfterMs > 0 ? ` advTm="${Math.round(tr.advanceAfterMs)}"` : '';
  const dir = tr.direction === 'right' ? 'r' : tr.direction === 'up' ? 'u' : tr.direction === 'down' ? 'd' : 'l';

  if (tr.type === 'morph') {
    return `<p:transition xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" spd="${spd}"${advAttr}><p159:morph option="byObject"/></p:transition>`;
  }

  let inner = '<p:fade/>';
  if (tr.type === 'push') inner = `<p:push dir="${dir}"/>`;
  else if (tr.type === 'wipe') inner = `<p:wipe dir="${dir}"/>`;
  else if (tr.type === 'split') inner = `<p:split orient="horz" dir="out"/>`;
  else if (tr.type === 'zoom') inner = `<p:zoom dir="in"/>`;

  return `<p:transition spd="${spd}"${advAttr}>${inner}</p:transition>`;
}

function isMotionAnimation(anim: ISlideAnimation): boolean {
  return (
    anim.category === 'motionPath' ||
    anim.effect === 'motionLine' ||
    anim.effect === 'motionArc' ||
    anim.effect === 'motionLoop' ||
    anim.effect === 'motionCustom' ||
    Boolean(anim.motionPathSvg && anim.motionPathSvg.trim().length > 0)
  );
}

function resolveMotionPathSvg(anim: ISlideAnimation): string {
  if (anim.motionPathSvg && anim.motionPathSvg.trim().length > 0) {
    return anim.motionPathSvg.trim();
  }
  if (anim.effect === 'motionArc') {
    return 'M 0 0 C 0.125 0.25 0.375 0.25 0.5 0';
  }
  if (anim.effect === 'motionLoop') {
    return 'M 0 0 C 0.2 -0.2 0.2 0.2 0 0 Z';
  }
  if (anim.effect === 'motionLine') {
    if (anim.direction === 'left') return 'M 0 0 L -0.25 0';
    if (anim.direction === 'up') return 'M 0 0 L 0 -0.25';
    if (anim.direction === 'down') return 'M 0 0 L 0 0.25';
    return 'M 0 0 L 0.25 0';
  }
  return 'M 0 0 L 0.25 0.25';
}

function buildTimingXml(
  animations: ISlideAnimation[],
  elIdToSpId: Map<string, number>
): string {
  if (!animations || animations.length === 0) return '';
  const validAnims = animations.filter((a) => elIdToSpId.has(a.elementId));
  if (validAnims.length === 0) return '';

  let nextTnId = 3;
  let nextBhvrId = 100;

  const buildAnimNodeXml = (anim: ISlideAnimation): string => {
    const spId = elIdToSpId.get(anim.elementId)!;
    const isMotion = isMotionAnimation(anim);
    const presetClass = isMotion
      ? 'path'
      : anim.category === 'emphasis'
        ? 'emph'
        : anim.category === 'exit'
          ? 'exit'
          : 'entr';
    const nodeType =
      anim.trigger === 'withPrevious'
        ? 'withEffect'
        : anim.trigger === 'afterPrevious'
          ? 'afterEffect'
          : 'clickEffect';
    const presetId = isMotion
      ? anim.effect === 'motionArc'
        ? 12
        : anim.effect === 'motionLoop'
          ? 25
          : anim.effect === 'motionCustom'
            ? 0
            : 1
      : anim.effect === 'fadeIn' || anim.effect === 'fadeOut'
        ? 10
        : anim.effect === 'flyIn'
          ? 2
          : anim.effect === 'zoomIn'
            ? 23
            : anim.effect === 'wipe'
              ? 22
              : anim.effect === 'pulse'
                ? 26
                : 1;
    const dur = Math.max(100, anim.durationMs || 500);
    const delay = Math.max(0, anim.delayMs || 0);
    const cTnId = nextTnId++;
    const bhvrId = nextBhvrId++;

    const childBhvrXml = isMotion
      ? `<p:animMotion path="${escapeXml(resolveMotionPathSvg(anim))}" origin="layout" pathEditMode="relative">
              <p:cBhvr>
                <p:cTn id="${bhvrId}" dur="${dur}" fill="hold" grpId="0" customEffect="${escapeXml(anim.effect)}"/>
                <p:tgtEl><p:spTgt spid="${spId}"/></p:tgtEl>
              </p:cBhvr>
            </p:animMotion>`
      : `<p:set>
              <p:cBhvr>
                <p:cTn id="${bhvrId}" dur="1" fill="hold" grpId="0" customEffect="${escapeXml(anim.effect)}"/>
                <p:tgtEl><p:spTgt spid="${spId}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
              </p:cBhvr>
              <p:to><p:strVal val="visible"/></p:to>
            </p:set>`;

    return `<p:par>
        <p:cTn id="${cTnId}" presetID="${presetId}" presetClass="${presetClass}" presetSubtype="0" nodeType="${nodeType}" dur="${dur}">
          <p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>
          <p:childTnLst>
            ${childBhvrXml}
          </p:childTnLst>
        </p:cTn>
      </p:par>`;
  };

  const mainAnims: ISlideAnimation[] = [];
  const interactiveByTriggerSpId = new Map<number, ISlideAnimation[]>();

  for (const anim of validAnims) {
    const trigSpId = anim.triggerElementId ? elIdToSpId.get(anim.triggerElementId) : undefined;
    if (trigSpId !== undefined) {
      const bucket = interactiveByTriggerSpId.get(trigSpId) ?? [];
      bucket.push(anim);
      interactiveByTriggerSpId.set(trigSpId, bucket);
    } else {
      mainAnims.push(anim);
    }
  }

  const mainSeqXml = `<p:seq concurrent="1" nextAc="seek">
              <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                <p:childTnLst>${mainAnims.map(buildAnimNodeXml).join('')}</p:childTnLst>
              </p:cTn>
            </p:seq>`;

  const interactiveSeqsXml = Array.from(interactiveByTriggerSpId.entries())
    .map(([triggerSpId, trigAnims]) => {
      const seqId = nextTnId++;
      return `<p:seq concurrent="1" nextAc="seek">
              <p:cTn id="${seqId}" dur="indefinite" restart="whenNotActive" nodeType="interactiveSeq">
                <p:stCondLst>
                  <p:cond evt="onClick" delay="0">
                    <p:tgtEl><p:spTgt spid="${triggerSpId}"/></p:tgtEl>
                  </p:cond>
                </p:stCondLst>
                <p:childTnLst>${trigAnims.map(buildAnimNodeXml).join('')}</p:childTnLst>
              </p:cTn>
            </p:seq>`;
    })
    .join('');

  return `<p:timing>
    <p:tnLst>
      <p:par>
        <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
          <p:childTnLst>
            ${mainSeqXml}${interactiveSeqsXml}
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:tnLst>
  </p:timing>`;
}

function encodeElementMetaDescr(meta: Record<string, unknown>): string {
  return `univer-slide-meta:${encodeURIComponent(JSON.stringify(meta))}`;
}

function decodeElementMetaDescr(descr?: string): Record<string, unknown> | null {
  if (!descr || !descr.startsWith('univer-slide-meta:')) return null;
  try {
    return JSON.parse(decodeURIComponent(descr.slice('univer-slide-meta:'.length)));
  } catch {
    return null;
  }
}

/**
 * Synchronous Pure-TS OpenXML `.pptx` writer.
 */
export function exportPptxBytesSync(
  rawSnapshot: ISlideUnitData,
  options?: IPptxExportOptions
): Uint8Array {
  const snapshot = options?.datasets
    ? compileSlidesWithDataset(rawSnapshot, options.datasets, options.templateOptions)
    : Tools.deepClone(rawSnapshot);

  const files: IZipFileEntry[] = [];
  const mediaExts = new Set<string>();
  let mediaCounter = 0;
  let chartCounter = 0;
  let diagramCounter = 0;

  const slideCount = snapshot.slideOrder.length;
  const cx = ptToEmu(snapshot.slideSize.widthPt || 960);
  const cy = ptToEmu(snapshot.slideSize.heightPt || 540);
  const szType =
    snapshot.slideSize.preset === '4:3'
      ? 'screen4x3'
      : snapshot.slideSize.preset === 'A4'
        ? 'A4'
        : snapshot.slideSize.preset === '16:9'
          ? 'screen16x9'
          : 'custom';

  const contentTypeOverrides: string[] = [
    `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>`,
    `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>`,
    `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`,
    `<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`,
    `<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>`,
    `<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>`,
    `<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>`,
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`,
    `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>`,
  ];

  // Build each slide + notesSlide + charts + media
  snapshot.slideOrder.forEach((slideId, sIdx) => {
    const slideNum = sIdx + 1;
    const slide = snapshot.slides[slideId];
    if (!slide) return;

    contentTypeOverrides.push(
      `<Override PartName="/ppt/slides/slide${slideNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    );

    const slideRels: Array<{ id: string; type: string; target: string; targetMode?: 'External' }> = [
      {
        id: 'rIdLayout1',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout',
        target: '../slideLayouts/slideLayout1.xml',
      },
    ];
    let actionCounter = 0;

    const buildCNvPrTag = (
      spId: number,
      el: ISlideElement,
      metaPayload?: Record<string, unknown>
    ): string => {
      let cNvName = el.name || el.type;
      let mergedMeta = metaPayload ? { ...metaPayload } : undefined;
      if (el.isDecorative !== undefined) {
        mergedMeta = { ...(mergedMeta ?? {}), isDecorative: el.isDecorative };
      }
      if (el.locked !== undefined) {
        mergedMeta = { ...(mergedMeta ?? {}), locked: el.locked };
      }
      if (el.morphName && el.morphName.trim().length > 0) {
        const cleanMorph = el.morphName.trim().startsWith('!!')
          ? el.morphName.trim().slice(2).trim()
          : el.morphName.trim();
        if (cleanMorph) {
          cNvName = `!!${cleanMorph}`;
          if (el.name && el.name !== cNvName) {
            mergedMeta = { ...(mergedMeta ?? {}), displayName: el.name };
          }
        }
      }

      const hasAltText = Boolean(el.altText && el.altText.trim().length > 0);
      const descrAttr = hasAltText
        ? ` descr="${escapeXml(el.altText!)}"`
        : mergedMeta
          ? ` descr="${escapeXml(encodeElementMetaDescr(mergedMeta))}"`
          : '';
      const titleAttr =
        hasAltText && mergedMeta
          ? ` title="${escapeXml(encodeElementMetaDescr(mergedMeta))}"`
          : '';

      const decorativeExtXml = el.isDecorative
        ? `<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext></a:extLst>`
        : '';

      if (!el.action || el.action.type === 'none') {
        if (decorativeExtXml) {
          return `<p:cNvPr id="${spId}" name="${escapeXml(cNvName)}"${descrAttr}${titleAttr}>${decorativeExtXml}</p:cNvPr>`;
        }
        return `<p:cNvPr id="${spId}" name="${escapeXml(cNvName)}"${descrAttr}${titleAttr}/>`;
      }

      actionCounter += 1;
      const actRelId = `rIdAct${actionCounter}`;
      const hlinkRelType =
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
      const tooltipAttr = el.action.tooltip ? ` tooltip="${escapeXml(el.action.tooltip)}"` : '';
      let hlinkAttrs = '';

      if (
        el.action.type === 'nextSlide' ||
        el.action.type === 'prevSlide' ||
        el.action.type === 'firstSlide' ||
        el.action.type === 'lastSlide' ||
        el.action.type === 'endShow'
      ) {
        const jumpToken =
          el.action.type === 'nextSlide'
            ? 'nextslide'
            : el.action.type === 'prevSlide'
              ? 'previousslide'
              : el.action.type === 'firstSlide'
                ? 'firstslide'
                : el.action.type === 'lastSlide'
                  ? 'lastslide'
                  : 'endshow';
        const actionUri = `ppaction://hlinkshowjump?jump=${jumpToken}`;
        slideRels.push({
          id: actRelId,
          type: hlinkRelType,
          target: actionUri,
          targetMode: 'External',
        });
        hlinkAttrs = `r:id="${actRelId}" action="${actionUri}"${tooltipAttr}`;
      } else if (el.action.type === 'slide') {
        const targetIdx = el.action.targetSlideId
          ? snapshot.slideOrder.indexOf(el.action.targetSlideId)
          : 0;
        const targetSlideNum = (targetIdx >= 0 ? targetIdx : 0) + 1;
        slideRels.push({
          id: actRelId,
          type: hlinkRelType,
          target: `slide${targetSlideNum}.xml`,
        });
        hlinkAttrs = `r:id="${actRelId}" action="ppaction://hlinksldjump"${tooltipAttr}`;
      } else if (el.action.type === 'url') {
        const extUrl = el.action.url || 'https://example.com';
        slideRels.push({
          id: actRelId,
          type: hlinkRelType,
          target: extUrl,
          targetMode: 'External',
        });
        hlinkAttrs = `r:id="${actRelId}"${tooltipAttr}`;
      }

      const hoverXml =
        el.action.trigger === 'hover' ? `<a:hlinkHover ${hlinkAttrs}/>` : '';
      return `<p:cNvPr id="${spId}" name="${escapeXml(cNvName)}"${descrAttr}${titleAttr}><a:hlinkClick ${hlinkAttrs}/>${hoverXml}${decorativeExtXml}</p:cNvPr>`;
    };

    const addMedia = (src: string): string => {
      mediaCounter += 1;
      const decoded = decodeImageSource(src);
      const ext = decoded.ext === 'jpeg' ? 'jpg' : decoded.ext;
      mediaExts.add(ext);
      const mediaFile = `image${mediaCounter}.${ext}`;
      files.push({ name: `ppt/media/${mediaFile}`, content: decoded.bytes });
      const relId = `rIdMedia${mediaCounter}`;
      slideRels.push({
        id: relId,
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        target: `../media/${mediaFile}`,
      });
      return relId;
    };

    // Background XML
    let bgXml = '';
    const bg = slide.background;
    if (bg) {
      if (bg.type === 'gradient' && bg.gradientFrom && bg.gradientTo) {
        const g1 = normalizeHex6(bg.gradientFrom, '0F172A');
        const g2 = normalizeHex6(bg.gradientTo, '1E3A8A');
        const ang = Math.round((bg.gradientAngleDeg ?? 135) * 60000);
        bgXml = `<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${g1}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${g2}"/></a:gs></a:gsLst><a:lin ang="${ang}" scaled="1"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>`;
      } else if (bg.type === 'image' && bg.imageSrc) {
        const bgRelId = addMedia(bg.imageSrc);
        bgXml = `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${bgRelId}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`;
      } else if (bg.color) {
        bgXml = `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${normalizeHex6(bg.color, 'FFFFFF')}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
      }
    }

    // Assign stable integer OOXML shape IDs (>= 2) recursively so connectors, groups, and timing animations can reference them
    const elIdToSpId = new Map<string, number>();
    let nextSpId = 2;
    const assignSpIdsRecursive = (elList: ISlideElement[]) => {
      for (const item of elList) {
        if (!item) continue;
        elIdToSpId.set(item.id, nextSpId++);
        if (item.type === 'group' && item.children?.length) {
          assignSpIdsRecursive(item.children);
        }
      }
    };
    assignSpIdsRecursive(
      slide.elementOrder.map((eid) => slide.elements[eid]).filter((e): e is ISlideElement => Boolean(e))
    );

    const serializeElementNode = (
      el: ISlideElement,
      siblingsMap: Record<string, ISlideElement>
    ): string | null => {
      if (!el || el.hidden) return null;
      const spId = elIdToSpId.get(el.id) ?? nextSpId++;
      const offX = ptToEmu(el.x);
      const offY = ptToEmu(el.y);
      const extCx = Math.max(12700, ptToEmu(el.width));
      const extCy = Math.max(12700, ptToEmu(el.height));
      const rotAttr = el.rotation ? ` rot="${Math.round(el.rotation * 60000)}"` : '';

      if (el.type === 'group') {
        const chExtW =
          el.childExtentWidth && el.childExtentWidth > 0 ? el.childExtentWidth : el.width || 1;
        const chExtH =
          el.childExtentHeight && el.childExtentHeight > 0 ? el.childExtentHeight : el.height || 1;
        const chExtCx = Math.max(12700, ptToEmu(chExtW));
        const chExtCy = Math.max(12700, ptToEmu(chExtH));
        const childMap: Record<string, ISlideElement> = {};
        for (const ch of el.children ?? []) {
          if (ch) childMap[ch.id] = ch;
        }
        const childrenXml = (el.children ?? [])
          .map((ch) => serializeElementNode(ch, childMap))
          .filter((s): s is string => Boolean(s))
          .join('\n');

        return `<p:grpSp>
          <p:nvGrpSpPr>
            ${buildCNvPrTag(spId, el, { kind: 'group', id: el.id })}
            <p:cNvGrpSpPr/>
            <p:nvPr/>
          </p:nvGrpSpPr>
          <p:grpSpPr>
            <a:xfrm${rotAttr}>
              <a:off x="${offX}" y="${offY}"/>
              <a:ext cx="${extCx}" cy="${extCy}"/>
              <a:chOff x="0" y="0"/>
              <a:chExt cx="${chExtCx}" cy="${chExtCy}"/>
            </a:xfrm>
          </p:grpSpPr>
          ${childrenXml}
        </p:grpSp>`;
      }

      if (el.type === 'text') {
        const fillXml = el.fillColor
          ? `<a:solidFill><a:srgbClr val="${normalizeHex6(el.fillColor, 'FFFFFF')}"/></a:solidFill>`
          : '<a:noFill/>';
        const lnXml =
          el.strokeColor && (el.strokeWidth ?? 0) > 0
            ? `<a:ln w="${ptToEmu(el.strokeWidth ?? 1)}"><a:solidFill><a:srgbClr val="${normalizeHex6(el.strokeColor, 'CBD5E1')}"/></a:solidFill></a:ln>`
            : '<a:ln><a:noFill/></a:ln>';
        const textMeta =
          el.wordArt?.enabled || el.placeholderRole || el.datasetBinding || el.textWarp
            ? {
                kind: 'text',
                id: el.id,
                wordArt: el.wordArt,
                placeholderRole: el.placeholderRole,
                datasetBinding: el.datasetBinding,
                textWarp: el.textWarp,
              }
            : { kind: 'text', id: el.id };

        return `<p:sp>
          <p:nvSpPr>
            ${buildCNvPrTag(spId, el, textMeta)}
            <p:cNvSpPr txBox="1"/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm${rotAttr}><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></a:xfrm>
            <a:prstGeom prst="${el.borderRadius ? 'roundRect' : 'rect'}"><a:avLst/></a:prstGeom>
            ${fillXml}
            ${lnXml}
          </p:spPr>
          ${buildTextBodyXml(el, snapshot.theme)}
        </p:sp>`;
      }

      if (el.type === 'shape') {
        const prst = SHAPE_TO_OOXML_PRST[el.shapeType] ?? 'rect';
        const geomXml =
          el.shapeType === 'custom' && el.customPolygons && el.customPolygons.length > 0
            ? `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="${extCx}" h="${extCy}">${el.customPolygons
                .map((ring) =>
                  ring
                    .map(
                      (p, pIdx) =>
                        `${pIdx === 0 ? '<a:moveTo>' : '<a:lnTo>'}<a:pt x="${Math.round(p.x * extCx)}" y="${Math.round(p.y * extCy)}"/>${pIdx === 0 ? '</a:moveTo>' : '</a:lnTo>'}`
                    )
                    .concat('<a:close/>')
                    .join('')
                )
                .join('')}</a:path></a:pathLst></a:custGeom>`
            : `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`;

        const fillXml =
          el.gradientFrom && el.gradientTo
            ? `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${normalizeHex6(el.gradientFrom, '2563EB')}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${normalizeHex6(el.gradientTo, '0EA5E9')}"/></a:gs></a:gsLst><a:lin ang="2700000" scaled="1"/></a:gradFill>`
            : `<a:solidFill><a:srgbClr val="${normalizeHex6(el.fillColor, '2563EB')}"/></a:solidFill>`;
        const dashXml =
          el.strokeDash === 'dashed'
            ? '<a:prstDash val="dash"/>'
            : el.strokeDash === 'dotted'
              ? '<a:prstDash val="sysDot"/>'
              : '';
        const lnXml =
          el.strokeWidth > 0
            ? `<a:ln w="${ptToEmu(el.strokeWidth)}"><a:solidFill><a:srgbClr val="${normalizeHex6(el.strokeColor, '1D4ED8')}"/></a:solidFill>${dashXml}</a:ln>`
            : '<a:ln><a:noFill/></a:ln>';

        const shapeWarpXml =
          el.textWarp && el.textWarp !== 'none'
            ? `<a:prstTxWarp prst="${TEXT_WARP_TO_OOXML[el.textWarp]}"><a:avLst/></a:prstTxWarp>`
            : '';
        const shapeBodyPrXml = shapeWarpXml
          ? `<a:bodyPr wrap="square" anchor="ctr">${shapeWarpXml}</a:bodyPr>`
          : `<a:bodyPr wrap="square" anchor="ctr"/>`;

        const txBodyXml = el.text
          ? `<p:txBody>
              ${shapeBodyPrXml}
              <a:lstStyle/>
              <a:p>
                <a:pPr algn="${mapAlignToOoxml(el.textAlign ?? 'center')}"/>
                <a:r>
                  <a:rPr lang="zh-CN" sz="${Math.round((el.fontSize ?? 16) * 100)}"${el.fontWeight === 'bold' ? ' b="1"' : ''}>
                    <a:solidFill><a:srgbClr val="${normalizeHex6(el.textColor, 'FFFFFF')}"/></a:solidFill>
                  </a:rPr>
                  <a:t>${escapeXml(el.text)}</a:t>
                </a:r>
              </a:p>
            </p:txBody>`
          : shapeWarpXml
            ? `<p:txBody>${shapeBodyPrXml}<a:lstStyle/><a:p/></p:txBody>`
            : '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>';

        return `<p:sp>
          <p:nvSpPr>
            ${buildCNvPrTag(spId, el, {
              kind: 'shape',
              id: el.id,
              shapeType: el.shapeType,
              cornerRadius: el.cornerRadius,
              customPath: el.customPath,
              customPolygons: el.customPolygons,
              textWarp: el.textWarp,
            })}
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm${rotAttr}><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></a:xfrm>
            ${geomXml}
            ${fillXml}
            ${lnXml}
          </p:spPr>
          ${txBodyXml}
        </p:sp>`;
      }

      if (el.type === 'connector') {
        const geom = resolveConnectorEndpoints(el, siblingsMap);
        const minX = Math.min(geom.x1, geom.x2);
        const minY = Math.min(geom.y1, geom.y2);
        const cW = Math.max(12700, ptToEmu(Math.abs(geom.x2 - geom.x1)));
        const cH = Math.max(12700, ptToEmu(Math.abs(geom.y2 - geom.y1)));
        const flipH = geom.x2 < geom.x1 ? ' flipH="1"' : '';
        const flipV = geom.y2 < geom.y1 ? ' flipV="1"' : '';
        const prst =
          el.connectorType === 'elbow'
            ? 'bentConnector3'
            : el.connectorType === 'curved'
              ? 'curvedConnector3'
              : 'line';
        const stCxn =
          el.fromElementId && elIdToSpId.has(el.fromElementId)
            ? `<a:stCxn id="${elIdToSpId.get(el.fromElementId)!}" idx="3"/>`
            : '';
        const endCxn =
          el.toElementId && elIdToSpId.has(el.toElementId)
            ? `<a:endCxn id="${elIdToSpId.get(el.toElementId)!}" idx="1"/>`
            : '';
        const headEnd = el.startArrow ? '<a:headEnd type="triangle"/>' : '';
        const tailEnd = el.endArrow ? '<a:tailEnd type="triangle"/>' : '';
        const dashXml =
          el.strokeDash === 'dashed'
            ? '<a:prstDash val="dash"/>'
            : el.strokeDash === 'dotted'
              ? '<a:prstDash val="sysDot"/>'
              : '';

        return `<p:cxnSp>
          <p:nvCxnSpPr>
            ${buildCNvPrTag(spId, el, {
              kind: 'connector',
              id: el.id,
              label: el.label,
              labelColor: el.labelColor,
              fromElementId: el.fromElementId,
              toElementId: el.toElementId,
              startX: el.startX,
              startY: el.startY,
              endX: el.endX,
              endY: el.endY,
            })}
            <p:cNvCxnSpPr>${stCxn}${endCxn}</p:cNvCxnSpPr>
            <p:nvPr/>
          </p:nvCxnSpPr>
          <p:spPr>
            <a:xfrm${flipH}${flipV}><a:off x="${ptToEmu(minX)}" y="${ptToEmu(minY)}"/><a:ext cx="${cW}" cy="${cH}"/></a:xfrm>
            <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>
            <a:ln w="${ptToEmu(el.strokeWidth || 2)}">
              <a:solidFill><a:srgbClr val="${normalizeHex6(el.strokeColor, '2563EB')}"/></a:solidFill>
              ${dashXml}${headEnd}${tailEnd}
            </a:ln>
          </p:spPr>
        </p:cxnSp>`;
      }

      if (el.type === 'image' || el.type === 'svg') {
        const src = el.svgContent ? svgToDataUri(el.svgContent) : el.src;
        const rId = addMedia(src);
        const picPrst = String(el.prstGeom || el.shapeData?.shapeType || 'rect');
        const adjEntries = Object.entries(el.adjustValues ?? el.shapeData?.adjustValues ?? {});
        const avLstXml =
          adjEntries.length > 0
            ? `<a:avLst>${adjEntries
                .map(([k, v]) => `<a:gd name="${escapeXml(k)}" fmla="val ${Math.round(Number(v) || 0)}"/>`)
                .join('')}</a:avLst>`
            : '<a:avLst/>';
        return `<p:pic>
          <p:nvPicPr>
            ${buildCNvPrTag(spId, el, {
              kind: el.type,
              id: el.id,
              fit: el.fit,
              crop: el.crop,
              prstGeom: el.prstGeom,
              adjustValues: el.adjustValues,
              altText: el.altText,
            })}
            <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
            <p:nvPr/>
          </p:nvPicPr>
          <p:blipFill>
            <a:blip r:embed="${rId}"/>
            <a:stretch><a:fillRect/></a:stretch>
          </p:blipFill>
          <p:spPr>
            <a:xfrm${rotAttr}><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></a:xfrm>
            <a:prstGeom prst="${escapeXml(picPrst)}">${avLstXml}</a:prstGeom>
          </p:spPr>
        </p:pic>`;
      }

      if (el.type === 'table') {
        const gridColsXml = Array.from({ length: el.cols }, (_, c) => {
          const cw = el.colWidths[c] ?? el.width / Math.max(1, el.cols);
          return `<a:gridCol w="${ptToEmu(cw)}"/>`;
        }).join('');

        const borderClr = normalizeHex6(el.borderColor, 'CBD5E1');
        const rowsXml = Array.from({ length: el.rows }, (_, r) => {
          const rh = el.rowHeights[r] ?? el.height / Math.max(1, el.rows);
          const isHeader = el.headerRow !== false && r === 0;
          const cellsXml = Array.from({ length: el.cols }, (__, c) => {
            const cell: ISlideTableCell = el.cells[r]?.[c] ?? { text: '' };
            const spanAttrs = [
              cell.colSpan && cell.colSpan > 1 ? ` gridSpan="${cell.colSpan}"` : '',
              cell.rowSpan && cell.rowSpan > 1 ? ` rowSpan="${cell.rowSpan}"` : '',
              cell.mergedInto && cell.mergedInto.c !== c ? ' hMerge="1"' : '',
              cell.mergedInto && cell.mergedInto.r !== r ? ' vMerge="1"' : '',
            ].join('');

            const bgHex = normalizeHex6(
              cell.bg ||
                (isHeader
                  ? el.headerBg || snapshot.theme.colors.primary
                  : r % 2 === 1
                    ? el.zebraBg || 'F8FAFC'
                    : 'FFFFFF'),
              'FFFFFF'
            );
            const fgHex = normalizeHex6(
              cell.color || (isHeader ? el.headerColor || 'FFFFFF' : snapshot.theme.colors.text),
              '0F172A'
            );
            const bold = cell.bold ?? isHeader;
            const fs = Math.round((cell.fontSize ?? 12) * 100);
            const algn = mapAlignToOoxml(cell.align);
            const borderLn = `<a:lnL w="9525"><a:solidFill><a:srgbClr val="${borderClr}"/></a:solidFill></a:lnL><a:lnR w="9525"><a:solidFill><a:srgbClr val="${borderClr}"/></a:solidFill></a:lnR><a:lnT w="9525"><a:solidFill><a:srgbClr val="${borderClr}"/></a:solidFill></a:lnT><a:lnB w="9525"><a:solidFill><a:srgbClr val="${borderClr}"/></a:solidFill></a:lnB>`;

            return `<a:tc${spanAttrs}>
              <a:txBody>
                <a:bodyPr/>
                <a:lstStyle/>
                <a:p>
                  <a:pPr algn="${algn}"/>
                  <a:r>
                    <a:rPr lang="zh-CN" sz="${fs}"${bold ? ' b="1"' : ''}${cell.italic ? ' i="1"' : ''}>
                      <a:solidFill><a:srgbClr val="${fgHex}"/></a:solidFill>
                    </a:rPr>
                    <a:t>${escapeXml(cell.text)}</a:t>
                  </a:r>
                </a:p>
              </a:txBody>
              <a:tcPr anchor="ctr">
                ${borderLn}
                <a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill>
              </a:tcPr>
            </a:tc>`;
          }).join('');
          return `<a:tr h="${ptToEmu(rh)}">${cellsXml}</a:tr>`;
        }).join('');

        return `<p:graphicFrame>
          <p:nvGraphicFramePr>
            ${buildCNvPrTag(spId, el, {
              kind: 'table',
              id: el.id,
              headerRow: el.headerRow,
              headerBg: el.headerBg,
              headerColor: el.headerColor,
              borderColor: el.borderColor,
              zebraBg: el.zebraBg,
              datasetLoopCode: el.datasetLoopCode,
            })}
            <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
            <p:nvPr/>
          </p:nvGraphicFramePr>
          <p:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></p:xfrm>
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
              <a:tbl>
                <a:tblPr firstRow="${el.headerRow !== false ? '1' : '0'}" bandRow="1"/>
                <a:tblGrid>${gridColsXml}</a:tblGrid>
                ${rowsXml}
              </a:tbl>
            </a:graphicData>
          </a:graphic>
        </p:graphicFrame>`;
      }

      if (el.type === 'chart') {
        chartCounter += 1;
        const chartFile = `chart${chartCounter}.xml`;
        const chartRelId = `rIdChart${chartCounter}`;
        contentTypeOverrides.push(
          `<Override PartName="/ppt/charts/${chartFile}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`
        );
        files.push({
          name: `ppt/charts/${chartFile}`,
          content: buildChartXml(el, snapshot.theme),
        });
        slideRels.push({
          id: chartRelId,
          type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
          target: `../charts/${chartFile}`,
        });

        return `<p:graphicFrame>
          <p:nvGraphicFramePr>
            ${buildCNvPrTag(spId, el, {
              kind: 'chart',
              id: el.id,
              chartType: el.chartType,
              datasetCode: el.datasetCode,
              categoryField: el.categoryField,
              valueFields: el.valueFields,
              showGrid: el.showGrid,
              showValues: el.showValues,
            })}
            <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
            <p:nvPr/>
          </p:nvGraphicFramePr>
          <p:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></p:xfrm>
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${chartRelId}"/>
            </a:graphicData>
          </a:graphic>
        </p:graphicFrame>`;
      }

      if (el.type === 'smartArt') {
        diagramCounter += 1;
        const dIdx = diagramCounter;
        const saData: ISmartArtData = el.smartArtData
          ? Tools.deepClone(el.smartArtData)
          : smartArtItemsToData({
              layout: el.layout ?? el.smartArtType ?? 'process',
              layoutId: el.layoutId,
              items: el.items,
              width: el.width,
              height: el.height,
              rebuildFromItems: true,
            });
        const layoutUrn =
          el.layoutId ||
          saData.layout?.id ||
          getDefaultSmartArtUrnForLayout(el.layout ?? el.smartArtType ?? 'process');
        const { category } = resolveSmartArtCategoryAndLayout(layoutUrn);

        const ptItemsXml: string[] = [`<dgm:pt modelId="0" type="doc"/>`];
        const cxnItemsXml: string[] = [];
        const emittedNodeIds = new Set<string>();

        const emitNodeTree = (nodeId: string, parentModelId: string, ordIdx: number) => {
          const node = saData.nodes[nodeId];
          if (!node || emittedNodeIds.has(nodeId)) return;
          emittedNodeIds.add(nodeId);
          const ptType = node.role === SmartArtNodeRoleEnum.Assistant ? 'asst' : 'node';
          const rawText = node.text?.text ?? '';
          const lines = rawText.split('\n');
          const pXml = lines
            .map(
              (line) =>
                `<a:p><a:r><a:rPr lang="zh-CN" altLang="en-US" sz="1200"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`
            )
            .join('');
          ptItemsXml.push(
            `<dgm:pt modelId="${escapeXml(node.id)}" type="${ptType}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/>${pXml}</dgm:t></dgm:pt>`
          );
          cxnItemsXml.push(
            `<dgm:cxn modelId="cxn-${escapeXml(parentModelId)}-${ordIdx}-${escapeXml(node.id)}" type="parOf" srcId="${escapeXml(parentModelId)}" destId="${escapeXml(node.id)}" srcOrd="${ordIdx}" destOrd="0"/>`
          );
          (node.childIds ?? []).forEach((cid, cIdx) => {
            emitNodeTree(cid, node.id, cIdx);
          });
        };

        saData.rootNodeIds.forEach((rid, rIdx) => {
          emitNodeTree(rid, '0', rIdx);
        });
        Object.keys(saData.nodes).forEach((nid) => {
          if (!emittedNodeIds.has(nid)) {
            emitNodeTree(nid, '0', saData.rootNodeIds.length);
          }
        });

        const dataFile = `data${dIdx}.xml`;
        const layoutFile = `layout${dIdx}.xml`;
        const quickStyleFile = `quickStyle${dIdx}.xml`;
        const colorsFile = `colors${dIdx}.xml`;

        contentTypeOverrides.push(
          `<Override PartName="/ppt/diagrams/${dataFile}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"/>`,
          `<Override PartName="/ppt/diagrams/${layoutFile}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml"/>`,
          `<Override PartName="/ppt/diagrams/${quickStyleFile}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"/>`,
          `<Override PartName="/ppt/diagrams/${colorsFile}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"/>`
        );

        files.push(
          {
            name: `ppt/diagrams/${dataFile}`,
            content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst>${ptItemsXml.join('')}</dgm:ptLst>
  <dgm:cxnLst>${cxnItemsXml.join('')}</dgm:cxnLst>
  <dgm:bg/>
  <dgm:whole/>
</dgm:dataModel>`,
          },
          {
            name: `ppt/diagrams/${layoutFile}`,
            content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="${escapeXml(layoutUrn)}">
  <dgm:title val="${escapeXml(el.title || '')}"/>
  <dgm:catLst><dgm:cat type="${escapeXml(category)}" pri="1000"/></dgm:catLst>
  <dgm:layoutNode name="diagram"/>
</dgm:layoutDef>`,
          },
          {
            name: `ppt/diagrams/${quickStyleFile}`,
            content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:styleDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" uniqueId="${escapeXml(saData.style?.quickStyleId || 'urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1')}">
  <dgm:title val=""/>
</dgm:styleDef>`,
          },
          {
            name: `ppt/diagrams/${colorsFile}`,
            content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:colorsDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" uniqueId="${escapeXml(saData.style?.colorStyleId || 'urn:microsoft.com/office/officeart/2005/8/colors/colorful1')}">
  <dgm:title val=""/>
</dgm:colorsDef>`,
          }
        );

        const dmRelId = `rIdDgmDm${dIdx}`;
        const loRelId = `rIdDgmLo${dIdx}`;
        const qsRelId = `rIdDgmQs${dIdx}`;
        const csRelId = `rIdDgmCs${dIdx}`;
        slideRels.push(
          {
            id: dmRelId,
            type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData',
            target: `../diagrams/${dataFile}`,
          },
          {
            id: loRelId,
            type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout',
            target: `../diagrams/${layoutFile}`,
          },
          {
            id: qsRelId,
            type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle',
            target: `../diagrams/${quickStyleFile}`,
          },
          {
            id: csRelId,
            type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors',
            target: `../diagrams/${colorsFile}`,
          }
        );

        return `<p:graphicFrame>
          <p:nvGraphicFramePr>
            ${buildCNvPrTag(spId, el, {
              kind: 'smartArt',
              id: el.id,
              title: el.title,
              accentColor: el.accentColor,
              direction: saData.direction,
            })}
            <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
            <p:nvPr/>
          </p:nvGraphicFramePr>
          <p:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></p:xfrm>
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
              <dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:dm="${dmRelId}" r:lo="${loRelId}" r:qs="${qsRelId}" r:cs="${csRelId}"/>
            </a:graphicData>
          </a:graphic>
        </p:graphicFrame>`;
      }

      if (
        el.type === 'codeBlock' ||
        el.type === 'sheetEmbed' ||
        el.type === 'video' ||
        el.type === 'audio'
      ) {
        let svgDataUri: string;
        if (el.type === 'video' || el.type === 'audio') {
          svgDataUri = renderSlideMediaToSvgDataUri(el, snapshot.theme);
        } else if (el.type === 'codeBlock') {
          const lines = el.code.split('\n').slice(0, 12);
          const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${el.width} ${el.height}" width="${el.width}" height="${el.height}"><rect width="${el.width}" height="${el.height}" rx="8" fill="#0f172a"/>${lines.map((l, idx) => `<text x="14" y="${28 + idx * 16}" font-family="monospace" font-size="11" fill="#e2e8f0">${escapeXml(l)}</text>`).join('')}</svg>`;
          svgDataUri = svgToDataUri(svg);
        } else if (el.type === 'sheetEmbed') {
          const fakeChart: ISlideChartElement = {
            id: el.id,
            type: 'chart',
            x: el.x,
            y: el.y,
            width: el.width,
            height: el.height,
            chartType: 'column',
            title: el.title,
            categories: el.headers.slice(1),
            series: el.rows.map((r) => ({
              name: String(r[0] ?? ''),
              values: r.slice(1).map((v) => Number(v) || 0),
            })),
          };
          svgDataUri = svgToDataUri(renderSlideChartToSvg(fakeChart, snapshot.theme));
        } else {
          svgDataUri = renderSlideMediaToSvgDataUri(el, snapshot.theme);
        }
        const rId = addMedia(svgDataUri);
        let nvPrXml = '<p:nvPr/>';
        if (el.type === 'video' || el.type === 'audio') {
          let mediaFileXml = '';
          if (el.src) {
            mediaCounter += 1;
            const mediaSrcRelId = `rIdMediaSrc${mediaCounter}`;
            slideRels.push({
              id: mediaSrcRelId,
              type: `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${el.type}`,
              target: el.src,
              targetMode: 'External',
            });
            mediaFileXml =
              el.type === 'audio'
                ? `<a:audioFile r:link="${mediaSrcRelId}"/>`
                : `<a:videoFile r:link="${mediaSrcRelId}"/>`;
          }

          const p14Parts: string[] = [];
          if (el.trimStartSec !== undefined || el.trimEndSec !== undefined) {
            const stMs = Math.max(0, Math.round((el.trimStartSec ?? 0) * 1000));
            const endAttr =
              el.trimEndSec !== undefined
                ? ` end="${Math.max(0, Math.round(el.trimEndSec * 1000))}"`
                : '';
            p14Parts.push(`<p14:trim st="${stMs}"${endAttr}/>`);
          }
          if (el.fadeInMs !== undefined || el.fadeOutMs !== undefined) {
            const inMs = Math.max(0, Math.round(el.fadeInMs ?? 0));
            const outMs = Math.max(0, Math.round(el.fadeOutMs ?? 0));
            p14Parts.push(`<p14:fade in="${inMs}" out="${outMs}"/>`);
          }
          if (el.bookmarks && el.bookmarks.length > 0) {
            const bmksXml = el.bookmarks
              .map(
                (bmk) =>
                  `<p14:bmk name="${escapeXml(bmk.label)}" time="${Math.max(0, Math.round(bmk.timeSec * 1000))}" id="${escapeXml(bmk.id)}"/>`
              )
              .join('');
            p14Parts.push(`<p14:bmkLst>${bmksXml}</p14:bmkLst>`);
          }
          if (el.volume !== undefined) {
            const volVal = Math.max(0, Math.min(100000, Math.round(el.volume * 100000)));
            p14Parts.push(`<p14:vol val="${volVal}"/>`);
          }

          const p14MediaExtXml =
            p14Parts.length > 0 || el.src
              ? `<p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:media>${p14Parts.join('')}</p14:media></p:ext></p:extLst>`
              : '';
          if (mediaFileXml || p14MediaExtXml) {
            nvPrXml = `<p:nvPr>${mediaFileXml}${p14MediaExtXml}</p:nvPr>`;
          }
        }
        return `<p:pic>
          <p:nvPicPr>
            ${buildCNvPrTag(spId, el, { kind: 'richElement', element: el })}
            <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
            ${nvPrXml}
          </p:nvPicPr>
          <p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
          <p:spPr>
            <a:xfrm${rotAttr}><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          </p:spPr>
        </p:pic>`;
      }

      return null;
    };

    const spTreeItems: string[] = [];
    for (const elId of slide.elementOrder) {
      const el = slide.elements[elId];
      if (!el || el.hidden) continue;
      const serialized = serializeElementNode(el, slide.elements);
      if (serialized) spTreeItems.push(serialized);
    }

    // Speaker notes (`ppt/notesSlides/notesSlideN.xml`)
    if (slide.speakerNotes !== undefined && slide.speakerNotes !== '') {
      contentTypeOverrides.push(
        `<Override PartName="/ppt/notesSlides/notesSlide${slideNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`
      );
      slideRels.push({
        id: 'rIdNotes1',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide',
        target: `../notesSlides/notesSlide${slideNum}.xml`,
      });
      const notesParas = slide.speakerNotes
        .split('\n')
        .map((ln) => `<a:p><a:r><a:rPr lang="zh-CN" sz="1200"/><a:t>${escapeXml(ln)}</a:t></a:r></a:p>`)
        .join('');
      files.push({
        name: `ppt/notesSlides/notesSlide${slideNum}.xml`,
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>${notesParas}</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`,
      });
      files.push({
        name: `ppt/notesSlides/_rels/notesSlide${slideNum}.xml.rels`,
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${slideNum}.xml"/>
</Relationships>`,
      });
    }

    const showAttr = slide.hidden ? ' show="0"' : '';
    const slideMetaAttr = escapeXml(
      encodeElementMetaDescr({
        slideId: slide.id,
        layoutId: slide.layoutId,
        showSlideNumber: slide.showSlideNumber,
        transition: slide.transition,
        animations: slide.animations,
        comments: slide.comments,
        readingOrder: slide.readingOrder,
      })
    );

    const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"${showAttr}>
  <p:cSld name="${escapeXml(slide.title)}">
    ${bgXml}
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name="" descr="${slideMetaAttr}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${spTreeItems.join('\n')}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
  ${buildTransitionXml(slide.transition)}
  ${buildTimingXml(slide.animations, elIdToSpId)}
</p:sld>`;

    files.push({ name: `ppt/slides/slide${slideNum}.xml`, content: slideXml });
    files.push({
      name: `ppt/slides/_rels/slide${slideNum}.xml.rels`,
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${slideRels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${escapeXml(r.target)}"${r.targetMode ? ` TargetMode="${r.targetMode}"` : ''}/>`).join('\n  ')}
</Relationships>`,
    });
  });

  // Root & package files
  const defaultExts: string[] = [
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`,
    `<Default Extension="xml" ContentType="application/xml"/>`,
  ];
  if (mediaExts.has('png')) defaultExts.push(`<Default Extension="png" ContentType="image/png"/>`);
  if (mediaExts.has('jpg')) defaultExts.push(`<Default Extension="jpg" ContentType="image/jpeg"/>`);
  if (mediaExts.has('gif')) defaultExts.push(`<Default Extension="gif" ContentType="image/gif"/>`);
  if (mediaExts.has('svg')) defaultExts.push(`<Default Extension="svg" ContentType="image/svg+xml"/>`);

  files.unshift({
    name: '[Content_Types].xml',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  ${defaultExts.join('\n  ')}
  ${contentTypeOverrides.join('\n  ')}
</Types>`,
  });

  files.push({
    name: '_rels/.rels',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`,
  });

  const sldIdEntries = Array.from({ length: slideCount }, (_, idx) => {
    return `<p:sldId id="${256 + idx}" r:id="rIdSlide${idx + 1}"/>`;
  }).join('');

  const sectionXml =
    snapshot.sections && snapshot.sections.length > 0
      ? `<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">${snapshot.sections
          .map((sec) => {
            const sIds = sec.slideIds
              .map((sid) => snapshot.slideOrder.indexOf(sid))
              .filter((i) => i >= 0)
              .map((i) => `<p14:sldId id="${256 + i}"/>`)
              .join('');
            return `<p14:section name="${escapeXml(sec.title)}"><p14:sldIdLst>${sIds}</p14:sldIdLst></p14:section>`;
          })
          .join('')}</p14:sectionLst></p:ext></p:extLst>`
      : '';

  files.push({
    name: 'ppt/presentation.xml',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdEntries}</p:sldIdLst>
  <p:sldSz cx="${cx}" cy="${cy}" type="${szType}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle><a:defPPr/></p:defaultTextStyle>
  ${sectionXml}
</p:presentation>`,
  });

  const presRels = [
    `<Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`,
    `<Relationship Id="rIdPresProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>`,
    `<Relationship Id="rIdViewProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>`,
    `<Relationship Id="rIdTheme1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`,
    `<Relationship Id="rIdTableStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>`,
    ...Array.from({ length: slideCount }, (_, idx) => {
      return `<Relationship Id="rIdSlide${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${idx + 1}.xml"/>`;
    }),
  ];

  files.push({
    name: 'ppt/_rels/presentation.xml.rels',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${presRels.join('\n  ')}
</Relationships>`,
  });

  const showPrXml = snapshot.slideshowSettings?.loopContinuously ? `<p:showPr loop="1"/>` : '';
  files.push({
    name: 'ppt/presProps.xml',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${showPrXml}</p:presentationPr>`,
  });
  files.push({
    name: 'ppt/viewProps.xml',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr></p:viewPr>`,
  });
  files.push({
    name: 'ppt/tableStyles.xml',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`,
  });
  files.push({
    name: 'ppt/theme/theme1.xml',
    content: buildThemeXml(snapshot.theme),
  });

  // Serialize Master global elements (`masterElements` & `footerText`) + deck master/layout/show metadata into `slideMaster1.xml`
  const primaryMaster = snapshot.masters[0];
  const masterSpItems: string[] = [];
  if (primaryMaster?.masterElements && primaryMaster.masterElements.length > 0) {
    primaryMaster.masterElements.forEach((mEl, mIdx) => {
      if (!mEl || mEl.hidden) return;
      const mSpId = 100 + mIdx;
      const mOffX = ptToEmu(mEl.x);
      const mOffY = ptToEmu(mEl.y);
      const mExtCx = Math.max(12700, ptToEmu(mEl.width));
      const mExtCy = Math.max(12700, ptToEmu(mEl.height));
      if (mEl.type === 'text') {
        masterSpItems.push(`<p:sp>
          <p:nvSpPr><p:cNvPr id="${mSpId}" name="${escapeXml(mEl.name || 'MasterText')}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="${mOffX}" y="${mOffY}"/><a:ext cx="${mExtCx}" cy="${mExtCy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
          ${buildTextBodyXml(mEl, snapshot.theme)}
        </p:sp>`);
      } else if (mEl.type === 'shape') {
        const prst = SHAPE_TO_OOXML_PRST[mEl.shapeType] ?? 'rect';
        masterSpItems.push(`<p:sp>
          <p:nvSpPr><p:cNvPr id="${mSpId}" name="${escapeXml(mEl.name || 'MasterShape')}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="${mOffX}" y="${mOffY}"/><a:ext cx="${mExtCx}" cy="${mExtCy}"/></a:xfrm>
            <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>
            <a:solidFill><a:srgbClr val="${normalizeHex6(mEl.fillColor, '2563EB')}"/></a:solidFill>
          </p:spPr>
          ${mEl.text ? `<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="${Math.round((mEl.fontSize ?? 14) * 100)}"/><a:t>${escapeXml(mEl.text)}</a:t></a:r></a:p></p:txBody>` : '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>'}
        </p:sp>`);
      }
    });
  }

  const masterMetaDescr = escapeXml(
    encodeElementMetaDescr({
      masters: snapshot.masters,
      layouts: snapshot.layouts,
      slideshowSettings: snapshot.slideshowSettings,
      permissions: snapshot.permissions,
    })
  );

  files.push({
    name: 'ppt/slideMasters/slideMaster1.xml',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name="" descr="${masterMetaDescr}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${masterSpItems.join('\n')}
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`,
  });

  files.push({
    name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`,
  });

  files.push({
    name: 'ppt/slideLayouts/slideLayout1.xml',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`,
  });

  files.push({
    name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`,
  });

  const nowIso = new Date().toISOString();
  files.push({
    name: 'docProps/core.xml',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${escapeXml(snapshot.name)}</dc:title>
  <dc:creator>${escapeXml(options?.author || 'Univer Slides')}</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>
</cp:coreProperties>`,
  });

  files.push({
    name: 'docProps/app.xml',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Univer Slides</Application>
  <Slides>${slideCount}</Slides>
</Properties>`,
  });

  const plainZip = packZipSync(files);
  if (options?.password !== undefined) {
    return encryptPptxBytes(plainZip, options.password, options.encryptionOptions);
  }
  return plainZip;
}

export async function exportPptxBytes(
  snapshot: ISlideUnitData,
  options?: IPptxExportOptions
): Promise<Uint8Array> {
  return exportPptxBytesSync(snapshot, options);
}

// ============================================================================
// Pure-TS OpenXML `.pptx` Reader (`importPptxBytes`)
// ============================================================================

function getAttr(tagOpen: string, attrName: string): string | undefined {
  const re = new RegExp(`(?:^|\\s)${attrName}="([^"]*)"`);
  const m = re.exec(tagOpen);
  return m ? unescapeXml(m[1]) : undefined;
}

function parseRelsXml(xml: string): Map<string, { target: string; type: string; targetMode?: string }> {
  const map = new Map<string, { target: string; type: string; targetMode?: string }>();
  const re = /<Relationship\b([^>]*)\/?>/g;
  for (const m of xml.matchAll(re)) {
    const attrs = m[1];
    const id = getAttr(attrs, 'Id');
    const target = getAttr(attrs, 'Target');
    const type = getAttr(attrs, 'Type') ?? '';
    const targetMode = getAttr(attrs, 'TargetMode');
    if (id && target) map.set(id, { target, type, ...(targetMode ? { targetMode } : {}) });
  }
  return map;
}

function resolveZipRelativePath(baseDir: string, relTarget: string): string {
  const cleanTarget = relTarget.replace(/^\/+/, '');
  if (relTarget.startsWith('/')) return cleanTarget;
  const parts = [...baseDir.split('/').filter(Boolean), ...cleanTarget.split('/').filter(Boolean)];
  const stack: string[] = [];
  for (const p of parts) {
    if (p === '.') continue;
    if (p === '..') stack.pop();
    else stack.push(p);
  }
  return stack.join('/');
}

function extractBalancedBlocks(xml: string, tagName: string): string[] {
  const results: string[] = [];
  const openToken = `<${tagName}`;
  const closeToken = `</${tagName}>`;
  let searchFrom = 0;

  while (searchFrom < xml.length) {
    const start = xml.indexOf(openToken, searchFrom);
    if (start < 0) break;
    const afterName = xml[start + openToken.length];
    if (afterName !== ' ' && afterName !== '>' && afterName !== '/' && afterName !== '\t' && afterName !== '\n' && afterName !== '\r') {
      searchFrom = start + openToken.length;
      continue;
    }

    const gt = xml.indexOf('>', start);
    if (gt < 0) break;
    if (xml[gt - 1] === '/') {
      results.push(xml.slice(start, gt + 1));
      searchFrom = gt + 1;
      continue;
    }

    let depth = 1;
    let cursor = gt + 1;
    while (depth > 0 && cursor < xml.length) {
      const nextOpen = xml.indexOf(openToken, cursor);
      const nextClose = xml.indexOf(closeToken, cursor);
      if (nextClose < 0) {
        cursor = xml.length;
        break;
      }
      if (
        nextOpen >= 0 &&
        nextOpen < nextClose &&
        /[\s>/]/.test(xml[nextOpen + openToken.length] ?? '')
      ) {
        const openEnd = xml.indexOf('>', nextOpen);
        if (openEnd > nextOpen && xml[openEnd - 1] !== '/') {
          depth += 1;
        }
        cursor = (openEnd > nextOpen ? openEnd : nextOpen + openToken.length) + 1;
      } else {
        depth -= 1;
        cursor = nextClose + closeToken.length;
      }
    }
    results.push(xml.slice(start, cursor));
    searchFrom = cursor;
  }

  return results;
}

function parseFirstSrgbHex(xmlFragment: string, schemeMap?: Record<string, string>): string | undefined {
  const srgb = /<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/.exec(xmlFragment);
  if (srgb) return `#${srgb[1].toLowerCase()}`;
  if (schemeMap) {
    const scheme = /<a:schemeClr\s+val="([^"]+)"/.exec(xmlFragment);
    if (scheme && schemeMap[scheme[1]]) return schemeMap[scheme[1]];
  }
  return undefined;
}

function parseThemeFromXml(xml: string): { theme: ISlideTheme; schemeMap: Record<string, string> } {
  const base = Tools.deepClone(SLIDE_THEME_PRESETS[0]);
  const themeTag = /<a:theme\b([^>]*)>/.exec(xml);
  if (themeTag) {
    const tName = getAttr(themeTag[1], 'name');
    if (tName) base.name = tName;
  }

  const readSlot = (slot: string, fallback: string): string => {
    const m = new RegExp(`<a:${slot}>([\\s\\S]*?)<\\/a:${slot}>`).exec(xml);
    if (!m) return fallback;
    const hex = parseFirstSrgbHex(m[1]);
    if (hex) return hex;
    const sys = /lastClr="([0-9A-Fa-f]{6})"/.exec(m[1]);
    return sys ? `#${sys[1].toLowerCase()}` : fallback;
  };

  base.colors.text = readSlot('dk1', base.colors.text);
  base.colors.background = readSlot('lt1', base.colors.background);
  base.colors.secondary = readSlot('dk2', base.colors.secondary);
  base.colors.primary = readSlot('lt2', base.colors.primary);
  base.colors.accent1 = readSlot('accent1', base.colors.accent1);
  base.colors.accent2 = readSlot('accent2', base.colors.accent2);
  base.colors.accent3 = readSlot('accent3', base.colors.accent3);
  base.colors.accent4 = readSlot('accent4', base.colors.accent4);
  base.colors.accent5 = readSlot('accent5', base.colors.accent5);
  base.colors.accent6 = readSlot('accent6', base.colors.accent6);

  const majorMatch = /<a:majorFont>[\s\S]*?<a:latin\s+typeface="([^"]+)"/.exec(xml);
  if (majorMatch?.[1]) base.majorFont = unescapeXml(majorMatch[1]);
  const minorMatch = /<a:minorFont>[\s\S]*?<a:latin\s+typeface="([^"]+)"/.exec(xml);
  if (minorMatch?.[1]) base.minorFont = unescapeXml(minorMatch[1]);

  const schemeMap: Record<string, string> = {
    dk1: base.colors.text,
    tx1: base.colors.text,
    lt1: base.colors.background,
    bg1: base.colors.background,
    dk2: base.colors.secondary,
    tx2: base.colors.secondary,
    lt2: base.colors.primary,
    bg2: base.colors.primary,
    accent1: base.colors.accent1,
    accent2: base.colors.accent2,
    accent3: base.colors.accent3,
    accent4: base.colors.accent4,
    accent5: base.colors.accent5,
    accent6: base.colors.accent6,
  };

  return { theme: base, schemeMap };
}

function parseXfrmBox(xml: string): {
  x: number;
  y: number;
  width: number;
  height: number;
  rotation: number;
  flipH: boolean;
  flipV: boolean;
} | null {
  const xfrmMatch = /<(?:a|p):xfrm\b([^>]*)>([\s\S]*?)<\/(?:a|p):xfrm>/.exec(xml);
  if (!xfrmMatch) return null;
  const attrs = xfrmMatch[1];
  const inner = xfrmMatch[2];
  const offMatch = /<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"/.exec(inner);
  const extMatch = /<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/.exec(inner);
  if (!offMatch || !extMatch) return null;
  const rotRaw = getAttr(attrs, 'rot');
  return {
    x: emuToPt(Number(offMatch[1])),
    y: emuToPt(Number(offMatch[2])),
    width: Math.max(1, emuToPt(Number(extMatch[1]))),
    height: Math.max(1, emuToPt(Number(extMatch[2]))),
    rotation: rotRaw ? Number((Number(rotRaw) / 60000).toFixed(1)) : 0,
    flipH: getAttr(attrs, 'flipH') === '1',
    flipV: getAttr(attrs, 'flipV') === '1',
  };
}

function parseParagraphsFromTxBody(
  txBodyXml: string,
  schemeMap: Record<string, string>
): {
  text: string;
  paragraphs: ISlideParagraph[];
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  italic?: boolean;
  underline?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  bullet?: boolean | 'disc' | 'number' | 'square';
  fontFamily?: string;
} {
  const pBlocks = extractBalancedBlocks(txBodyXml, 'a:p');
  const paragraphs: ISlideParagraph[] = [];
  let firstSize: number | undefined;
  let firstBold: boolean | undefined;
  let firstItalic: boolean | undefined;
  let firstUnderline: boolean | undefined;
  let firstColor: string | undefined;
  let firstAlign: 'left' | 'center' | 'right' | 'justify' | undefined;
  let firstBullet: boolean | 'disc' | 'number' | 'square' | undefined;
  let firstFont: string | undefined;

  for (const pXml of pBlocks) {
    const pPrMatch = /<a:pPr\b([^>]*)(?:\/>|>([\s\S]*?)<\/a:pPr>)/.exec(pXml);
    const algn = pPrMatch ? mapOoxmlToAlign(getAttr(pPrMatch[1], 'algn')) : undefined;
    const lvlStr = pPrMatch ? getAttr(pPrMatch[1], 'lvl') : undefined;
    const pPrInner = pPrMatch?.[2] ?? '';
    let bullet: boolean | 'disc' | 'number' | 'square' = false;
    if (/<a:buAutoNum\b/.test(pPrInner)) bullet = 'number';
    else if (/<a:buChar\b/.test(pPrInner)) {
      const ch = /char="([^"]*)"/.exec(pPrInner)?.[1];
      bullet = ch === '▪' ? 'square' : 'disc';
    }

    const rBlocks = extractBalancedBlocks(pXml, 'a:r');
    const runs = rBlocks.map((rXml) => {
      const rPrMatch = /<a:rPr\b([^>]*)(?:\/>|>([\s\S]*?)<\/a:rPr>)/.exec(rXml);
      const rAttrs = rPrMatch?.[1] ?? '';
      const rInner = rPrMatch?.[2] ?? '';
      const szStr = getAttr(rAttrs, 'sz');
      const fontSize = szStr ? Number((Number(szStr) / 100).toFixed(1)) : undefined;
      const bold = getAttr(rAttrs, 'b') === '1';
      const italic = getAttr(rAttrs, 'i') === '1';
      const uVal = getAttr(rAttrs, 'u');
      const underline = Boolean(uVal && uVal !== 'none');
      const color = parseFirstSrgbHex(rInner, schemeMap);
      const latinMatch = /<a:latin\s+typeface="([^"]+)"/.exec(rInner);
      const fontFamily = latinMatch?.[1] ? unescapeXml(latinMatch[1]) : undefined;
      const tMatches = Array.from(rXml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g));
      const text = tMatches.map((m) => unescapeXml(m[1])).join('');

      if (firstSize === undefined && fontSize) firstSize = fontSize;
      if (firstBold === undefined && bold) firstBold = true;
      if (firstItalic === undefined && italic) firstItalic = true;
      if (firstUnderline === undefined && underline) firstUnderline = true;
      if (firstColor === undefined && color) firstColor = color;
      if (firstFont === undefined && fontFamily) firstFont = fontFamily;

      return {
        text,
        ...(fontSize ? { fontSize } : {}),
        ...(bold ? { bold } : {}),
        ...(italic ? { italic } : {}),
        ...(underline ? { underline } : {}),
        ...(color ? { color } : {}),
        ...(fontFamily ? { fontFamily } : {}),
      };
    });

    if (runs.length === 0) {
      const fldText = Array.from(pXml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g))
        .map((m) => unescapeXml(m[1]))
        .join('');
      runs.push({ text: fldText });
    }

    if (firstAlign === undefined && algn) firstAlign = algn;
    if (firstBullet === undefined && bullet) firstBullet = bullet;

    paragraphs.push({
      runs,
      ...(algn ? { align: algn } : {}),
      ...(lvlStr ? { level: Number(lvlStr) } : {}),
      ...(bullet ? { bullet } : {}),
    });
  }

  const fullText = paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('\n');
  return {
    text: fullText,
    paragraphs,
    fontSize: firstSize,
    fontWeight: firstBold ? 'bold' : 'normal',
    italic: firstItalic,
    underline: firstUnderline,
    color: firstColor,
    align: firstAlign,
    bullet: firstBullet,
    fontFamily: firstFont,
  };
}

function parseChartXmlToElement(
  chartXml: string,
  baseBox: { id: string; name?: string; x: number; y: number; width: number; height: number },
  schemeMap: Record<string, string>,
  extraMeta?: Record<string, unknown> | null
): ISlideChartElement {
  const hasBar = /<c:barChart\b/.test(chartXml);
  const hasBar3d = /<c:bar3DChart\b/.test(chartXml);
  const hasLine = /<c:lineChart\b/.test(chartXml);
  let chartType: SlideChartType = 'column';
  if (extraMeta?.chartType && typeof extraMeta.chartType === 'string') {
    chartType = extraMeta.chartType as SlideChartType;
  } else if (hasBar && hasLine) {
    chartType = 'combo';
  } else if (hasBar3d) {
    chartType = /<c:barDir\s+val="bar"/.test(chartXml) ? 'bar3d' : 'column3d';
  } else if (hasBar) {
    const isHoriz = /<c:barDir\s+val="bar"/.test(chartXml);
    const isStacked = /<c:grouping\s+val="(?:stacked|percentStacked)"/.test(chartXml);
    chartType = isHoriz
      ? isStacked
        ? 'barStacked'
        : 'bar'
      : isStacked
        ? 'columnStacked'
        : 'column';
  } else if (hasLine) {
    chartType = 'line';
  } else if (/<c:pie3DChart\b/.test(chartXml)) {
    chartType = 'pie3d';
  } else if (/<c:pieChart\b/.test(chartXml)) {
    chartType = 'pie';
  } else if (/<c:doughnutChart\b/.test(chartXml)) {
    chartType = 'doughnut';
  } else if (/<c:areaChart\b/.test(chartXml)) {
    chartType = 'area';
  } else if (/<c:radarChart\b/.test(chartXml)) {
    chartType = 'radar';
  } else if (/<c:bubbleChart\b/.test(chartXml)) {
    chartType = 'bubble';
  } else if (/<c:scatterChart\b/.test(chartXml)) {
    chartType = 'scatter';
  }

  let title: string | undefined;
  const titleBlock = extractBalancedBlocks(chartXml, 'c:title')[0];
  if (titleBlock) {
    const texts = Array.from(titleBlock.matchAll(/<(?:a:t|c:v)>([\s\S]*?)<\/(?:a:t|c:v)>/g)).map((m) =>
      unescapeXml(m[1])
    );
    if (texts.length > 0) title = texts.join('');
  }

  const parseSerList = (scopeXml: string, forcedSeriesType?: 'column' | 'line'): { categories: string[]; series: ISlideChartSeries[] } => {
    const serBlocks = extractBalancedBlocks(scopeXml, 'c:ser');
    let categories: string[] = [];
    const parsedSeries: ISlideChartSeries[] = [];

    for (const serXml of serBlocks) {
      const txBlock = extractBalancedBlocks(serXml, 'c:tx')[0] ?? '';
      const nameMatch = /<c:v>([\s\S]*?)<\/c:v>/.exec(txBlock);
      const serName = nameMatch ? unescapeXml(nameMatch[1]) : `Series ${parsedSeries.length + 1}`;
      const spPrBlock = extractBalancedBlocks(serXml, 'c:spPr')[0] ?? '';
      const serColor = parseFirstSrgbHex(spPrBlock, schemeMap);

      const catBlock = extractBalancedBlocks(serXml, 'c:cat')[0] ?? extractBalancedBlocks(serXml, 'c:xVal')[0] ?? '';
      if (categories.length === 0 && catBlock) {
        const pts = Array.from(catBlock.matchAll(/<c:pt\s+idx="(\d+)"[^>]*>\s*<c:v>([\s\S]*?)<\/c:v>\s*<\/c:pt>/g));
        categories = pts.map((m) => unescapeXml(m[2]));
      }

      const valBlock = extractBalancedBlocks(serXml, 'c:val')[0] ?? extractBalancedBlocks(serXml, 'c:yVal')[0] ?? '';
      const valPts = Array.from(valBlock.matchAll(/<c:pt\s+idx="(\d+)"[^>]*>\s*<c:v>([\s\S]*?)<\/c:v>\s*<\/c:pt>/g));
      const values = valPts.map((m) => {
        const n = Number(m[2]);
        return Number.isFinite(n) ? n : 0;
      });

      parsedSeries.push({
        name: serName,
        values,
        ...(serColor ? { color: serColor } : {}),
        ...(forcedSeriesType ? { seriesType: forcedSeriesType } : {}),
      });
    }
    return { categories, series: parsedSeries };
  };

  let categories: string[] = [];
  let series: ISlideChartSeries[] = [];

  if (chartType === 'combo') {
    const barXml = extractBalancedBlocks(chartXml, 'c:barChart')[0] ?? '';
    const lineXml = extractBalancedBlocks(chartXml, 'c:lineChart')[0] ?? '';
    const barRes = parseSerList(barXml, 'column');
    const lineRes = parseSerList(lineXml, 'line');
    categories = barRes.categories.length > 0 ? barRes.categories : lineRes.categories;
    series = [...barRes.series, ...lineRes.series];
  } else {
    const res = parseSerList(chartXml);
    categories = res.categories;
    series = res.series;
  }

  return {
    id: (extraMeta?.id as string) || baseBox.id,
    type: 'chart',
    name: baseBox.name ?? '图表',
    x: baseBox.x,
    y: baseBox.y,
    width: baseBox.width,
    height: baseBox.height,
    chartType,
    ...(title ? { title } : {}),
    categories: categories.length > 0 ? categories : ['Q1', 'Q2', 'Q3', 'Q4'],
    series,
    showLegend: /<c:legend\b/.test(chartXml),
    showGrid: (extraMeta?.showGrid as boolean | undefined) ?? /<c:majorGridlines\b/.test(chartXml),
    showValues: (extraMeta?.showValues as boolean | undefined) ?? true,
    ...(extraMeta?.datasetCode ? { datasetCode: String(extraMeta.datasetCode) } : {}),
    ...(extraMeta?.categoryField ? { categoryField: String(extraMeta.categoryField) } : {}),
    ...(Array.isArray(extraMeta?.valueFields)
      ? { valueFields: extraMeta.valueFields as ISlideChartElement['valueFields'] }
      : {}),
  };
}

function parseTransitionFromSlideXml(slideXml: string): ISlideTransition | undefined {
  const trBlock = extractBalancedBlocks(slideXml, 'p:transition')[0];
  if (!trBlock) return undefined;
  const openMatch = /^<p:transition\b([^>]*)>/.exec(trBlock);
  const attrs = openMatch?.[1] ?? '';
  const spd = getAttr(attrs, 'spd');
  const advTm = getAttr(attrs, 'advTm');
  const durationMs = spd === 'fast' ? 280 : spd === 'slow' ? 900 : 500;

  let type: SlideTransitionType = 'fade';
  let direction: SlideDirection | undefined;
  const parseDir = (d?: string): SlideDirection | undefined =>
    d === 'r' ? 'right' : d === 'u' ? 'up' : d === 'd' ? 'down' : d === 'l' ? 'left' : undefined;

  if (/<p159:morph\b/.test(trBlock) || /<p:morph\b/.test(trBlock)) {
    type = 'morph';
  } else if (/<p:push\b/.test(trBlock)) {
    type = 'push';
    direction = parseDir(/<p:push\b[^>]*dir="([^"]+)"/.exec(trBlock)?.[1]);
  } else if (/<p:wipe\b/.test(trBlock)) {
    type = 'wipe';
    direction = parseDir(/<p:wipe\b[^>]*dir="([^"]+)"/.exec(trBlock)?.[1]);
  } else if (/<p:split\b/.test(trBlock)) {
    type = 'split';
  } else if (/<p:zoom\b/.test(trBlock)) {
    type = 'zoom';
  }

  return {
    type,
    ...(direction ? { direction } : {}),
    durationMs,
    ...(advTm ? { advanceAfterMs: Number(advTm) } : {}),
  };
}

const VALID_ANIMATION_EFFECTS = new Set<SlideAnimationEffect>([
  'appear',
  'fadeIn',
  'flyIn',
  'zoomIn',
  'wipe',
  'pulse',
  'fadeOut',
  'motionLine',
  'motionArc',
  'motionLoop',
  'motionCustom',
]);

function parseTimingAnimationsFromSlideXml(
  slideXml: string,
  spIdToElId: Map<number, string>
): ISlideAnimation[] {
  const timingBlock = extractBalancedBlocks(slideXml, 'p:timing')[0];
  if (!timingBlock) return [];
  const animations: ISlideAnimation[] = [];

  const seqBlocks = extractBalancedBlocks(timingBlock, 'p:seq');
  const scopes: Array<{ xml: string; seqTriggerElId?: string }> = [];

  if (seqBlocks.length > 0) {
    for (const seqXml of seqBlocks) {
      const seqHeader = seqXml.split('<p:childTnLst>')[0] ?? '';
      const seqTrigMatch = /<p:cond\b[^>]*evt="onClick"[^>]*>[\s\S]*?<p:spTgt\s+spid="(\d+)"/.exec(
        seqHeader
      );
      const seqTriggerElId = seqTrigMatch ? spIdToElId.get(Number(seqTrigMatch[1])) : undefined;
      const childLst = extractBalancedBlocks(seqXml, 'p:childTnLst')[0] ?? seqXml;
      scopes.push({ xml: childLst, seqTriggerElId });
    }
  } else {
    scopes.push({ xml: timingBlock });
  }

  for (const scope of scopes) {
    const cTnBlocks = extractBalancedBlocks(scope.xml, 'p:cTn');
    for (const cTnXml of cTnBlocks) {
      const openAttrs = /^<p:cTn\b([^>]*?)(?:\/>|>)/.exec(cTnXml)?.[1] ?? '';
      const presetClass = getAttr(openAttrs, 'presetClass');
      const animMotionTag = /<p:animMotion\b([^>]*?)(?:\/>|>)/.exec(cTnXml);
      if (
        presetClass !== 'entr' &&
        presetClass !== 'emph' &&
        presetClass !== 'exit' &&
        presetClass !== 'path' &&
        !animMotionTag
      ) {
        continue;
      }

      const presetId = Number(getAttr(openAttrs, 'presetID') ?? 1);
      const nodeType = getAttr(openAttrs, 'nodeType') ?? 'clickEffect';
      const durAttr = getAttr(openAttrs, 'dur');

      const headerPart = cTnXml.split('<p:childTnLst>')[0] ?? cTnXml;
      const delayMatch = /<p:cond\b[^>]*delay="(\d+)"/.exec(headerPart);
      const delay = delayMatch ? Number(delayMatch[1]) : 0;
      const inlineTrigMatch =
        /<p:cond\b[^>]*evt="onClick"[^>]*>[\s\S]*?<p:spTgt\s+spid="(\d+)"/.exec(headerPart);
      const triggerElementId =
        (inlineTrigMatch ? spIdToElId.get(Number(inlineTrigMatch[1])) : undefined) ??
        scope.seqTriggerElId;

      const bhvrBlock = extractBalancedBlocks(cTnXml, 'p:cBhvr')[0] ?? cTnXml;
      const spTgtMatch = /<p:spTgt\s+spid="(\d+)"/.exec(bhvrBlock);
      if (!spTgtMatch) continue;
      const elId = spIdToElId.get(Number(spTgtMatch[1]));
      if (!elId) continue;

      const bhvrCTnOpen = /<p:cTn\b([^>]*?)(?:\/>|>)/.exec(bhvrBlock)?.[1] ?? '';
      const customEffectRaw = getAttr(bhvrCTnOpen, 'customEffect') as
        | SlideAnimationEffect
        | undefined;
      const bhvrDur = getAttr(bhvrCTnOpen, 'dur');
      const dur =
        durAttr && durAttr !== 'indefinite'
          ? Number(durAttr)
          : bhvrDur && bhvrDur !== 'indefinite'
            ? Number(bhvrDur)
            : 500;

      const isMotion = presetClass === 'path' || Boolean(animMotionTag);
      const motionPathSvg = animMotionTag ? getAttr(animMotionTag[1], 'path') : undefined;

      const category: SlideAnimationCategory = isMotion
        ? 'motionPath'
        : presetClass === 'emph'
          ? 'emphasis'
          : presetClass === 'exit'
            ? 'exit'
            : 'entrance';

      const trigger: SlideAnimationTrigger =
        nodeType === 'withEffect'
          ? 'withPrevious'
          : nodeType === 'afterEffect'
            ? 'afterPrevious'
            : 'onClick';

      let effect: SlideAnimationEffect;
      if (customEffectRaw && VALID_ANIMATION_EFFECTS.has(customEffectRaw)) {
        effect = customEffectRaw;
      } else if (isMotion) {
        if (presetId === 12) effect = 'motionArc';
        else if (presetId === 25) effect = 'motionLoop';
        else if (presetId === 0) effect = 'motionCustom';
        else if (motionPathSvg && /[Zz]/.test(motionPathSvg)) effect = 'motionLoop';
        else if (motionPathSvg && /[CcQqAa]/.test(motionPathSvg)) effect = 'motionArc';
        else effect = 'motionLine';
      } else {
        effect =
          category === 'exit'
            ? 'fadeOut'
            : presetId === 2
              ? 'flyIn'
              : presetId === 23
                ? 'zoomIn'
                : presetId === 22
                  ? 'wipe'
                  : presetId === 26
                    ? 'pulse'
                    : presetId === 10
                      ? 'fadeIn'
                      : 'appear';
      }

      animations.push({
        id: `anim-${generateRandomId(6)}`,
        elementId: elId,
        category,
        effect,
        trigger,
        durationMs: Number.isFinite(dur) ? dur : 500,
        delayMs: Number.isFinite(delay) ? delay : 0,
        ...(motionPathSvg ? { motionPathSvg } : {}),
        ...(triggerElementId ? { triggerElementId } : {}),
      });
    }
  }

  return animations;
}

function parseP14MediaFromPicXml(
  picXml: string,
  slideDir: string,
  slideRels: Map<string, { target: string; type: string; targetMode?: string }>
): {
  mediaType: 'video' | 'audio';
  src?: string;
  trimStartSec?: number;
  trimEndSec?: number;
  fadeInMs?: number;
  fadeOutMs?: number;
  volume?: number;
  bookmarks?: ISlideMediaBookmark[];
} | null {
  const audioMatch = /<a:audioFile\b([^>]*)\/?>/.exec(picXml);
  const videoMatch = /<a:videoFile\b([^>]*)\/?>/.exec(picXml);
  const mediaBlock = extractBalancedBlocks(picXml, 'p14:media')[0];
  if (!audioMatch && !videoMatch && !mediaBlock) return null;

  const mediaType: 'video' | 'audio' = audioMatch ? 'audio' : 'video';
  let src: string | undefined;
  const fileAttrs = (audioMatch ?? videoMatch)?.[1];
  if (fileAttrs) {
    const linkId = getAttr(fileAttrs, 'r:link') ?? getAttr(fileAttrs, 'r:embed');
    const rel = linkId ? slideRels.get(linkId) : undefined;
    if (rel) {
      src =
        rel.targetMode === 'External'
          ? rel.target
          : resolveZipRelativePath(slideDir, rel.target);
    }
  }

  let trimStartSec: number | undefined;
  let trimEndSec: number | undefined;
  let fadeInMs: number | undefined;
  let fadeOutMs: number | undefined;
  let volume: number | undefined;
  let bookmarks: ISlideMediaBookmark[] | undefined;

  if (mediaBlock) {
    const trimMatch = /<p14:trim\b([^>]*)\/?>/.exec(mediaBlock);
    if (trimMatch) {
      const stStr = getAttr(trimMatch[1], 'st');
      const endStr = getAttr(trimMatch[1], 'end');
      if (stStr !== undefined && stStr !== '') {
        trimStartSec = Number((Number(stStr) / 1000).toFixed(3));
      }
      if (endStr !== undefined && endStr !== '') {
        trimEndSec = Number((Number(endStr) / 1000).toFixed(3));
      }
    }

    const fadeMatch = /<p14:fade\b([^>]*)\/?>/.exec(mediaBlock);
    if (fadeMatch) {
      const inStr = getAttr(fadeMatch[1], 'in');
      const outStr = getAttr(fadeMatch[1], 'out');
      if (inStr !== undefined && inStr !== '') fadeInMs = Number(inStr);
      if (outStr !== undefined && outStr !== '') fadeOutMs = Number(outStr);
    }

    const volMatch = /<p14:vol\b([^>]*)\/?>/.exec(mediaBlock);
    if (volMatch) {
      const valStr = getAttr(volMatch[1], 'val');
      if (valStr !== undefined && valStr !== '') {
        volume = Number((Number(valStr) / 100000).toFixed(4));
      }
    }

    const bmkLstBlock = extractBalancedBlocks(mediaBlock, 'p14:bmkLst')[0];
    if (bmkLstBlock) {
      const parsedBmks: ISlideMediaBookmark[] = [];
      for (const bm of bmkLstBlock.matchAll(/<p14:bmk\b([^>]*)\/?>/g)) {
        const bAttrs = bm[1];
        const label = getAttr(bAttrs, 'name') ?? '';
        const timeStr = getAttr(bAttrs, 'time') ?? '0';
        const id = getAttr(bAttrs, 'id') || `bmk-${generateRandomId(6)}`;
        parsedBmks.push({
          id,
          timeSec: Number((Number(timeStr) / 1000).toFixed(3)),
          label,
        });
      }
      if (parsedBmks.length > 0) bookmarks = parsedBmks;
    }
  }

  return {
    mediaType,
    ...(src !== undefined ? { src } : {}),
    ...(trimStartSec !== undefined ? { trimStartSec } : {}),
    ...(trimEndSec !== undefined ? { trimEndSec } : {}),
    ...(fadeInMs !== undefined ? { fadeInMs } : {}),
    ...(fadeOutMs !== undefined ? { fadeOutMs } : {}),
    ...(volume !== undefined ? { volume } : {}),
    ...(bookmarks ? { bookmarks } : {}),
  };
}

function parseActionFromCNvPrBlock(
  cNvPrBlock: string,
  slideDir: string,
  slideRels: Map<string, { target: string; type: string; targetMode?: string }>,
  slideZipPathToSlideId: Map<string, string>
): ISlideElementAction | undefined {
  const hoverMatch = /<a:hlinkHover\b([^>]*)\/?>/.exec(cNvPrBlock);
  const clickMatch = /<a:hlinkClick\b([^>]*)\/?>/.exec(cNvPrBlock);
  const chosen = hoverMatch ?? clickMatch;
  if (!chosen) return undefined;

  const trigger: 'click' | 'hover' = hoverMatch ? 'hover' : 'click';
  const attrs = chosen[1];
  const rId = getAttr(attrs, 'r:id');
  const actionUri = (getAttr(attrs, 'action') ?? '').trim();
  const lowerUri = actionUri.toLowerCase();
  const tooltip = getAttr(attrs, 'tooltip');
  const rel = rId ? slideRels.get(rId) : undefined;

  let type: ISlideElementAction['type'] = 'none';
  let targetSlideId: string | undefined;
  let url: string | undefined;

  if (lowerUri.includes('jump=nextslide')) {
    type = 'nextSlide';
  } else if (lowerUri.includes('jump=previousslide')) {
    type = 'prevSlide';
  } else if (lowerUri.includes('jump=firstslide')) {
    type = 'firstSlide';
  } else if (lowerUri.includes('jump=lastslide')) {
    type = 'lastSlide';
  } else if (lowerUri.includes('jump=endshow')) {
    type = 'endShow';
  } else if (
    lowerUri.includes('hlinksldjump') ||
    (rel && rel.targetMode !== 'External' && /slide\d+\.xml$/i.test(rel.target))
  ) {
    type = 'slide';
    if (rel) {
      const targetZipPath = resolveZipRelativePath(slideDir, rel.target);
      targetSlideId = slideZipPathToSlideId.get(targetZipPath);
    }
  } else if (rel?.target) {
    type = 'url';
    url = rel.target;
  }

  if (type === 'none') return undefined;
  return {
    trigger,
    type,
    ...(targetSlideId ? { targetSlideId } : {}),
    ...(url ? { url } : {}),
    ...(tooltip ? { tooltip } : {}),
  };
}
type ShapeTreeTag = 'p:sp' | 'p:cxnSp' | 'p:pic' | 'p:graphicFrame' | 'p:grpSp';

function extractDirectShapeTreeItems(
  containerBlockXml: string
): Array<{ tag: ShapeTreeTag; xml: string }> {
  const firstGt = containerBlockXml.indexOf('>');
  const lastLt = containerBlockXml.lastIndexOf('</');
  const innerXml =
    firstGt >= 0 && lastLt > firstGt
      ? containerBlockXml.slice(firstGt + 1, lastLt)
      : containerBlockXml;

  const tags: ShapeTreeTag[] = ['p:sp', 'p:cxnSp', 'p:pic', 'p:graphicFrame', 'p:grpSp'];
  const items: Array<{ tag: ShapeTreeTag; xml: string }> = [];
  let cursor = 0;

  while (cursor < innerXml.length) {
    let bestPos = -1;
    let bestTag: ShapeTreeTag | null = null;

    for (const tag of tags) {
      let searchAt = cursor;
      while (searchAt < innerXml.length) {
        const idx = innerXml.indexOf(`<${tag}`, searchAt);
        if (idx < 0) break;
        const chAfter = innerXml[idx + 1 + tag.length];
        if (
          chAfter === '>' ||
          chAfter === '/' ||
          chAfter === ' ' ||
          chAfter === '\t' ||
          chAfter === '\n' ||
          chAfter === '\r'
        ) {
          if (bestPos < 0 || idx < bestPos) {
            bestPos = idx;
            bestTag = tag;
          }
          break;
        }
        searchAt = idx + 1 + tag.length;
      }
    }

    if (bestPos < 0 || !bestTag) break;
    const block = extractBalancedBlocks(innerXml.slice(bestPos), bestTag)[0];
    if (!block) {
      cursor = bestPos + bestTag.length + 2;
      continue;
    }
    items.push({ tag: bestTag, xml: block });
    cursor = bestPos + block.length;
  }

  return items;
}

function parseTextWarpFromTxBody(txBodyXml: string): SlideTextWarpPreset | undefined {
  const m = /<a:prstTxWarp\b[^>]*prst="([^"]+)"/.exec(txBodyXml);
  if (!m?.[1]) return undefined;
  return OOXML_TO_TEXT_WARP[m[1]];
}

function parseCustGeomFromSpPr(
  spPrBlock: string
): Array<Array<{ x: number; y: number }>> | undefined {
  const custBlock = extractBalancedBlocks(spPrBlock, 'a:custGeom')[0];
  if (!custBlock) return undefined;
  const pathBlocks = extractBalancedBlocks(custBlock, 'a:path');
  const rings: Array<Array<{ x: number; y: number }>> = [];

  for (const pathXml of pathBlocks) {
    const open = /^<a:path\b([^>]*)>/.exec(pathXml)?.[1] ?? '';
    const pw = Math.max(1, Number(getAttr(open, 'w') ?? 1));
    const ph = Math.max(1, Number(getAttr(open, 'h') ?? 1));
    let curRing: Array<{ x: number; y: number }> = [];

    const cmdRe = /<(a:moveTo|a:lnTo|a:close)\b[^>]*>([\s\S]*?)<\/\1>|<a:close\s*\/>/g;
    for (const m of pathXml.matchAll(cmdRe)) {
      const cmd = m[1] ?? 'a:close';
      if (cmd === 'a:moveTo') {
        if (curRing.length >= 3) rings.push(curRing);
        curRing = [];
        const pt = /<a:pt\s+x="(-?\d+)"\s+y="(-?\d+)"/.exec(m[2] ?? '');
        if (pt) {
          curRing.push({
            x: Number((Number(pt[1]) / pw).toFixed(5)),
            y: Number((Number(pt[2]) / ph).toFixed(5)),
          });
        }
      } else if (cmd === 'a:lnTo') {
        const pt = /<a:pt\s+x="(-?\d+)"\s+y="(-?\d+)"/.exec(m[2] ?? '');
        if (pt) {
          curRing.push({
            x: Number((Number(pt[1]) / pw).toFixed(5)),
            y: Number((Number(pt[2]) / ph).toFixed(5)),
          });
        }
      } else if (cmd === 'a:close') {
        if (curRing.length >= 3) rings.push(curRing);
        curRing = [];
      }
    }
    if (curRing.length >= 3) rings.push(curRing);
  }

  return rings.length > 0 ? rings : undefined;
}

/**
 * Synchronous Pure-TS OpenXML `.pptx` reader returning a rich editable `ISlideUnitData` snapshot.
 */
export function importPptxBytesSync(
  pptxBytes: Uint8Array,
  options?: IPptxImportOptions
): ISlideUnitData {
  const effectiveZipBytes = isEncryptedPptxBytes(pptxBytes)
    ? decryptPptxBytes(pptxBytes, options?.password)
    : pptxBytes;
  const zipMap = unpackZipSync(effectiveZipBytes);
  const decoder = new TextDecoder('utf-8');
  const readText = (path: string): string | undefined => {
    const bytes = zipMap.get(path);
    return bytes ? decoder.decode(bytes) : undefined;
  };

  const presXml = readText('ppt/presentation.xml');
  if (!presXml) {
    throw new Error('[UniverSlides] Invalid PPTX file: missing ppt/presentation.xml.');
  }

  // Parse core title
  let deckName = options?.name ?? '导入演示文稿';
  const coreXml = readText('docProps/core.xml');
  if (!options?.name && coreXml) {
    const titleMatch = /<dc:title>([\s\S]*?)<\/dc:title>/.exec(coreXml);
    if (titleMatch?.[1]?.trim()) {
      deckName = unescapeXml(titleMatch[1].trim());
    }
  }

  // Parse slideSize (`<p:sldSz cx="..." cy="..."/>`)
  let slideSize: ISlideSize = { ...SLIDE_SIZE_PRESETS['16:9'] };
  const sldSzMatch = /<p:sldSz\b([^>]*)\/?>/.exec(presXml);
  if (sldSzMatch) {
    const cxStr = getAttr(sldSzMatch[1], 'cx');
    const cyStr = getAttr(sldSzMatch[1], 'cy');
    if (cxStr && cyStr) {
      const widthPt = emuToPt(Number(cxStr));
      const heightPt = emuToPt(Number(cyStr));
      const ratio = widthPt / Math.max(1, heightPt);
      const preset =
        Math.abs(widthPt - 960) <= 4 && Math.abs(heightPt - 540) <= 4
          ? '16:9'
          : Math.abs(ratio - 16 / 9) < 0.03
            ? '16:9'
            : Math.abs(ratio - 4 / 3) < 0.03
              ? '4:3'
              : Math.abs(widthPt - 841.89) < 6 && Math.abs(heightPt - 595.28) < 6
                ? 'A4'
                : 'custom';
      slideSize = { preset, widthPt, heightPt };
    }
  }

  // Parse theme (`ppt/theme/theme1.xml`)
  const themeXml = readText('ppt/theme/theme1.xml');
  const { theme, schemeMap } = themeXml
    ? parseThemeFromXml(themeXml)
    : { theme: Tools.deepClone(SLIDE_THEME_PRESETS[0]), schemeMap: {} as Record<string, string> };

  const presRelsXml = readText('ppt/_rels/presentation.xml.rels') ?? '';
  const presRels = parseRelsXml(presRelsXml);

  // Ordered slides from `<p:sldIdLst>`
  const sldIdList: Array<{ numId: string; rId: string }> = [];
  const sldIdLstBlock = extractBalancedBlocks(presXml, 'p:sldIdLst')[0] ?? '';
  for (const m of sldIdLstBlock.matchAll(/<p:sldId\b([^>]*)\/?>/g)) {
    const numId = getAttr(m[1], 'id') ?? '';
    const rId = getAttr(m[1], 'r:id') ?? '';
    if (rId) sldIdList.push({ numId, rId });
  }

  const slideOrder: string[] = [];
  const slides: Record<string, ISlidePage> = {};
  const ooxmlSldNumIdToSlideId = new Map<string, string>();
  const slideZipPathToSlideId = new Map<string, string>();

  // Pre-resolve every slide ZIP path -> slideId so internal `<a:hlinkClick>` slide jumps resolve on first pass
  sldIdList.forEach(({ rId }, sIdx) => {
    const rel = presRels.get(rId);
    const slidePath = rel ? resolveZipRelativePath('ppt', rel.target) : `ppt/slides/slide${sIdx + 1}.xml`;
    const slideXml = readText(slidePath);
    if (!slideXml) return;
    const nvGrpMatch = /<p:nvGrpSpPr>[\s\S]*?<p:cNvPr\b([^>]*)\/?>/.exec(slideXml);
    const slideMeta = decodeElementMetaDescr(nvGrpMatch ? getAttr(nvGrpMatch[1], 'descr') : undefined);
    const slideId = (slideMeta?.slideId as string) || `slide-${sIdx + 1}`;
    slideZipPathToSlideId.set(slidePath, slideId);
  });

  sldIdList.forEach(({ numId, rId }, sIdx) => {
    const rel = presRels.get(rId);
    const slidePath = rel ? resolveZipRelativePath('ppt', rel.target) : `ppt/slides/slide${sIdx + 1}.xml`;
    const slideXml = readText(slidePath);
    if (!slideXml) return;

    const slideDir = slidePath.slice(0, slidePath.lastIndexOf('/'));
    const slideFile = slidePath.slice(slidePath.lastIndexOf('/') + 1);
    const slideRelsXml = readText(`${slideDir}/_rels/${slideFile}.rels`) ?? '';
    const slideRels = parseRelsXml(slideRelsXml);

    const sldOpen = /<p:sld\b([^>]*)>/.exec(slideXml);
    const hidden = sldOpen ? getAttr(sldOpen[1], 'show') === '0' : false;
    const cSldOpen = /<p:cSld\b([^>]*)>/.exec(slideXml);
    const slideTitle = (cSldOpen && getAttr(cSldOpen[1], 'name')) || `幻灯片 ${sIdx + 1}`;

    const nvGrpMatch = /<p:nvGrpSpPr>[\s\S]*?<p:cNvPr\b([^>]*)\/?>/.exec(slideXml);
    const slideMeta = decodeElementMetaDescr(nvGrpMatch ? getAttr(nvGrpMatch[1], 'descr') : undefined);
    const slideId = (slideMeta?.slideId as string) || `slide-${sIdx + 1}`;
    ooxmlSldNumIdToSlideId.set(numId, slideId);

    // Media loader helper
    const readMediaAsDataUrl = (embedId?: string): { dataUrl: string; isSvg: boolean } | null => {
      if (!embedId) return null;
      const mRel = slideRels.get(embedId);
      if (!mRel) return null;
      const mediaPath = resolveZipRelativePath(slideDir, mRel.target);
      const bytes = zipMap.get(mediaPath);
      if (!bytes) return null;
      const lower = mediaPath.toLowerCase();
      const isSvg = lower.endsWith('.svg');
      const mime = isSvg
        ? 'image/svg+xml'
        : lower.endsWith('.jpg') || lower.endsWith('.jpeg')
          ? 'image/jpeg'
          : lower.endsWith('.gif')
            ? 'image/gif'
            : 'image/png';
      return { dataUrl: `data:${mime};base64,${uint8ArrayToBase64(bytes)}`, isSvg };
    };

    // Parse background
    let background: ISlideBackground | undefined;
    const bgBlock = extractBalancedBlocks(slideXml, 'p:bg')[0];
    if (bgBlock) {
      if (/<a:gradFill\b/.test(bgBlock)) {
        const gsColors = Array.from(bgBlock.matchAll(/<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/g)).map(
          (m) => `#${m[1].toLowerCase()}`
        );
        background = {
          type: 'gradient',
          gradientFrom: gsColors[0] ?? '#0f172a',
          gradientTo: gsColors[1] ?? gsColors[0] ?? '#1e3a8a',
        };
      } else if (/<a:blipFill\b/.test(bgBlock)) {
        const rEmbed = /r:embed="([^"]+)"/.exec(bgBlock)?.[1];
        const media = readMediaAsDataUrl(rEmbed);
        if (media) background = { type: 'image', imageSrc: media.dataUrl };
      } else {
        const solidHex = parseFirstSrgbHex(bgBlock, schemeMap);
        if (solidHex) background = { type: 'solid', color: solidHex };
      }
    }

    // Extract top-level elements in `<p:spTree>` (including recursive `<p:grpSp>`) in exact document order
    const spTreeBlock = extractBalancedBlocks(slideXml, 'p:spTree')[0] ?? '';
    const spIdToElId = new Map<number, string>();
    const pendingConnectorRefs: Array<{
      conn: ISlideConnectorElement;
      stSpId?: number;
      endSpId?: number;
    }> = [];

    const parseShapeTreeBlockList = (
      containerXml: string
    ): { ordered: ISlideElement[] } => {
      const directItems = extractDirectShapeTreeItems(containerXml);
      const ordered: ISlideElement[] = [];

      for (const item of directItems) {
        const headerBlock =
          item.tag === 'p:grpSp'
            ? extractBalancedBlocks(item.xml, 'p:nvGrpSpPr')[0] ?? item.xml
            : item.xml;
        const cNvPrBlock = extractBalancedBlocks(headerBlock, 'p:cNvPr')[0] ?? '';
        const cNvAttrs = /^<p:cNvPr\b([^>]*?)(?:\/>|>)/.exec(cNvPrBlock)?.[1] ?? '';
        const spIdNum = Number(getAttr(cNvAttrs, 'id') ?? 0);
        const rawName = getAttr(cNvAttrs, 'name');
        const rawDescr = getAttr(cNvAttrs, 'descr');
        const rawTitle = getAttr(cNvAttrs, 'title');
        const meta = decodeElementMetaDescr(rawTitle) ?? decodeElementMetaDescr(rawDescr);

        const parsedAltText =
          rawDescr && !rawDescr.startsWith('univer-slide-meta:')
            ? rawDescr
            : typeof meta?.altText === 'string' && meta.altText
              ? meta.altText
              : undefined;
        const parsedDecorative =
          /<adec:decorative\b[^>]*val="1"/.test(cNvPrBlock) || meta?.isDecorative === true;
        const parsedLocked = meta?.locked === true;

        const boxSourceXml =
          item.tag === 'p:grpSp'
            ? extractBalancedBlocks(item.xml, 'p:grpSpPr')[0] ?? item.xml
            : item.xml;
        const box = parseXfrmBox(boxSourceXml);
        if (!box) continue;

        const parsedMorphName =
          rawName && rawName.startsWith('!!') && rawName.length > 2
            ? rawName.slice(2).trim()
            : undefined;
        const parsedAction = parseActionFromCNvPrBlock(
          cNvPrBlock,
          slideDir,
          slideRels,
          slideZipPathToSlideId
        );
        const resolvedDisplayName =
          typeof meta?.displayName === 'string' && meta.displayName
            ? meta.displayName
            : rawName;
        const baseActionAndMorph = {
          ...(parsedMorphName ? { morphName: parsedMorphName } : {}),
          ...(parsedAction ? { action: parsedAction } : {}),
          ...(parsedAltText ? { altText: parsedAltText } : {}),
          ...(parsedDecorative ? { isDecorative: true } : {}),
          ...(parsedLocked ? { locked: true } : {}),
        };

        if (item.tag === 'p:grpSp') {
          const elId = (meta?.id as string) || `grp-${generateRandomId(6)}`;
          const grpSpPrBlock = extractBalancedBlocks(item.xml, 'p:grpSpPr')[0] ?? '';
          const chOffMatch = /<a:chOff\s+x="(-?\d+)"\s+y="(-?\d+)"/.exec(grpSpPrBlock);
          const chExtMatch = /<a:chExt\s+cx="(\d+)"\s+cy="(\d+)"/.exec(grpSpPrBlock);
          const chOffX = chOffMatch ? emuToPt(Number(chOffMatch[1])) : 0;
          const chOffY = chOffMatch ? emuToPt(Number(chOffMatch[2])) : 0;
          const rawChExtW = chExtMatch ? emuToPt(Number(chExtMatch[1])) : box.width;
          const rawChExtH = chExtMatch ? emuToPt(Number(chExtMatch[2])) : box.height;
          const chExtW = rawChExtW > 0 ? rawChExtW : box.width;
          const chExtH = rawChExtH > 0 ? rawChExtH : box.height;
          const sx = box.width / Math.max(1, chExtW);
          const sy = box.height / Math.max(1, chExtH);

          const parsedChildRes = parseShapeTreeBlockList(item.xml);
          const localChildren = parsedChildRes.ordered.map((ch) => {
            const c = Tools.deepClone(ch);
            c.x = Number(((c.x - chOffX) * sx).toFixed(2));
            c.y = Number(((c.y - chOffY) * sy).toFixed(2));
            c.width = Math.max(1, Number((c.width * sx).toFixed(2)));
            c.height = Math.max(1, Number((c.height * sy).toFixed(2)));
            if (c.type === 'connector') {
              if (c.startX !== undefined) c.startX = Number(((c.startX - chOffX) * sx).toFixed(2));
              if (c.startY !== undefined) c.startY = Number(((c.startY - chOffY) * sy).toFixed(2));
              if (c.endX !== undefined) c.endX = Number(((c.endX - chOffX) * sx).toFixed(2));
              if (c.endY !== undefined) c.endY = Number(((c.endY - chOffY) * sy).toFixed(2));
            }
            return c;
          });

          const groupEl: ISlideGroupElement = {
            ...baseActionAndMorph,
            id: elId,
            type: 'group',
            name: resolvedDisplayName || '组合对象',
            x: box.x,
            y: box.y,
            width: box.width,
            height: box.height,
            rotation: box.rotation,
            children: localChildren,
            childExtentWidth: box.width,
            childExtentHeight: box.height,
          };
          ordered.push(groupEl);
          if (spIdNum) spIdToElId.set(spIdNum, elId);
          continue;
        }

        if (meta?.kind === 'richElement' && meta.element && typeof meta.element === 'object') {
          const restored = Tools.deepClone(meta.element as ISlideElement);
          restored.x = box.x;
          restored.y = box.y;
          restored.width = box.width;
          restored.height = box.height;
          if (parsedMorphName) restored.morphName = parsedMorphName;
          if (parsedAction) restored.action = parsedAction;
          if (parsedAltText) restored.altText = parsedAltText;
          if (parsedDecorative) restored.isDecorative = true;
          if (restored.type === 'video' || restored.type === 'audio') {
            const p14 = parseP14MediaFromPicXml(item.xml, slideDir, slideRels);
            if (p14) {
              if (p14.trimStartSec !== undefined) restored.trimStartSec = p14.trimStartSec;
              if (p14.trimEndSec !== undefined) restored.trimEndSec = p14.trimEndSec;
              if (p14.fadeInMs !== undefined) restored.fadeInMs = p14.fadeInMs;
              if (p14.fadeOutMs !== undefined) restored.fadeOutMs = p14.fadeOutMs;
              if (p14.volume !== undefined) restored.volume = p14.volume;
              if (p14.bookmarks) restored.bookmarks = p14.bookmarks;
            }
          }
          ordered.push(restored);
          if (spIdNum) spIdToElId.set(spIdNum, restored.id);
          continue;
        }

        if (item.tag === 'p:sp') {
          const isTxBox = /txBox="1"/.test(item.xml) || /<p:ph\b/.test(item.xml) || meta?.kind === 'text';
          const spPrBlock = extractBalancedBlocks(item.xml, 'p:spPr')[0] ?? '';
          const prstMatch = /<a:prstGeom\s+prst="([^"]+)"/.exec(spPrBlock);
          const prstName = prstMatch?.[1] ?? 'rect';
          const txBodyBlock = extractBalancedBlocks(item.xml, 'p:txBody')[0] ?? '';
          const parsedTx = parseParagraphsFromTxBody(txBodyBlock, schemeMap);
          const parsedWarp =
            parseTextWarpFromTxBody(txBodyBlock) ??
            (meta?.textWarp as SlideTextWarpPreset | undefined);
          const elId = (meta?.id as string) || `el-${generateRandomId(6)}`;

          if (isTxBox && meta?.kind !== 'shape') {
            const fillHex = /<a:noFill\b/.test(spPrBlock.replace(/<a:ln[\s\S]*?<\/a:ln>/g, ''))
              ? undefined
              : parseFirstSrgbHex(spPrBlock.replace(/<a:ln[\s\S]*?<\/a:ln>/g, ''), schemeMap);
            const lnBlock = extractBalancedBlocks(spPrBlock, 'a:ln')[0] ?? '';
            const strokeHex = /<a:noFill\b/.test(lnBlock) ? undefined : parseFirstSrgbHex(lnBlock, schemeMap);
            const lnW = /<a:ln\b[^>]*w="(\d+)"/.exec(lnBlock);
            const bodyAnchor = /<a:bodyPr\b[^>]*anchor="([^"]+)"/.exec(txBodyBlock)?.[1];

            const textEl: ISlideTextElement = syncTextAndParagraphs({
              ...baseActionAndMorph,
              id: elId,
              type: 'text',
              name: resolvedDisplayName || '文本框',
              x: box.x,
              y: box.y,
              width: box.width,
              height: box.height,
              rotation: box.rotation,
              text: parsedTx.text,
              paragraphs: parsedTx.paragraphs,
              fontFamily: parsedTx.fontFamily,
              fontSize: parsedTx.fontSize ?? 18,
              fontWeight: parsedTx.fontWeight ?? 'normal',
              italic: parsedTx.italic,
              underline: parsedTx.underline,
              color: parsedTx.color ?? theme.colors.text,
              align: parsedTx.align ?? 'left',
              verticalAlign: bodyAnchor === 'ctr' ? 'middle' : bodyAnchor === 'b' ? 'bottom' : 'top',
              bullet: parsedTx.bullet ?? false,
              ...(fillHex ? { fillColor: fillHex } : {}),
              ...(strokeHex ? { strokeColor: strokeHex } : {}),
              ...(lnW ? { strokeWidth: emuToPt(Number(lnW[1])) } : {}),
              ...(meta?.wordArt ? { wordArt: meta.wordArt as ISlideTextElement['wordArt'] } : {}),
              ...(parsedWarp && parsedWarp !== 'none' ? { textWarp: parsedWarp } : {}),
              ...(meta?.placeholderRole
                ? { placeholderRole: meta.placeholderRole as ISlideTextElement['placeholderRole'] }
                : {}),
              ...(meta?.datasetBinding ? { datasetBinding: String(meta.datasetBinding) } : {}),
            });
            ordered.push(textEl);
          } else {
            const spPrNoLn = spPrBlock.replace(/<a:ln[\s\S]*?<\/a:ln>/g, '');
            const gradColors = Array.from(spPrNoLn.matchAll(/<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/g)).map(
              (m) => `#${m[1].toLowerCase()}`
            );
            const isGrad = /<a:gradFill\b/.test(spPrNoLn) && gradColors.length >= 2;
            const fillColor = parseFirstSrgbHex(spPrNoLn, schemeMap) ?? theme.colors.accent1;
            const lnBlock = extractBalancedBlocks(spPrBlock, 'a:ln')[0] ?? '';
            const strokeColor = parseFirstSrgbHex(lnBlock, schemeMap) ?? theme.colors.primary;
            const lnW = /<a:ln\b[^>]*w="(\d+)"/.exec(lnBlock);
            const strokeWidth = /<a:noFill\b/.test(lnBlock) ? 0 : lnW ? emuToPt(Number(lnW[1])) : 1;

            const custPolys =
              (Array.isArray(meta?.customPolygons)
                ? (meta!.customPolygons as Array<Array<{ x: number; y: number }>>)
                : undefined) ?? parseCustGeomFromSpPr(spPrBlock);
            const resolvedShapeType: SlideShapeKind =
              custPolys || meta?.shapeType === 'custom'
                ? 'custom'
                : (meta?.shapeType as SlideShapeKind | undefined) ??
                  OOXML_PRST_TO_SHAPE[prstName] ??
                  'rect';
            const customPath =
              typeof meta?.customPath === 'string'
                ? meta.customPath
                : custPolys
                  ? custPolys
                      .map((ring) =>
                        ring
                          .map(
                            (p, idx) =>
                              `${idx === 0 ? 'M' : 'L'} ${(p.x * box.width).toFixed(2)} ${(p.y * box.height).toFixed(2)}`
                          )
                          .concat('Z')
                          .join(' ')
                      )
                      .join(' ')
                  : undefined;

            const shapeEl: ISlideShapeElement = {
              ...baseActionAndMorph,
              id: elId,
              type: 'shape',
              name: resolvedDisplayName || '形状',
              shapeType: resolvedShapeType,
              x: box.x,
              y: box.y,
              width: box.width,
              height: box.height,
              rotation: box.rotation,
              fillColor,
              ...(isGrad ? { gradientFrom: gradColors[0], gradientTo: gradColors[1] } : {}),
              strokeColor,
              strokeWidth,
              cornerRadius: (meta?.cornerRadius as number | undefined) ?? 8,
              ...(customPath ? { customPath } : {}),
              ...(custPolys ? { customPolygons: custPolys } : {}),
              ...(parsedTx.text ? { text: parsedTx.text } : {}),
              ...(parsedTx.color ? { textColor: parsedTx.color } : {}),
              ...(parsedTx.fontSize ? { fontSize: parsedTx.fontSize } : {}),
              ...(parsedTx.fontWeight ? { fontWeight: parsedTx.fontWeight } : {}),
              ...(parsedTx.align && parsedTx.align !== 'justify' ? { textAlign: parsedTx.align } : {}),
              ...(parsedWarp && parsedWarp !== 'none' ? { textWarp: parsedWarp } : {}),
            };
            ordered.push(shapeEl);
          }

          if (spIdNum) spIdToElId.set(spIdNum, elId);
        } else if (item.tag === 'p:cxnSp') {
          const elId = (meta?.id as string) || `el-${generateRandomId(6)}`;
          const prst = /<a:prstGeom\s+prst="([^"]+)"/.exec(item.xml)?.[1] ?? 'line';
          const connectorType: SlideConnectorKind = prst.includes('curved')
            ? 'curved'
            : prst.includes('bent')
              ? 'elbow'
              : 'straight';
          const lnBlock = extractBalancedBlocks(item.xml, 'a:ln')[0] ?? '';
          const strokeColor = parseFirstSrgbHex(lnBlock, schemeMap) ?? theme.colors.accent1;
          const lnW = /<a:ln\b[^>]*w="(\d+)"/.exec(lnBlock);
          const startX = (meta?.startX as number | undefined) ?? (box.flipH ? box.x + box.width : box.x);
          const startY = (meta?.startY as number | undefined) ?? (box.flipV ? box.y + box.height : box.y);
          const endX = (meta?.endX as number | undefined) ?? (box.flipH ? box.x : box.x + box.width);
          const endY = (meta?.endY as number | undefined) ?? (box.flipV ? box.y : box.y + box.height);

          const stSpId = Number(/<a:stCxn\s+id="(\d+)"/.exec(item.xml)?.[1] ?? 0);
          const endSpId = Number(/<a:endCxn\s+id="(\d+)"/.exec(item.xml)?.[1] ?? 0);

          const connEl: ISlideConnectorElement = {
            ...baseActionAndMorph,
            id: elId,
            type: 'connector',
            name: resolvedDisplayName || '连接线',
            connectorType,
            x: box.x,
            y: box.y,
            width: box.width,
            height: box.height,
            startX,
            startY,
            endX,
            endY,
            ...(meta?.fromElementId ? { fromElementId: String(meta.fromElementId) } : {}),
            ...(meta?.toElementId ? { toElementId: String(meta.toElementId) } : {}),
            startArrow: /<a:headEnd\b[^>]*type="(?!none)/.test(lnBlock),
            endArrow: /<a:tailEnd\b[^>]*type="(?!none)/.test(lnBlock),
            strokeColor,
            strokeWidth: lnW ? emuToPt(Number(lnW[1])) : 2,
            ...(meta?.label ? { label: String(meta.label) } : {}),
            ...(meta?.labelColor ? { labelColor: String(meta.labelColor) } : {}),
          };
          ordered.push(connEl);
          if (spIdNum) spIdToElId.set(spIdNum, elId);
          if (stSpId || endSpId) {
            pendingConnectorRefs.push({
              conn: connEl,
              stSpId: stSpId || undefined,
              endSpId: endSpId || undefined,
            });
          }
        } else if (item.tag === 'p:pic') {
          const elId = (meta?.id as string) || `el-${generateRandomId(6)}`;
          const rEmbed = /r:embed="([^"]+)"/.exec(item.xml)?.[1];
          const media = readMediaAsDataUrl(rEmbed);
          const p14Media = parseP14MediaFromPicXml(item.xml, slideDir, slideRels);
          if (p14Media) {
            const mediaEl: ISlideMediaElement = {
              ...baseActionAndMorph,
              id: elId,
              type: p14Media.mediaType,
              name: resolvedDisplayName || (p14Media.mediaType === 'audio' ? '音频媒体' : '视频媒体'),
              x: box.x,
              y: box.y,
              width: box.width,
              height: box.height,
              rotation: box.rotation,
              src: p14Media.src ?? '',
              ...(media?.dataUrl ? { poster: media.dataUrl } : {}),
              ...(p14Media.trimStartSec !== undefined ? { trimStartSec: p14Media.trimStartSec } : {}),
              ...(p14Media.trimEndSec !== undefined ? { trimEndSec: p14Media.trimEndSec } : {}),
              ...(p14Media.fadeInMs !== undefined ? { fadeInMs: p14Media.fadeInMs } : {}),
              ...(p14Media.fadeOutMs !== undefined ? { fadeOutMs: p14Media.fadeOutMs } : {}),
              ...(p14Media.volume !== undefined ? { volume: p14Media.volume } : {}),
              ...(p14Media.bookmarks ? { bookmarks: p14Media.bookmarks } : {}),
            };
            ordered.push(mediaEl);
          } else {
            const picSpPr = extractBalancedBlocks(item.xml, 'p:spPr')[0] ?? '';
            const picPrst = /<a:prstGeom\s+prst="([^"]+)"/.exec(picSpPr)?.[1];
            const parsedAdj: Record<string, number> = {};
            const avLstBlock = extractBalancedBlocks(picSpPr, 'a:avLst')[0] ?? '';
            for (const gm of avLstBlock.matchAll(/<a:gd\b([^>]*)\/?>/g)) {
              const gName = getAttr(gm[1], 'name');
              const gFmla = getAttr(gm[1], 'fmla');
              const valMatch = gFmla ? /^val\s+(-?\d+)/.exec(gFmla.trim()) : null;
              if (gName && valMatch) {
                parsedAdj[gName] = Number(valMatch[1]);
              }
            }
            const resolvedPrst =
              (meta?.prstGeom as string | undefined) ??
              (picPrst && picPrst !== 'rect' ? picPrst : undefined);
            const resolvedAdj =
              (meta?.adjustValues as Record<string, number> | undefined) ??
              (Object.keys(parsedAdj).length > 0 ? parsedAdj : undefined);

            const imgEl: ISlideImageElement = {
              ...baseActionAndMorph,
              id: elId,
              type: meta?.kind === 'svg' || media?.isSvg ? 'svg' : 'image',
              name: resolvedDisplayName || '图片',
              x: box.x,
              y: box.y,
              width: box.width,
              height: box.height,
              rotation: box.rotation,
              src: media?.dataUrl ?? '',
              fit: (meta?.fit as ISlideImageElement['fit']) ?? 'contain',
              ...(meta?.crop ? { crop: meta.crop as ISlideImageElement['crop'] } : {}),
              ...(resolvedPrst ? { prstGeom: resolvedPrst } : {}),
              ...(resolvedAdj ? { adjustValues: resolvedAdj } : {}),
            };
            ordered.push(imgEl);
          }
          if (spIdNum) spIdToElId.set(spIdNum, elId);
        } else if (item.tag === 'p:graphicFrame') {
          const elId = (meta?.id as string) || `el-${generateRandomId(6)}`;
          if (/<a:tbl\b/.test(item.xml)) {
            const tblXml = extractBalancedBlocks(item.xml, 'a:tbl')[0] ?? '';
            const colWidths = Array.from(tblXml.matchAll(/<a:gridCol\s+w="(\d+)"/g)).map((m) =>
              emuToPt(Number(m[1]))
            );
            const trBlocks = extractBalancedBlocks(tblXml, 'a:tr');
            const rowHeights: number[] = [];
            const cells: ISlideTableCell[][] = [];

            for (const trXml of trBlocks) {
              const hMatch = /^<a:tr\b[^>]*h="(\d+)"/.exec(trXml);
              rowHeights.push(hMatch ? emuToPt(Number(hMatch[1])) : 36);
              const tcBlocks = extractBalancedBlocks(trXml, 'a:tc');
              const rowCells: ISlideTableCell[] = tcBlocks.map((tcXml) => {
                const tcOpen = /^<a:tc\b([^>]*)>/.exec(tcXml)?.[1] ?? '';
                const colSpan = Number(getAttr(tcOpen, 'gridSpan') ?? 1);
                const rowSpan = Number(getAttr(tcOpen, 'rowSpan') ?? 1);
                const txBlock = extractBalancedBlocks(tcXml, 'a:txBody')[0] ?? '';
                const parsedTx = parseParagraphsFromTxBody(txBlock, schemeMap);
                const tcPrBlock = extractBalancedBlocks(tcXml, 'a:tcPr')[0] ?? '';
                const tcPrNoBorders = tcPrBlock.replace(/<a:ln[LRTB][\s\S]*?<\/a:ln[LRTB]>/g, '');
                const bgHex = parseFirstSrgbHex(tcPrNoBorders, schemeMap);

                return {
                  text: parsedTx.text,
                  ...(parsedTx.fontWeight === 'bold' ? { bold: true } : {}),
                  ...(parsedTx.italic ? { italic: true } : {}),
                  ...(parsedTx.color ? { color: parsedTx.color } : {}),
                  ...(bgHex ? { bg: bgHex } : {}),
                  ...(parsedTx.fontSize ? { fontSize: parsedTx.fontSize } : {}),
                  ...(parsedTx.align && parsedTx.align !== 'justify' ? { align: parsedTx.align } : {}),
                  ...(colSpan > 1 ? { colSpan } : {}),
                  ...(rowSpan > 1 ? { rowSpan } : {}),
                };
              });
              cells.push(rowCells);
            }

            const rows = cells.length;
            const cols = Math.max(colWidths.length, cells[0]?.length ?? 1);
            const tblEl: ISlideTableElement = {
              ...baseActionAndMorph,
              id: elId,
              type: 'table',
              name: resolvedDisplayName || '表格',
              x: box.x,
              y: box.y,
              width: box.width,
              height: box.height,
              rows,
              cols,
              colWidths: colWidths.length === cols ? colWidths : Array.from({ length: cols }, () => box.width / cols),
              rowHeights,
              cells,
              headerRow: (meta?.headerRow as boolean | undefined) ?? !/firstRow="0"/.test(tblXml),
              ...(meta?.headerBg ? { headerBg: String(meta.headerBg) } : {}),
              ...(meta?.headerColor ? { headerColor: String(meta.headerColor) } : {}),
              ...(meta?.borderColor ? { borderColor: String(meta.borderColor) } : {}),
              ...(meta?.zebraBg ? { zebraBg: String(meta.zebraBg) } : {}),
              ...(meta?.datasetLoopCode ? { datasetLoopCode: String(meta.datasetLoopCode) } : {}),
            };
            ordered.push(tblEl);
            if (spIdNum) spIdToElId.set(spIdNum, elId);
          } else if (/<c:chart\b/.test(item.xml)) {
            const chartRId = /<c:chart\b[^>]*r:id="([^"]+)"/.exec(item.xml)?.[1];
            const cRel = chartRId ? slideRels.get(chartRId) : undefined;
            const chartPath = cRel ? resolveZipRelativePath(slideDir, cRel.target) : '';
            const chartXml = chartPath ? readText(chartPath) : undefined;
            if (chartXml) {
              const chartEl = {
                ...parseChartXmlToElement(
                  chartXml,
                  {
                    id: elId,
                    name: resolvedDisplayName,
                    x: box.x,
                    y: box.y,
                    width: box.width,
                    height: box.height,
                  },
                  schemeMap,
                  meta
                ),
                ...baseActionAndMorph,
              };
              ordered.push(chartEl);
              if (spIdNum) spIdToElId.set(spIdNum, chartEl.id);
            }
          } else if (/<dgm:relIds\b/.test(item.xml) || /drawingml\/2006\/diagram/.test(item.xml)) {
            const relOpen = /<dgm:relIds\b([^>]*)\/?>/.exec(item.xml)?.[1] ?? '';
            const dmRId = getAttr(relOpen, 'r:dm');
            const loRId = getAttr(relOpen, 'r:lo');
            const qsRId = getAttr(relOpen, 'r:qs');
            const csRId = getAttr(relOpen, 'r:cs');

            const dmRel = dmRId ? slideRels.get(dmRId) : undefined;
            const loRel = loRId ? slideRels.get(loRId) : undefined;
            const qsRel = qsRId ? slideRels.get(qsRId) : undefined;
            const csRel = csRId ? slideRels.get(csRId) : undefined;

            const dmXml = dmRel ? readText(resolveZipRelativePath(slideDir, dmRel.target)) : undefined;
            const loXml = loRel ? readText(resolveZipRelativePath(slideDir, loRel.target)) : undefined;
            const qsXml = qsRel ? readText(resolveZipRelativePath(slideDir, qsRel.target)) : undefined;
            const csXml = csRel ? readText(resolveZipRelativePath(slideDir, csRel.target)) : undefined;

            const layoutDefOpen = loXml ? /<dgm:layoutDef\b([^>]*)>/.exec(loXml)?.[1] ?? '' : '';
            const layoutUrn =
              getAttr(layoutDefOpen, 'uniqueId') ||
              'urn:microsoft.com/office/officeart/2005/8/layout/process1';
            const loTitleTag = loXml ? /<dgm:title\b([^>]*)\/?>/.exec(loXml)?.[1] ?? '' : '';
            const diagramTitle =
              (typeof meta?.title === 'string' ? meta.title : undefined) ??
              (getAttr(loTitleTag, 'val') || undefined);
            const quickStyleId = qsXml
              ? getAttr(/<dgm:styleDef\b([^>]*)>/.exec(qsXml)?.[1] ?? '', 'uniqueId')
              : undefined;
            const colorStyleId = csXml
              ? getAttr(/<dgm:colorsDef\b([^>]*)>/.exec(csXml)?.[1] ?? '', 'uniqueId')
              : undefined;

            const nodes: Record<string, ISmartArtDataNode> = {};
            const rootNodeIds: string[] = [];
            let docModelId = '0';

            if (dmXml) {
              const ptLstXml = extractBalancedBlocks(dmXml, 'dgm:ptLst')[0] ?? dmXml;
              // Match both self-closing `<dgm:pt .../>` and paired `<dgm:pt ...>...</dgm:pt>`
              for (const scMatch of ptLstXml.matchAll(/<dgm:pt\b([^>]*)\/>/g)) {
                const mId = getAttr(scMatch[1], 'modelId');
                const ptType = getAttr(scMatch[1], 'type');
                if (ptType === 'doc' && mId) {
                  docModelId = mId;
                }
              }
              const ptBlocks = extractBalancedBlocks(ptLstXml, 'dgm:pt');
              for (const ptXml of ptBlocks) {
                const ptOpen = /^<dgm:pt\b([^>]*)>/.exec(ptXml)?.[1] ?? '';
                const mId = getAttr(ptOpen, 'modelId');
                const ptType = getAttr(ptOpen, 'type') ?? 'node';
                if (!mId) continue;
                if (ptType === 'doc') {
                  docModelId = mId;
                  continue;
                }
                if (ptType === 'parTrans' || ptType === 'sibTrans' || ptType === 'pres') {
                  continue;
                }
                const tBlock = extractBalancedBlocks(ptXml, 'dgm:t')[0] ?? '';
                const pBlocks = extractBalancedBlocks(tBlock, 'a:p');
                const pLines = pBlocks.map((pB) =>
                  Array.from(pB.matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g))
                    .map((tm) => unescapeXml(tm[1]))
                    .join('')
                );
                const textVal = pLines.join('\n');
                nodes[mId] = {
                  id: mId,
                  childIds: [],
                  role:
                    ptType === 'asst'
                      ? SmartArtNodeRoleEnum.Assistant
                      : SmartArtNodeRoleEnum.Content,
                  text: {
                    isRichText: false,
                    isHorizontal: true,
                    text: textVal,
                  },
                  fontSizeMode: SmartArtTextFontSizeModeEnum.Auto,
                };
              }

              const cxnLstXml = extractBalancedBlocks(dmXml, 'dgm:cxnLst')[0] ?? '';
              const rawEdges: Array<{ srcId: string; destId: string; srcOrd: number }> = [];
              for (const cm of cxnLstXml.matchAll(/<dgm:cxn\b([^>]*?)(?:\/>|>)/g)) {
                const cxnType = getAttr(cm[1], 'type') ?? 'parOf';
                if (cxnType !== 'parOf' && cxnType !== 'asst') continue;
                const srcId = getAttr(cm[1], 'srcId');
                const destId = getAttr(cm[1], 'destId');
                const srcOrd = Number(getAttr(cm[1], 'srcOrd') ?? 0);
                if (srcId !== undefined && destId !== undefined) {
                  rawEdges.push({ srcId, destId, srcOrd });
                }
              }
              rawEdges.sort((a, b) => a.srcOrd - b.srcOrd);

              for (const edge of rawEdges) {
                if (!nodes[edge.destId]) continue;
                if (edge.srcId === docModelId || !nodes[edge.srcId]) {
                  if (!rootNodeIds.includes(edge.destId)) {
                    rootNodeIds.push(edge.destId);
                  }
                } else {
                  nodes[edge.destId].parentId = edge.srcId;
                  if (!nodes[edge.srcId].childIds.includes(edge.destId)) {
                    nodes[edge.srcId].childIds.push(edge.destId);
                  }
                }
              }
            }

            for (const nid of Object.keys(nodes)) {
              if (!nodes[nid].parentId && !rootNodeIds.includes(nid)) {
                rootNodeIds.push(nid);
              }
            }

            const { category, internalLayout } = resolveSmartArtCategoryAndLayout(layoutUrn);
            const direction =
              meta?.direction === SmartArtDirectionEnum.RightToLeft
                ? SmartArtDirectionEnum.RightToLeft
                : SmartArtDirectionEnum.LeftToRight;
            const smartArtData = rebuildSmartArtPresentationShapes(
              {
                version: 1,
                viewport: { width: box.width, height: box.height },
                layout: {
                  id: layoutUrn,
                  category,
                  editCapabilities: {
                    maxDepth: 5,
                    supportsAddAfter: true,
                    supportsAssistant: category === 'hierarchy',
                  },
                },
                style: {
                  ...(quickStyleId ? { quickStyleId } : {}),
                  ...(colorStyleId ? { colorStyleId } : {}),
                },
                direction,
                rootNodeIds,
                nodes,
                presentationShapeOrder: [],
                presentationShapes: {},
              },
              box.width,
              box.height
            );

            const smartArtEl: ISlideSmartArtElement = {
              ...baseActionAndMorph,
              id: elId,
              type: 'smartArt',
              name: resolvedDisplayName || '智能图示',
              x: box.x,
              y: box.y,
              width: box.width,
              height: box.height,
              rotation: box.rotation,
              layout: internalLayout,
              smartArtType: internalLayout,
              layoutId: layoutUrn,
              ...(diagramTitle ? { title: diagramTitle } : {}),
              ...(typeof meta?.accentColor === 'string' ? { accentColor: meta.accentColor } : {}),
              items: smartArtDataToItems(smartArtData),
              smartArtData,
              presentationShapes: smartArtData.presentationShapes,
              presentationShapeOrder: smartArtData.presentationShapeOrder,
              shapeData: {
                shapeType: ShapeTypeEnum.SmartArt,
                smartArt: smartArtData,
              },
            };
            ordered.push(smartArtEl);
            if (spIdNum) spIdToElId.set(spIdNum, smartArtEl.id);
          }
        }
      }

      return { ordered };
    };

    const topParsed = parseShapeTreeBlockList(spTreeBlock);
    const elements: Record<string, ISlideElement> = {};
    const elementOrder: string[] = [];
    for (const el of topParsed.ordered) {
      elements[el.id] = el;
      elementOrder.push(el.id);
    }

    // Resolve connector OOXML shape IDs (`stCxn`/`endCxn`) back to element IDs
    for (const ref of pendingConnectorRefs) {
      const conn = ref.conn;
      if (!conn.fromElementId && ref.stSpId && spIdToElId.has(ref.stSpId)) {
        conn.fromElementId = spIdToElId.get(ref.stSpId);
      }
      if (!conn.toElementId && ref.endSpId && spIdToElId.has(ref.endSpId)) {
        conn.toElementId = spIdToElId.get(ref.endSpId);
      }
    }

    // Parse linked `notesSlideN.xml` for `speakerNotes`
    let speakerNotes = '';
    for (const rel of slideRels.values()) {
      if (rel.type.endsWith('/notesSlide')) {
        const notesPath = resolveZipRelativePath(slideDir, rel.target);
        const notesXml = readText(notesPath);
        if (notesXml) {
          const spBlocks = extractBalancedBlocks(notesXml, 'p:sp');
          const bodySp =
            spBlocks.find((b) => /<p:ph\b[^>]*type="body"/.test(b)) ?? spBlocks[0] ?? '';
          const txBody = extractBalancedBlocks(bodySp, 'p:txBody')[0] ?? '';
          const parsedNotes = parseParagraphsFromTxBody(txBody, schemeMap);
          speakerNotes = parsedNotes.text;
        }
        break;
      }
    }

    const xmlTransition = parseTransitionFromSlideXml(slideXml);
    const metaTransition = slideMeta?.transition as ISlideTransition | undefined;
    const parsedTransition = xmlTransition
      ? {
          ...xmlTransition,
          ...(metaTransition?.durationMs ? { durationMs: metaTransition.durationMs } : {}),
        }
      : metaTransition;
    const xmlAnimations = parseTimingAnimationsFromSlideXml(slideXml, spIdToElId);
    let parsedAnimations: ISlideAnimation[];
    if (Array.isArray(slideMeta?.animations)) {
      const usedXmlIdx = new Set<number>();
      parsedAnimations = (slideMeta!.animations as ISlideAnimation[]).map((metaAnim) => {
        const matchIdx = xmlAnimations.findIndex(
          (xa, idx) =>
            !usedXmlIdx.has(idx) &&
            xa.elementId === metaAnim.elementId &&
            xa.category === metaAnim.category
        );
        if (matchIdx >= 0) {
          usedXmlIdx.add(matchIdx);
          const xmlAnim = xmlAnimations[matchIdx];
          return {
            ...metaAnim,
            ...(xmlAnim.motionPathSvg !== undefined
              ? { motionPathSvg: xmlAnim.motionPathSvg }
              : {}),
            ...(xmlAnim.triggerElementId !== undefined
              ? { triggerElementId: xmlAnim.triggerElementId }
              : {}),
          };
        }
        return metaAnim;
      });
    } else {
      parsedAnimations = xmlAnimations;
    }

    slides[slideId] = {
      id: slideId,
      title: slideTitle,
      layoutId: (slideMeta?.layoutId as string) || 'layout-title-content',
      hidden,
      showSlideNumber: (slideMeta?.showSlideNumber as boolean | undefined) ?? true,
      speakerNotes,
      ...(background ? { background } : {}),
      ...(parsedTransition ? { transition: parsedTransition } : {}),
      animations: parsedAnimations,
      elementOrder,
      ...(Array.isArray(slideMeta?.readingOrder)
        ? { readingOrder: slideMeta!.readingOrder as string[] }
        : {}),
      elements,
      ...(Array.isArray(slideMeta?.comments)
        ? { comments: slideMeta!.comments as ISlideCommentThread[] }
        : {}),
    };
    slideOrder.push(slideId);
  });

  // Parse `<p14:sectionLst>` if present
  const sections: ISlideSection[] = [];
  const secBlocks = extractBalancedBlocks(presXml, 'p14:section');
  for (const secXml of secBlocks) {
    const secName = getAttr(/^<p14:section\b([^>]*)>/.exec(secXml)?.[1] ?? '', 'name') ?? '章节';
    const secSlideIds: string[] = [];
    for (const m of secXml.matchAll(/<p14:sldId\s+id="(\d+)"/g)) {
      const mapped = ooxmlSldNumIdToSlideId.get(m[1]);
      if (mapped && slides[mapped]) secSlideIds.push(mapped);
    }
    if (secSlideIds.length > 0) {
      sections.push({
        id: `sec-${generateRandomId(5)}`,
        title: secName,
        slideIds: secSlideIds,
        collapsed: false,
      });
    }
  }

  // Restore SlideMaster metadata (`masters`, `layouts`, `slideshowSettings`) if present
  const masterXml = readText('ppt/slideMasters/slideMaster1.xml') ?? '';
  const masterNvGrp = /<p:nvGrpSpPr>[\s\S]*?<p:cNvPr\b([^>]*)\/?>/.exec(masterXml);
  const masterMeta = decodeElementMetaDescr(
    masterNvGrp ? getAttr(masterNvGrp[1], 'descr') : undefined
  );
  const presPropsXml = readText('ppt/presProps.xml') ?? '';
  const hasLoopFlag = /<p:showPr\b[^>]*loop="1"/.test(presPropsXml);

  const masters: ISlideMaster[] =
    Array.isArray(masterMeta?.masters) && masterMeta!.masters.length > 0
      ? (masterMeta!.masters as ISlideMaster[])
      : createDefaultSlideMasters(theme);
  const layouts: ISlideLayout[] =
    Array.isArray(masterMeta?.layouts) && masterMeta!.layouts.length > 0
      ? (masterMeta!.layouts as ISlideLayout[])
      : createDefaultSlideLayouts(masters[0].id);
  const slideshowSettings: ISlideShowSettings | undefined =
    masterMeta?.slideshowSettings && typeof masterMeta.slideshowSettings === 'object'
      ? (masterMeta.slideshowSettings as ISlideShowSettings)
      : hasLoopFlag
        ? { loopContinuously: true }
        : undefined;

  const permissions: ISlideDeckPermissionConfig | undefined =
    masterMeta?.permissions && typeof masterMeta.permissions === 'object'
      ? (masterMeta.permissions as ISlideDeckPermissionConfig)
      : undefined;

  return createDefaultSlideUnitData({
    id: options?.unitId || `slide-pptx-${generateRandomId(6)}`,
    name: deckName,
    activeSlideId: slideOrder[0],
    slideSize,
    theme,
    masters,
    layouts,
    ...(sections.length > 0 ? { sections } : {}),
    slideOrder,
    slides,
    ...(slideshowSettings ? { slideshowSettings } : {}),
    ...(permissions ? { permissions } : {}),
  });
}

export async function importPptxBytes(
  source: Uint8Array | ArrayBuffer | Blob,
  options?: IPptxImportOptions
): Promise<ISlideUnitData> {
  let bytes: Uint8Array;
  if (source instanceof Uint8Array) {
    bytes = source;
  } else if (source instanceof ArrayBuffer) {
    bytes = new Uint8Array(source);
  } else if (typeof Blob !== 'undefined' && source instanceof Blob) {
    bytes = new Uint8Array(await source.arrayBuffer());
  } else {
    throw new Error('[UniverSlides] Unsupported PPTX binary source.');
  }
  return importPptxBytesSync(bytes, options);
}

export {
  exportPptxBytes as encodePptx,
  exportPptxBytesSync as encodePptxSync,
  importPptxBytes as decodePptx,
  importPptxBytesSync as decodePptxSync,
};
