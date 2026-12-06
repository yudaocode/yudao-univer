import {
  type IPdfStampElement,
  type IPdfSvgElement,
  PdfElementType,
} from '../types/pdf-data';

export type PdfStandardStampPresetId =
  | 'approved'
  | 'rejected'
  | 'confidential'
  | 'draft'
  | 'reviewed'
  | 'urgent'
  | 'void'
  | 'archived';

export type PdfApprovalStampShape = 'rect' | 'pill' | 'circle';

export interface IPdfStandardStampPreset {
  id: PdfStandardStampPresetId;
  title: string;
  subtitle: string;
  color: string;
  shape: PdfApprovalStampShape;
}

export const PDF_STANDARD_STAMP_PRESETS: readonly IPdfStandardStampPreset[] = [
  {
    id: 'approved',
    title: '已批准',
    subtitle: 'APPROVED',
    color: '#16A34A',
    shape: 'rect',
  },
  {
    id: 'rejected',
    title: '已驳回',
    subtitle: 'REJECTED',
    color: '#DC2626',
    shape: 'rect',
  },
  {
    id: 'confidential',
    title: '机密文件',
    subtitle: 'CONFIDENTIAL',
    color: '#B91C1C',
    shape: 'pill',
  },
  {
    id: 'draft',
    title: '草稿仅供参考',
    subtitle: 'DRAFT ONLY',
    color: '#2563EB',
    shape: 'pill',
  },
  {
    id: 'reviewed',
    title: '已审核',
    subtitle: 'REVIEWED',
    color: '#0D9488',
    shape: 'rect',
  },
  {
    id: 'urgent',
    title: '特急办理',
    subtitle: 'URGENT',
    color: '#EA580C',
    shape: 'pill',
  },
  {
    id: 'void',
    title: '已作废',
    subtitle: 'VOID',
    color: '#64748B',
    shape: 'rect',
  },
  {
    id: 'archived',
    title: '已归档',
    subtitle: 'ARCHIVED',
    color: '#4F46E5',
    shape: 'circle',
  },
] as const;

export const PDF_STANDARD_STAMP_PRESET_MAP: Record<
  PdfStandardStampPresetId,
  IPdfStandardStampPreset
> = PDF_STANDARD_STAMP_PRESETS.reduce(
  (acc, item) => {
    acc[item.id] = item;
    return acc;
  },
  {} as Record<PdfStandardStampPresetId, IPdfStandardStampPreset>
);

export function getPdfStandardStampPreset(
  presetId?: string
): IPdfStandardStampPreset | undefined {
  if (!presetId) return undefined;
  return PDF_STANDARD_STAMP_PRESETS.find((p) => p.id === presetId);
}

export interface IBuildPdfApprovalStampOptions {
  preset?: PdfStandardStampPresetId | string;
  title?: string;
  subtitle?: string;
  signer?: string;
  dateText?: string;
  color?: string;
  shape?: PdfApprovalStampShape;
}

function escapeXmlAttrOrText(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function sanitizeHexColor(color?: string, fallback = '#DC2626'): string {
  const trimmed = (color ?? '').trim();
  if (/^#[0-9a-fA-F]{3,8}$/.test(trimmed)) {
    return trimmed;
  }
  return fallback;
}

function buildPresetStatusGlyphPath(
  presetId: string | undefined,
  cx: number,
  cy: number,
  r: number
): string {
  switch (presetId) {
    case 'approved':
    case 'reviewed':
      return `M ${cx - r * 0.55},${cy + r * 0.05} L ${cx - r * 0.15},${cy + r * 0.45} L ${cx + r * 0.6},${cy - r * 0.42}`;
    case 'rejected':
    case 'void':
      return `M ${cx - r * 0.45},${cy - r * 0.45} L ${cx + r * 0.45},${cy + r * 0.45} M ${cx + r * 0.45},${cy - r * 0.45} L ${cx - r * 0.45},${cy + r * 0.45}`;
    case 'urgent':
      return `M ${cx + r * 0.1},${cy - r * 0.65} L ${cx - r * 0.42},${cy + r * 0.08} L ${cx + r * 0.04},${cy + r * 0.08} L ${cx - r * 0.12},${cy + r * 0.65} L ${cx + r * 0.45},${cy - r * 0.08} L ${cx - r * 0.02},${cy - r * 0.08} Z`;
    case 'confidential':
      return `M ${cx},${cy - r * 0.62} L ${cx + r * 0.52},${cy - r * 0.35} L ${cx + r * 0.52},${cy + r * 0.12} C ${cx + r * 0.52},${cy + r * 0.45} ${cx + r * 0.25},${cy + r * 0.65} ${cx},${cy + r * 0.72} C ${cx - r * 0.25},${cy + r * 0.65} ${cx - r * 0.52},${cy + r * 0.45} ${cx - r * 0.52},${cy + r * 0.12} L ${cx - r * 0.52},${cy - r * 0.35} Z`;
    default:
      return `M ${cx},${cy - r * 0.6} L ${cx + r * 0.18},${cy - r * 0.18} L ${cx + r * 0.62},${cy - r * 0.14} L ${cx + r * 0.28},${cy + r * 0.16} L ${cx + r * 0.38},${cy + r * 0.6} L ${cx},${cy + r * 0.36} L ${cx - r * 0.38},${cy + r * 0.6} L ${cx - r * 0.28},${cy + r * 0.16} L ${cx - r * 0.62},${cy - r * 0.14} L ${cx - r * 0.18},${cy - r * 0.18} Z`;
  }
}

/**
 * Generates a crisp, self-contained vector `<svg>` approval stamp suitable for both browser rendering
 * and direct vector PDF export via `AddPdfElementCommand` (`PdfElementType.SVG` or `PdfElementType.STAMP`).
 */
export function buildPdfApprovalStampSvg(options: IBuildPdfApprovalStampOptions): string {
  const preset = getPdfStandardStampPreset(options.preset);
  const title = (options.title ?? preset?.title ?? '已批准').trim() || '已批准';
  const subtitle = (options.subtitle ?? preset?.subtitle ?? '').trim();
  const signer = (options.signer ?? '').trim();
  const dateText = (options.dateText ?? '').trim();
  const shape: PdfApprovalStampShape = options.shape ?? preset?.shape ?? 'rect';
  const color = sanitizeHexColor(options.color, preset?.color ?? '#DC2626');
  const metaLine = [signer, dateText].filter(Boolean).join(' · ');

  if (shape === 'circle') {
    const size = 120;
    const cx = 60;
    const cy = 60;
    const starPoints = '60,39 62.6,44.4 68.5,45.2 64.2,49.3 65.3,55.2 60,52.3 54.7,55.2 55.8,49.3 51.5,45.2 57.4,44.4';
    return [
      `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${size} ${size}" width="${size}" height="${size}">`,
      `<circle cx="${cx}" cy="${cy}" r="55" fill="${color}" fill-opacity="0.05" stroke="${color}" stroke-width="3.2"/>`,
      `<circle cx="${cx}" cy="${cy}" r="50" fill="none" stroke="${color}" stroke-width="1.1" stroke-dasharray="3 2"/>`,
      `<polygon points="${starPoints}" fill="${color}"/>`,
      `<line x1="20" y1="62" x2="100" y2="62" stroke="${color}" stroke-width="1"/>`,
      `<text x="${cx}" y="31" text-anchor="middle" font-family="PingFang SC, Microsoft YaHei, Helvetica, sans-serif" font-size="14" font-weight="bold" fill="${color}">${escapeXmlAttrOrText(title)}</text>`,
      subtitle
        ? `<text x="${cx}" y="77" text-anchor="middle" font-family="Helvetica, Arial, sans-serif" font-size="9.5" font-weight="bold" fill="${color}">${escapeXmlAttrOrText(subtitle)}</text>`
        : '',
      metaLine
        ? `<text x="${cx}" y="92" text-anchor="middle" font-family="PingFang SC, Microsoft YaHei, Helvetica, sans-serif" font-size="8.2" fill="${color}">${escapeXmlAttrOrText(metaLine)}</text>`
        : '',
      '</svg>',
    ]
      .filter(Boolean)
      .join('');
  }

  const vbW = 188;
  const vbH = metaLine ? 74 : 58;
  const outerRx = shape === 'pill' ? Math.round((vbH - 6) / 2) : 7;
  const innerRx = shape === 'pill' ? Math.round((vbH - 13) / 2) : 4.5;
  const badgeCx = 27;
  const badgeCy = metaLine ? 25 : Math.round(vbH / 2);
  const glyphPath = buildPresetStatusGlyphPath(options.preset, badgeCx, badgeCy, 8.5);
  const isFilledGlyph =
    options.preset !== 'approved' &&
    options.preset !== 'reviewed' &&
    options.preset !== 'rejected' &&
    options.preset !== 'void';

  const textCenterX = 108;
  const titleY = subtitle ? (metaLine ? 23 : 26) : metaLine ? 29 : 34;
  const subtitleY = metaLine ? 38 : 43;

  return [
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${vbW} ${vbH}" width="${vbW}" height="${vbH}">`,
    `<rect x="3" y="3" width="${vbW - 6}" height="${vbH - 6}" rx="${outerRx}" ry="${outerRx}" fill="${color}" fill-opacity="0.05" stroke="${color}" stroke-width="2.6"/>`,
    `<rect x="6.5" y="6.5" width="${vbW - 13}" height="${vbH - 13}" rx="${innerRx}" ry="${innerRx}" fill="none" stroke="${color}" stroke-width="0.9"/>`,
    `<circle cx="${badgeCx}" cy="${badgeCy}" r="11.5" fill="${color}" fill-opacity="0.1" stroke="${color}" stroke-width="1.3"/>`,
    isFilledGlyph
      ? `<path d="${glyphPath}" fill="${color}" stroke="none"/>`
      : `<path d="${glyphPath}" fill="none" stroke="${color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>`,
    `<text x="${textCenterX}" y="${titleY}" text-anchor="middle" font-family="PingFang SC, Microsoft YaHei, Helvetica, sans-serif" font-size="14.5" font-weight="bold" fill="${color}">${escapeXmlAttrOrText(title)}</text>`,
    subtitle
      ? `<text x="${textCenterX}" y="${subtitleY}" text-anchor="middle" font-family="Helvetica, Arial, sans-serif" font-size="9" font-weight="bold" fill="${color}">${escapeXmlAttrOrText(subtitle)}</text>`
      : '',
    metaLine
      ? `<line x1="16" y1="47" x2="${vbW - 16}" y2="47" stroke="${color}" stroke-width="0.9" stroke-dasharray="3 2"/>`
      : '',
    metaLine
      ? `<text x="${vbW / 2}" y="60" text-anchor="middle" font-family="PingFang SC, Microsoft YaHei, Helvetica, sans-serif" font-size="8.8" fill="${color}">${escapeXmlAttrOrText(metaLine)}</text>`
      : '',
    '</svg>',
  ]
    .filter(Boolean)
    .join('');
}

export interface ISvgTextDrawDescriptor {
  text: string;
  leftPt: number;
  topPt: number;
  widthPt: number;
  heightPt: number;
  fontSizePt: number;
  bold: boolean;
  color: string;
  align: 'left' | 'center' | 'right';
}

function unescapeXmlEntities(raw: string): string {
  return raw
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

/**
 * Extracts positioned `<text>` labels from a stamp/diagram `<svg>` scaled to `(boxWidthPt, boxHeightPt)`
 * so `exportPdfBytes` can emit crisp PDF text alongside vector SVG shapes.
 */
export function extractSvgTextDescriptors(
  svgXml: string,
  boxWidthPt: number,
  boxHeightPt: number
): ISvgTextDrawDescriptor[] {
  if (!svgXml || boxWidthPt <= 0 || boxHeightPt <= 0) return [];
  const vbMatch = /viewBox\s*=\s*["']([^"']+)["']/i.exec(svgXml);
  let vbX = 0;
  let vbY = 0;
  let vbW = boxWidthPt;
  let vbH = boxHeightPt;
  if (vbMatch) {
    const nums = vbMatch[1].trim().split(/[\s,]+/).map(Number);
    if (nums.length >= 4 && nums[2] > 0 && nums[3] > 0) {
      vbX = nums[0];
      vbY = nums[1];
      vbW = nums[2];
      vbH = nums[3];
    }
  }

  const scale = Math.min(boxWidthPt / vbW, boxHeightPt / vbH);
  const offsetX = (boxWidthPt - vbW * scale) / 2 - vbX * scale;
  const offsetY = (boxHeightPt - vbH * scale) / 2 - vbY * scale;

  const out: ISvgTextDrawDescriptor[] = [];
  const textRe = /<text\b([^>]*)>([\s\S]*?)<\/text>/gi;
  let m: RegExpExecArray | null;
  while ((m = textRe.exec(svgXml)) !== null) {
    const attrStr = m[1] ?? '';
    const inner = unescapeXmlEntities((m[2] ?? '').replace(/<[^>]+>/g, '').trim());
    if (!inner) continue;

    const getAttr = (name: string): string | undefined => {
      const re = new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'i');
      const hit = re.exec(attrStr);
      return hit ? (hit[1] ?? hit[2]) : undefined;
    };

    const rawX = parseFloat(getAttr('x') ?? '0') || 0;
    const rawY = parseFloat(getAttr('y') ?? '0') || 0;
    const rawFs = parseFloat(getAttr('font-size') ?? '12') || 12;
    const anchor = (getAttr('text-anchor') ?? 'start').toLowerCase();
    const weight = (getAttr('font-weight') ?? 'normal').toLowerCase();
    const fill = getAttr('fill') ?? '#1B1C1F';

    const fontSizePt = Math.max(5, Math.round(rawFs * scale * 100) / 100);
    const xPt = offsetX + rawX * scale;
    const baselineYPt = offsetY + rawY * scale;
    const heightPt = Math.max(fontSizePt * 1.35, 8);
    const topPt = Math.max(0, baselineYPt - fontSizePt * 0.88);

    let align: 'left' | 'center' | 'right' = 'left';
    let leftPt = xPt;
    let widthPt = Math.max(24, boxWidthPt - xPt);

    if (anchor === 'middle') {
      align = 'center';
      widthPt = boxWidthPt;
      leftPt = 0;
    } else if (anchor === 'end') {
      align = 'right';
      widthPt = Math.max(24, xPt);
      leftPt = 0;
    }

    out.push({
      text: inner,
      leftPt,
      topPt,
      widthPt,
      heightPt,
      fontSizePt,
      bold: weight === 'bold' || Number(weight) >= 600,
      color: fill,
      align,
    });
  }

  return out;
}

/**
 * Builds a ready-to-insert vector `SVG` stamp element payload for `AddPdfElementCommand`.
 */
export function createPdfApprovalStampSvgElement(
  options: IBuildPdfApprovalStampOptions & { left?: number; top?: number; angle?: number }
): Partial<IPdfSvgElement> {
  const preset = getPdfStandardStampPreset(options.preset);
  const shape = options.shape ?? preset?.shape ?? 'rect';
  const hasMeta = Boolean((options.signer ?? '').trim() || (options.dateText ?? '').trim());
  const svgContent = buildPdfApprovalStampSvg(options);
  const width = shape === 'circle' ? 96 : 156;
  const height = shape === 'circle' ? 96 : hasMeta ? 62 : 48;
  const title = (options.title ?? preset?.title ?? '已批准').trim() || '已批准';

  return {
    type: PdfElementType.SVG,
    name: `审阅签章 · ${title}`,
    svgContent,
    opacity: 0.92,
    metadata: {
      stampPreset: options.preset ?? 'custom',
      stampShape: shape,
      stampSigner: options.signer,
      stampDateText: options.dateText,
    },
    transform: {
      left: options.left ?? 360,
      top: options.top ?? 64,
      width,
      height,
      angle: options.angle ?? -6,
    },
  };
}

/**
 * Builds a `PdfElementType.STAMP` element enriched with dynamic SVG stamp vector content.
 */
export function createPdfApprovalStampElement(
  options: IBuildPdfApprovalStampOptions & { left?: number; top?: number; angle?: number }
): Partial<IPdfStampElement> {
  const preset = getPdfStandardStampPreset(options.preset);
  const shape = options.shape ?? preset?.shape ?? 'rect';
  const title = (options.title ?? preset?.title ?? '已批准').trim() || '已批准';
  const subtitle = (options.subtitle ?? preset?.subtitle ?? '').trim();
  const color = sanitizeHexColor(options.color, preset?.color ?? '#DC2626');
  const hasMeta = Boolean((options.signer ?? '').trim() || (options.dateText ?? '').trim());
  const svgContent = buildPdfApprovalStampSvg(options);

  return {
    type: PdfElementType.STAMP,
    name: `审阅签章 · ${title}`,
    preset: options.preset,
    stampShape: shape,
    primaryText: title,
    secondaryText: subtitle || undefined,
    signer: options.signer?.trim() || undefined,
    dateText: options.dateText?.trim() || undefined,
    svgContent,
    color,
    opacity: 0.92,
    transform: {
      left: options.left ?? 360,
      top: options.top ?? 64,
      width: shape === 'circle' ? 96 : 156,
      height: shape === 'circle' ? 96 : hasMeta ? 62 : 48,
      angle: options.angle ?? -6,
    },
  };
}
