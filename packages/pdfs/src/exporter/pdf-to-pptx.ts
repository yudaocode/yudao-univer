import {
  type IPdfPageElement,
  type IPdfTableElement,
  type IPdfTextElement,
  type IPdfTextStyle,
  type IPdfUnitData,
  PdfElementType,
} from '../types/pdf-data';
import { formatPdfDateTimeValue, parsePdfColorWithAlpha } from '../utils/pdf-schema-enhancements';
import { formatPdfTableCell, resolveDynamicTableRawRows, resolveTemplateString } from './pdf-exporter';
import { importPdfBytesToUnit } from './pdf-importer';

/** 1 PostScript point (1/72 inch) = 12,700 English Metric Units (914,400 EMU / inch) */
export const PPTX_EMU_PER_PT = 12700;

export function ptToPptxEmu(pt: number): number {
  if (!Number.isFinite(pt)) return 0;
  return Math.max(0, Math.round(pt * PPTX_EMU_PER_PT));
}

const PPTX_CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  return table;
})();

function computeCrc32(data: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < data.length; i++) {
    crc = PPTX_CRC32_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function buildPptxZipArchive(entries: Array<{ path: string; data: Uint8Array }>): Uint8Array {
  const enc = new TextEncoder();
  const localParts: Uint8Array[] = [];
  const centralParts: Uint8Array[] = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBytes = enc.encode(entry.path);
    const data = entry.data;
    const crc = computeCrc32(data);

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true);
    lv.setUint16(8, 0, true);
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0x21, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, data.byteLength, true);
    lv.setUint32(22, data.byteLength, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0x21, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, data.byteLength, true);
    cv.setUint32(24, data.byteLength, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    centralHeader.set(nameBytes, 46);

    localParts.push(localHeader, data);
    centralParts.push(centralHeader);
    offset += localHeader.byteLength + data.byteLength;
  }

  const centralSize = centralParts.reduce((sum, part) => sum + part.byteLength, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const out = new Uint8Array(offset + centralSize + eocd.byteLength);
  let pos = 0;
  for (const part of localParts) {
    out.set(part, pos);
    pos += part.byteLength;
  }
  for (const part of centralParts) {
    out.set(part, pos);
    pos += part.byteLength;
  }
  out.set(eocd, pos);
  return out;
}

function escapeXml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function toRgbHex6(color?: string, fallback = '1B1C1F'): { hex6: string; alphaPct?: number } | null {
  if (!color || color === 'transparent' || color === 'none') return null;
  const parsed = parsePdfColorWithAlpha(color);
  if (!parsed || parsed.a <= 0) return null;
  const toHex2 = (v: number) =>
    Math.max(0, Math.min(255, Math.round(v * 255)))
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  const hex6 = `${toHex2(parsed.r)}${toHex2(parsed.g)}${toHex2(parsed.b)}`;
  const alphaPct = parsed.a < 0.999 ? Math.round(parsed.a * 100000) : undefined;
  return { hex6: hex6 || fallback, alphaPct };
}

function buildSolidFillXml(color?: string, extraOpacity = 1): string {
  const c = toRgbHex6(color);
  if (!c) return '<a:noFill/>';
  const baseAlpha = c.alphaPct !== undefined ? c.alphaPct / 100000 : 1;
  const effectiveAlpha = Math.max(0, Math.min(1, baseAlpha * extraOpacity));
  const alphaTag =
    effectiveAlpha < 0.999 ? `<a:alpha val="${Math.round(effectiveAlpha * 100000)}"/>` : '';
  return `<a:solidFill><a:srgbClr val="${c.hex6}">${alphaTag}</a:srgbClr></a:solidFill>`;
}

function buildLineXml(
  strokeColor?: string,
  strokeWidthPt = 1,
  options?: { dash?: boolean; startArrow?: boolean; endArrow?: boolean; opacity?: number }
): string {
  if (!strokeColor || strokeColor === 'none' || strokeWidthPt <= 0) {
    return '<a:ln><a:noFill/></a:ln>';
  }
  const c = toRgbHex6(strokeColor);
  if (!c) return '<a:ln><a:noFill/></a:ln>';
  const wEmu = Math.max(6350, ptToPptxEmu(strokeWidthPt));
  const baseAlpha = c.alphaPct !== undefined ? c.alphaPct / 100000 : 1;
  const effAlpha = Math.max(0, Math.min(1, baseAlpha * (options?.opacity ?? 1)));
  const alphaTag = effAlpha < 0.999 ? `<a:alpha val="${Math.round(effAlpha * 100000)}"/>` : '';
  const dashTag = options?.dash ? '<a:prstDash val="dash"/>' : '';
  const headTag = options?.startArrow ? '<a:headEnd type="triangle" w="med" len="med"/>' : '';
  const tailTag = options?.endArrow ? '<a:tailEnd type="triangle" w="med" len="med"/>' : '';
  return `<a:ln w="${wEmu}"><a:solidFill><a:srgbClr val="${c.hex6}">${alphaTag}</a:srgbClr></a:solidFill>${dashTag}${headTag}${tailTag}</a:ln>`;
}

function buildXfrmXml(
  tagPrefix: 'a' | 'p',
  leftPt: number,
  topPt: number,
  widthPt: number,
  heightPt: number,
  angleDeg?: number,
  flipX?: boolean,
  flipY?: boolean
): string {
  const x = ptToPptxEmu(leftPt);
  const y = ptToPptxEmu(topPt);
  const cx = Math.max(12700, ptToPptxEmu(widthPt));
  const cy = Math.max(12700, ptToPptxEmu(heightPt));
  const attrs: string[] = [];
  const normAngle = (((angleDeg ?? 0) % 360) + 360) % 360;
  if (normAngle > 0.01) {
    attrs.push(`rot="${Math.round(normAngle * 60000)}"`);
  }
  if (flipX) attrs.push('flipH="1"');
  if (flipY) attrs.push('flipV="1"');
  const attrSuffix = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
  return `<${tagPrefix}:xfrm${attrSuffix}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></${tagPrefix}:xfrm>`;
}

function decodeBase64ToBytes(b64: string): Uint8Array {
  const cleaned = b64.replace(/[\r\n\s]/g, '');
  if (typeof atob === 'function') {
    const bin = atob(cleaned);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) {
      out[i] = bin.charCodeAt(i);
    }
    return out;
  }
  const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  const lookup = new Uint8Array(256);
  for (let i = 0; i < chars.length; i++) lookup[chars.charCodeAt(i)] = i;
  const padLen = cleaned.endsWith('==') ? 2 : cleaned.endsWith('=') ? 1 : 0;
  const byteLen = Math.max(0, Math.floor((cleaned.length * 3) / 4) - padLen);
  const out = new Uint8Array(byteLen);
  let p = 0;
  for (let i = 0; i < cleaned.length; i += 4) {
    const e1 = lookup[cleaned.charCodeAt(i)];
    const e2 = lookup[cleaned.charCodeAt(i + 1)];
    const e3 = lookup[cleaned.charCodeAt(i + 2)];
    const e4 = lookup[cleaned.charCodeAt(i + 3)];
    const triple = (e1 << 18) | (e2 << 12) | (e3 << 6) | e4;
    if (p < byteLen) out[p++] = (triple >> 16) & 0xff;
    if (p < byteLen) out[p++] = (triple >> 8) & 0xff;
    if (p < byteLen) out[p++] = triple & 0xff;
  }
  return out;
}

function parseRasterImageDataUrl(
  dataUrl?: string
): { ext: 'png' | 'jpg'; bytes: Uint8Array } | null {
  if (!dataUrl || !dataUrl.startsWith('data:image/')) return null;
  const commaIdx = dataUrl.indexOf(',');
  if (commaIdx < 0) return null;
  const header = dataUrl.slice(0, commaIdx).toLowerCase();
  if (!header.includes(';base64')) return null;
  let ext: 'png' | 'jpg' | null = null;
  if (header.startsWith('data:image/png')) {
    ext = 'png';
  } else if (header.startsWith('data:image/jpeg') || header.startsWith('data:image/jpg')) {
    ext = 'jpg';
  }
  if (!ext) return null;
  const bytes = decodeBase64ToBytes(dataUrl.slice(commaIdx + 1));
  if (bytes.byteLength === 0) return null;
  return { ext, bytes };
}

function mapTextAlignToDrawingMl(align?: string): 'l' | 'ctr' | 'r' | 'just' {
  if (align === 'center') return 'ctr';
  if (align === 'right') return 'r';
  if (align === 'justify') return 'just';
  return 'l';
}

function mapVertAlignToDrawingMl(vAlign?: string): 't' | 'ctr' | 'b' {
  if (vAlign === 'top') return 't';
  if (vAlign === 'bottom') return 'b';
  return 'ctr';
}

function buildTextBoxShapeXml(params: {
  shapeId: number;
  name: string;
  leftPt: number;
  topPt: number;
  widthPt: number;
  heightPt: number;
  angleDeg?: number;
  flipX?: boolean;
  flipY?: boolean;
  text: string;
  style?: IPdfTextStyle;
  richSpans?: IPdfTextElement['richSpans'];
  noWrap?: boolean;
  opacity?: number;
}): string {
  const fsPt = Math.max(4, params.style?.fontSize ?? 12);
  const sz = Math.round(fsPt * 100);
  const isBold = params.style?.fontWeight === 'bold';
  const isItalic = Boolean(params.style?.italic);
  const isUnderline = Boolean(params.style?.underline);
  const textCol = toRgbHex6(params.style?.color, '1B1C1F')?.hex6 ?? '1B1C1F';
  const algn = mapTextAlignToDrawingMl(params.style?.textAlign);
  const anchor = mapVertAlignToDrawingMl(params.style?.verticalAlign);
  const padPt = params.style?.padding ?? (params.noWrap ? 0 : 4);
  const ins = ptToPptxEmu(padPt);

  const fillXml = params.style?.backgroundColor
    ? buildSolidFillXml(params.style.backgroundColor, params.opacity ?? 1)
    : '<a:noFill/>';
  const lineXml =
    params.style?.borderColor && (params.style?.borderWidth ?? 0) > 0
      ? buildLineXml(params.style.borderColor, params.style.borderWidth ?? 1, {
          opacity: params.opacity ?? 1,
        })
      : '';

  const buildRunPr = (opts: {
    szVal: number;
    bold: boolean;
    italic?: boolean;
    underline?: boolean;
    hex6: string;
  }) => {
    const attrs = [
      'lang="zh-CN"',
      'altLang="en-US"',
      `sz="${opts.szVal}"`,
      ...(opts.bold ? ['b="1"'] : []),
      ...(opts.italic ? ['i="1"'] : []),
      ...(opts.underline ? ['u="sng"'] : []),
      'dirty="0"',
    ].join(' ');
    return `<a:rPr ${attrs}><a:solidFill><a:srgbClr val="${opts.hex6}"/></a:solidFill></a:rPr>`;
  };

  let paragraphsXml = '';
  if (params.richSpans && params.richSpans.length > 0) {
    const runsXml = params.richSpans
      .map((sp) => {
        const spSz = Math.round(Math.max(4, sp.fontSize ?? fsPt) * 100);
        const spHex = toRgbHex6(sp.color, textCol)?.hex6 ?? textCol;
        const rPr = buildRunPr({
          szVal: spSz,
          bold: sp.bold ?? isBold,
          italic: sp.italic ?? isItalic,
          underline: sp.underline ?? isUnderline,
          hex6: spHex,
        });
        return `<a:r>${rPr}<a:t>${escapeXml(sp.text)}</a:t></a:r>`;
      })
      .join('');
    paragraphsXml = `<a:p><a:pPr algn="${algn}"/>${runsXml}<a:endParaRPr lang="zh-CN" sz="${sz}"/></a:p>`;
  } else {
    const lines = (params.text ?? '').replace(/\r\n?/g, '\n').split('\n');
    const rPr = buildRunPr({
      szVal: sz,
      bold: isBold,
      italic: isItalic,
      underline: isUnderline,
      hex6: textCol,
    });
    paragraphsXml = lines
      .map(
        (ln) =>
          `<a:p><a:pPr algn="${algn}"/>${
            ln.length > 0 ? `<a:r>${rPr}<a:t>${escapeXml(ln)}</a:t></a:r>` : ''
          }<a:endParaRPr lang="zh-CN" sz="${sz}"/></a:p>`
      )
      .join('');
  }

  return [
    '<p:sp>',
    `<p:nvSpPr><p:cNvPr id="${params.shapeId}" name="${escapeXml(params.name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>`,
    `<p:spPr>${buildXfrmXml(
      'a',
      params.leftPt,
      params.topPt,
      params.widthPt,
      params.heightPt,
      params.angleDeg,
      params.flipX,
      params.flipY
    )}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml}${lineXml}</p:spPr>`,
    `<p:txBody><a:bodyPr wrap="${params.noWrap ? 'none' : 'square'}" lIns="${ins}" tIns="${ins}" rIns="${ins}" bIns="${ins}" anchor="${anchor}"/><a:lstStyle/>${paragraphsXml}</p:txBody>`,
    '</p:sp>',
  ].join('');
}

function buildTableGraphicFrameXml(
  shapeId: number,
  el: IPdfTableElement,
  sampleData?: Record<string, unknown>
): string {
  const cols = el.columns?.length
    ? el.columns
    : [{ id: 'col-1', header: 'Column 1', field: 'col1', widthRatio: 1 }];
  const totalRatio = cols.reduce((sum, c) => sum + Math.max(0.1, c.widthRatio || 1), 0) || 1;
  const tableWidthEmu = Math.max(12700, ptToPptxEmu(el.transform.width));
  const colWidthsEmu = cols.map((c) =>
    Math.max(12700, Math.round((Math.max(0.1, c.widthRatio || 1) / totalRatio) * tableWidthEmu))
  );

  const showHead = el.showHead !== false;
  const headerH = ptToPptxEmu(el.headerHeight ?? 26);
  const rowH = ptToPptxEmu(el.rowHeight ?? 24);
  const rawRows = resolveDynamicTableRawRows(el, sampleData);
  const formattedRows = rawRows.map((r) => cols.map((col, ci) => formatPdfTableCell(r[ci], col)));

  const totalTableHeightEmu = Math.max(
    ptToPptxEmu(el.transform.height),
    (showHead ? headerH : 0) + Math.max(1, formattedRows.length) * rowH
  );

  const borderHex = toRgbHex6(el.borderColor ?? '#CBD5E1', 'CBD5E1')?.hex6 ?? 'CBD5E1';
  const borderWidthEmu = Math.max(6350, ptToPptxEmu(el.borderWidth ?? 0.75));
  const cellBordersXml = ['lnL', 'lnR', 'lnT', 'lnB']
    .map(
      (tag) =>
        `<a:${tag} w="${borderWidthEmu}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="${borderHex}"/></a:solidFill></a:${tag}>`
    )
    .join('');

  const buildCellXml = (
    text: string,
    opts: {
      fontSizePt: number;
      bold: boolean;
      textHex: string;
      bgColor?: string;
      align?: 'left' | 'center' | 'right';
    }
  ) => {
    const sz = Math.round(Math.max(4, opts.fontSizePt) * 100);
    const algn = mapTextAlignToDrawingMl(opts.align);
    const bgHex = toRgbHex6(opts.bgColor)?.hex6;
    const fillXml = bgHex
      ? `<a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill>`
      : '<a:noFill/>';
    const rPr = `<a:rPr lang="zh-CN" altLang="en-US" sz="${sz}"${
      opts.bold ? ' b="1"' : ''
    } dirty="0"><a:solidFill><a:srgbClr val="${opts.textHex}"/></a:solidFill></a:rPr>`;
    return [
      '<a:tc>',
      `<a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="${algn}"/>${
        text ? `<a:r>${rPr}<a:t>${escapeXml(text)}</a:t></a:r>` : ''
      }<a:endParaRPr lang="zh-CN" sz="${sz}"/></a:p></a:txBody>`,
      `<a:tcPr marL="45720" marR="45720" marT="22860" marB="22860" anchor="ctr">${cellBordersXml}${fillXml}</a:tcPr>`,
      '</a:tc>',
    ].join('');
  };

  const trXmlParts: string[] = [];
  if (showHead) {
    const headFs = el.headerStyle?.fontSize ?? 10;
    const headHex = toRgbHex6(el.headerStyle?.color, '1B1C1F')?.hex6 ?? '1B1C1F';
    const headBg = el.headerStyle?.backgroundColor ?? '#F1F5F9';
    const headCells = cols
      .map((col) =>
        buildCellXml(col.header ?? '', {
          fontSizePt: headFs,
          bold: (el.headerStyle?.fontWeight ?? 'bold') === 'bold',
          textHex: headHex,
          bgColor: headBg,
          align: col.align ?? 'left',
        })
      )
      .join('');
    trXmlParts.push(`<a:tr h="${headerH}">${headCells}</a:tr>`);
  }

  const bodyFs = el.bodyStyle?.fontSize ?? 10;
  const bodyHex = toRgbHex6(el.bodyStyle?.color, '334155')?.hex6 ?? '334155';
  const bodyBold = el.bodyStyle?.fontWeight === 'bold';
  const stripeBg = el.zebraStripeColor ?? el.stripedColor;

  const effectiveBodyRows = formattedRows.length > 0 ? formattedRows : [cols.map(() => '')];
  effectiveBodyRows.forEach((row, rIdx) => {
    const rowBg = rIdx % 2 === 1 && stripeBg ? stripeBg : el.bodyStyle?.backgroundColor;
    const cellsXml = cols
      .map((col, cIdx) =>
        buildCellXml(row[cIdx] ?? '', {
          fontSizePt: bodyFs,
          bold: bodyBold,
          textHex: bodyHex,
          bgColor: rowBg,
          align: col.align ?? 'left',
        })
      )
      .join('');
    trXmlParts.push(`<a:tr h="${rowH}">${cellsXml}</a:tr>`);
  });

  const gridColsXml = colWidthsEmu.map((w) => `<a:gridCol w="${w}"/>`).join('');

  return [
    '<p:graphicFrame>',
    `<p:nvGraphicFramePr><p:cNvPr id="${shapeId}" name="${escapeXml(el.name || 'Table')}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>`,
    `<p:xfrm><a:off x="${ptToPptxEmu(el.transform.left)}" y="${ptToPptxEmu(el.transform.top)}"/><a:ext cx="${tableWidthEmu}" cy="${totalTableHeightEmu}"/></p:xfrm>`,
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/table">',
    `<a:tbl><a:tblPr firstRow="${showHead ? 1 : 0}" bandRow="1"/><a:tblGrid>${gridColsXml}</a:tblGrid>${trXmlParts.join('')}</a:tbl>`,
    '</a:graphicData></a:graphic>',
    '</p:graphicFrame>',
  ].join('');
}

function buildPictureXml(params: {
  shapeId: number;
  name: string;
  rId: string;
  leftPt: number;
  topPt: number;
  widthPt: number;
  heightPt: number;
  angleDeg?: number;
  flipX?: boolean;
  flipY?: boolean;
}): string {
  return [
    '<p:pic>',
    `<p:nvPicPr><p:cNvPr id="${params.shapeId}" name="${escapeXml(params.name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="0"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>`,
    `<p:blipFill><a:blip r:embed="${params.rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>`,
    `<p:spPr>${buildXfrmXml(
      'a',
      params.leftPt,
      params.topPt,
      params.widthPt,
      params.heightPt,
      params.angleDeg,
      params.flipX,
      params.flipY
    )}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>`,
    '</p:pic>',
  ].join('');
}

function buildVectorGeomShapeXml(params: {
  shapeId: number;
  name: string;
  prst: 'rect' | 'roundRect' | 'ellipse' | 'line';
  leftPt: number;
  topPt: number;
  widthPt: number;
  heightPt: number;
  angleDeg?: number;
  flipX?: boolean;
  flipY?: boolean;
  fillColor?: string;
  strokeColor?: string;
  strokeWidthPt?: number;
  dash?: boolean;
  startArrow?: boolean;
  endArrow?: boolean;
  opacity?: number;
  labelText?: string;
  labelColor?: string;
}): string {
  const fillXml =
    params.prst === 'line'
      ? ''
      : buildSolidFillXml(params.fillColor, params.opacity ?? 1);
  const lineXml = buildLineXml(params.strokeColor, params.strokeWidthPt ?? 1, {
    dash: params.dash,
    startArrow: params.startArrow,
    endArrow: params.endArrow,
    opacity: params.opacity ?? 1,
  });
  const txBody = params.labelText
    ? `<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="zh-CN" sz="900" b="1"><a:solidFill><a:srgbClr val="${
        toRgbHex6(params.labelColor, 'FFFFFF')?.hex6 ?? 'FFFFFF'
      }"/></a:solidFill></a:rPr><a:t>${escapeXml(params.labelText)}</a:t></a:r></a:p></p:txBody>`
    : '';

  return [
    '<p:sp>',
    `<p:nvSpPr><p:cNvPr id="${params.shapeId}" name="${escapeXml(params.name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`,
    `<p:spPr>${buildXfrmXml(
      'a',
      params.leftPt,
      params.topPt,
      params.widthPt,
      params.heightPt,
      params.angleDeg,
      params.flipX,
      params.flipY
    )}<a:prstGeom prst="${params.prst}"><a:avLst/></a:prstGeom>${fillXml}${lineXml}</p:spPr>`,
    txBody,
    '</p:sp>',
  ].join('');
}

/**
 * Converts an `IPdfUnitData` snapshot into a valid, zero-dependency OpenXML `.pptx` PresentationML binary (`Uint8Array`).
 *
 * Maps each PDF page (`widthPt × heightPt` -> `1 pt = 12700 EMU` in `<p:sldSz>`) to `ppt/slides/slideN.xml`,
 * converting `TEXT` & `nativeTextSpans` into editable `<p:sp>` text boxes, `TABLE` elements into native `<p:graphicFrame><a:tbl>` tables,
 * `SHAPE` / `LINE` / `ELLIPSE` elements into native `<p:sp>` shapes, and `IMAGE` data URLs into `ppt/media/imageM.*` + `<p:pic>`.
 */
export function convertPdfUnitToPptxBytes(unitData: IPdfUnitData): Uint8Array {
  const enc = new TextEncoder();
  const rawPageOrder = unitData.document.pageOrder ?? [];
  const pageIds = rawPageOrder.length > 0 ? rawPageOrder : ['__empty_slide_1__'];
  const firstPage = rawPageOrder[0] ? unitData.document.pages[rawPageOrder[0]] : undefined;
  const presentationSize = firstPage?.pageSize ?? unitData.document.pageSize ?? {
    width: 595.28,
    height: 841.89,
  };

  // ECMA-376 requires sldSz cx/cy >= 914400 EMU (1 inch = 72pt) and <= 51206400 EMU (56 inches)
  const sldCxEmu = Math.min(51206400, Math.max(914400, ptToPptxEmu(presentationSize.width)));
  const sldCyEmu = Math.min(51206400, Math.max(914400, ptToPptxEmu(presentationSize.height)));

  const suppressedSet = new Set(unitData.editState.suppressedSourceIds ?? []);
  const layersById = new Map((unitData.layers ?? []).map((l) => [l.id, l]));
  const sampleData = unitData.metadata?.sampleData;
  const rawSpansByPage =
    unitData.metadata?.nativeTextSpansByPage ?? unitData.editState.nativeTextSpansByPage ?? {};

  const mediaFiles: Array<{ fileName: string; ext: 'png' | 'jpg'; bytes: Uint8Array }> = [];
  const mediaIndexBySrc = new Map<string, number>();

  const registerMediaDataUrl = (src?: string): { fileName: string; ext: 'png' | 'jpg' } | null => {
    if (!src) return null;
    const cachedIdx = mediaIndexBySrc.get(src);
    if (cachedIdx !== undefined) {
      const m = mediaFiles[cachedIdx];
      return { fileName: m.fileName, ext: m.ext };
    }
    const parsed = parseRasterImageDataUrl(src);
    if (!parsed) return null;
    const nextNumber = mediaFiles.length + 1;
    const fileName = `image${nextNumber}.${parsed.ext}`;
    mediaIndexBySrc.set(src, mediaFiles.length);
    mediaFiles.push({ fileName, ext: parsed.ext, bytes: parsed.bytes });
    return { fileName, ext: parsed.ext };
  };

  const slideXmlEntries: Array<{ slideXml: string; slideRelsXml: string }> = [];

  pageIds.forEach((pageId, pageIndex) => {
    const pageMeta = unitData.document.pages[pageId];
    const pageCtx = { pageNumber: pageIndex + 1, totalPages: pageIds.length };
    const shapeXmlParts: string[] = [];
    const slideMediaRels: Array<{ rId: string; target: string }> = [];
    let nextShapeId = 2;
    let nextRelId = 2; // rId1 is reserved for slideLayout1.xml

    // 1. Non-suppressed native text spans -> editable <p:sp> text boxes
    const spans = rawSpansByPage[pageId] ?? [];
    for (const sp of spans) {
      if (sp.suppressed || suppressedSet.has(sp.id) || !sp.text.trim()) continue;
      const fs = sp.fontSize || 11;
      shapeXmlParts.push(
        buildTextBoxShapeXml({
          shapeId: nextShapeId++,
          name: `NativeText ${sp.id}`,
          leftPt: sp.left,
          topPt: sp.top,
          widthPt: Math.max(12, sp.width),
          heightPt: Math.max(10, sp.height),
          text: sp.text,
          style: {
            fontSize: fs,
            fontWeight: fs >= 14 ? 'bold' : 'normal',
            color: '#1B1C1F',
            textAlign: 'left',
            verticalAlign: 'middle',
            padding: 0,
          },
          noWrap: true,
        })
      );
    }

    // 2. Page elements in z-order
    const elMap = unitData.editState.elementsByPage[pageId] ?? {};
    const elOrder = unitData.editState.elementOrderByPage[pageId] ?? Object.keys(elMap);

    for (const elId of elOrder) {
      const el: IPdfPageElement | undefined = elMap[elId];
      if (!el || el.hidden) continue;
      if (el.layerId) {
        const layer = layersById.get(el.layerId);
        if (layer && layer.visible === false && layer.printable === false) continue;
      }

      const tr = el.transform;
      const flipX = Boolean(tr.flipX ?? el.flipX);
      const flipY = Boolean(tr.flipY ?? el.flipY);

      if (el.type === PdfElementType.TEXT) {
        const resolvedText = resolveTemplateString(
          el.content ?? '',
          el.fieldKey || el.bindingField,
          sampleData,
          pageCtx
        );
        shapeXmlParts.push(
          buildTextBoxShapeXml({
            shapeId: nextShapeId++,
            name: el.name || `Text ${el.id}`,
            leftPt: tr.left,
            topPt: tr.top,
            widthPt: tr.width,
            heightPt: tr.height,
            angleDeg: tr.angle,
            flipX,
            flipY,
            text: resolvedText,
            style: el.style,
            richSpans: el.richSpans,
            opacity: el.opacity,
          })
        );
      } else if (el.type === PdfElementType.LIST) {
        const listLines = (el.items ?? []).map((item, idx) =>
          el.listType === 'ordered'
            ? `${(el.startNumber ?? 1) + idx}. ${item}`
            : el.listType === 'check'
              ? `[x] ${item}`
              : `• ${item}`
        );
        shapeXmlParts.push(
          buildTextBoxShapeXml({
            shapeId: nextShapeId++,
            name: el.name || `List ${el.id}`,
            leftPt: tr.left,
            topPt: tr.top,
            widthPt: tr.width,
            heightPt: tr.height,
            angleDeg: tr.angle,
            flipX,
            flipY,
            text: listLines.join('\n'),
            style: { verticalAlign: 'top', ...(el.style ?? {}) },
            opacity: el.opacity,
          })
        );
      } else if (el.type === PdfElementType.DATE_TIME) {
        const formattedDt = formatPdfDateTimeValue(el.value, el.format, el.dateKind, el.locale);
        shapeXmlParts.push(
          buildTextBoxShapeXml({
            shapeId: nextShapeId++,
            name: el.name || `DateTime ${el.id}`,
            leftPt: tr.left,
            topPt: tr.top,
            widthPt: tr.width,
            heightPt: tr.height,
            angleDeg: tr.angle,
            flipX,
            flipY,
            text: formattedDt || el.value || '',
            style: {
              fontSize: el.fontSize ?? el.style?.fontSize ?? 11,
              color: el.color ?? el.style?.color ?? '#1B1C1F',
              backgroundColor: el.backgroundColor ?? el.style?.backgroundColor,
              textAlign: el.align ?? el.style?.textAlign ?? 'left',
              verticalAlign: 'middle',
            },
            opacity: el.opacity,
          })
        );
      } else if (
        el.type === PdfElementType.CHECKBOX ||
        el.type === PdfElementType.RADIO_GROUP ||
        el.type === PdfElementType.SELECT
      ) {
        const widgetText =
          el.type === PdfElementType.CHECKBOX
            ? `${el.checked ? '[X]' : '[ ]'} ${el.label || ''}`.trim()
            : el.value || '';
        shapeXmlParts.push(
          buildTextBoxShapeXml({
            shapeId: nextShapeId++,
            name: el.name || `Form ${el.id}`,
            leftPt: tr.left,
            topPt: tr.top,
            widthPt: tr.width,
            heightPt: tr.height,
            angleDeg: tr.angle,
            text: widgetText,
            style: el.style ?? { fontSize: 10.5, color: '#1B1C1F' },
          })
        );
      } else if (el.type === PdfElementType.TABLE) {
        shapeXmlParts.push(buildTableGraphicFrameXml(nextShapeId++, el, sampleData));
      } else if (el.type === PdfElementType.SHAPE) {
        const prst: 'rect' | 'roundRect' | 'ellipse' | 'line' =
          el.shapeType === 'ellipse'
            ? 'ellipse'
            : el.shapeType === 'line'
              ? 'line'
              : (el.borderRadius ?? 0) > 0
                ? 'roundRect'
                : 'rect';
        shapeXmlParts.push(
          buildVectorGeomShapeXml({
            shapeId: nextShapeId++,
            name: el.name || `Shape ${el.id}`,
            prst,
            leftPt: tr.left,
            topPt: tr.top,
            widthPt: tr.width,
            heightPt: tr.height,
            angleDeg: tr.angle,
            flipX,
            flipY,
            fillColor: el.fillColor,
            strokeColor: el.strokeColor,
            strokeWidthPt: el.strokeWidth ?? 1,
            dash: Boolean(el.dashArray?.length),
            startArrow: el.startArrow,
            endArrow: el.endArrow,
            opacity: el.shapeType === 'highlight' ? (el.opacity ?? 0.38) : (el.opacity ?? 1),
          })
        );
      } else if (el.type === PdfElementType.LINE) {
        shapeXmlParts.push(
          buildVectorGeomShapeXml({
            shapeId: nextShapeId++,
            name: el.name || `Line ${el.id}`,
            prst: 'line',
            leftPt: tr.left,
            topPt: tr.top,
            widthPt: tr.width,
            heightPt: Math.max(1, tr.height),
            angleDeg: tr.angle,
            flipX,
            flipY,
            strokeColor: el.strokeColor ?? '#2563EB',
            strokeWidthPt: el.strokeWidth ?? 1.5,
            dash: Boolean(el.dashArray?.length),
            startArrow: el.startArrow,
            endArrow: el.endArrow,
            opacity: el.opacity ?? 1,
          })
        );
      } else if (el.type === PdfElementType.ELLIPSE) {
        shapeXmlParts.push(
          buildVectorGeomShapeXml({
            shapeId: nextShapeId++,
            name: el.name || `Ellipse ${el.id}`,
            prst: 'ellipse',
            leftPt: tr.left,
            topPt: tr.top,
            widthPt: tr.width,
            heightPt: tr.height,
            angleDeg: tr.angle,
            flipX,
            flipY,
            fillColor: el.fillColor,
            strokeColor: el.strokeColor ?? '#2563EB',
            strokeWidthPt: el.strokeWidth ?? 1.5,
            dash: Boolean(el.dashArray?.length),
            opacity: el.opacity ?? 1,
          })
        );
      } else if (el.type === PdfElementType.REDACTION) {
        shapeXmlParts.push(
          buildVectorGeomShapeXml({
            shapeId: nextShapeId++,
            name: el.name || `Redaction ${el.id}`,
            prst: 'rect',
            leftPt: tr.left,
            topPt: tr.top,
            widthPt: tr.width,
            heightPt: tr.height,
            fillColor: el.fillColor ?? '#000000',
            strokeColor: el.fillColor ?? '#000000',
            strokeWidthPt: 1,
            labelText: el.overlayLabel ?? '[CONFIDENTIAL]',
            labelColor: '#FFFFFF',
          })
        );
      } else if (el.type === PdfElementType.STAMP) {
        const stampLines = [
          el.primaryText,
          el.secondaryText,
          [el.signer, el.dateText].filter(Boolean).join(' · '),
        ].filter(Boolean);
        shapeXmlParts.push(
          buildTextBoxShapeXml({
            shapeId: nextShapeId++,
            name: el.name || `Stamp ${el.id}`,
            leftPt: tr.left,
            topPt: tr.top,
            widthPt: tr.width,
            heightPt: tr.height,
            angleDeg: tr.angle,
            text: stampLines.join('\n'),
            style: {
              fontSize: 10,
              fontWeight: 'bold',
              color: el.color ?? '#DC2626',
              borderColor: el.color ?? '#DC2626',
              borderWidth: 1.5,
              textAlign: 'center',
              verticalAlign: 'middle',
            },
            opacity: el.opacity ?? 0.9,
          })
        );
      } else if (el.type === PdfElementType.IMAGE || el.type === PdfElementType.SIGNATURE) {
        const rawSrc =
          el.type === PdfElementType.IMAGE
            ? el.src || (el.resourceId ? unitData.resourceBindings?.[el.resourceId]?.dataUri : undefined)
            : el.signatureDataUri;
        const registered = registerMediaDataUrl(rawSrc);
        if (registered) {
          const rId = `rId${nextRelId++}`;
          slideMediaRels.push({ rId, target: `../media/${registered.fileName}` });
          shapeXmlParts.push(
            buildPictureXml({
              shapeId: nextShapeId++,
              name: el.name || el.altText || `Picture ${el.id}`,
              rId,
              leftPt: tr.left,
              topPt: tr.top,
              widthPt: tr.width,
              heightPt: tr.height,
              angleDeg: tr.angle,
              flipX,
              flipY,
            })
          );
        } else if (el.type === PdfElementType.SIGNATURE && (el.signerName || el.label)) {
          shapeXmlParts.push(
            buildTextBoxShapeXml({
              shapeId: nextShapeId++,
              name: el.name || `Signature ${el.id}`,
              leftPt: tr.left,
              topPt: tr.top,
              widthPt: tr.width,
              heightPt: tr.height,
              text: el.signerName ? `Signed: ${el.signerName}` : (el.label ?? 'Signature'),
              style: { fontSize: 10, color: '#31363F', borderColor: '#7D8698', borderWidth: 1 },
            })
          );
        }
      }
    }

    const bgHex =
      pageMeta?.backgroundColor && pageMeta.backgroundColor.toLowerCase() !== '#ffffff'
        ? toRgbHex6(pageMeta.backgroundColor)?.hex6
        : undefined;
    const bgXml = bgHex
      ? `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`
      : '';

    const slideXml = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
      `<p:cSld>${bgXml}<p:spTree>`,
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>',
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>',
      shapeXmlParts.join(''),
      '</p:spTree></p:cSld>',
      '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>',
      '</p:sld>',
    ].join('');

    const slideRelsXml = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>',
      ...slideMediaRels.map(
        (rel) =>
          `<Relationship Id="${rel.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${rel.target}"/>`
      ),
      '</Relationships>',
    ].join('');

    slideXmlEntries.push({ slideXml, slideRelsXml });
  });

  const slideCount = slideXmlEntries.length;
  const sldIdListXml = slideXmlEntries
    .map((_, idx) => `<p:sldId id="${256 + idx}" r:id="rId${idx + 2}"/>`)
    .join('');

  const presentationXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">',
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>',
    `<p:sldIdLst>${sldIdListXml}</p:sldIdLst>`,
    `<p:sldSz cx="${sldCxEmu}" cy="${sldCyEmu}"/>`,
    '<p:notesSz cx="6858000" cy="9144000"/>',
    '<p:defaultTextStyle/>',
    '</p:presentation>',
  ].join('');

  const presRelNextBase = slideCount + 2;
  const presentationRelsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
    ...slideXmlEntries.map(
      (_, idx) =>
        `<Relationship Id="rId${idx + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${idx + 1}.xml"/>`
    ),
    `<Relationship Id="rId${presRelNextBase}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>`,
    `<Relationship Id="rId${presRelNextBase + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>`,
    `<Relationship Id="rId${presRelNextBase + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>`,
    `<Relationship Id="rId${presRelNextBase + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`,
    '</Relationships>',
  ].join('');

  const contentTypesXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    '<Default Extension="png" ContentType="image/png"/>',
    '<Default Extension="jpg" ContentType="image/jpeg"/>',
    '<Default Extension="jpeg" ContentType="image/jpeg"/>',
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
    '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
    '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>',
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ...slideXmlEntries.map(
      (_, idx) =>
        `<Override PartName="/ppt/slides/slide${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    ),
    '</Types>',
  ].join('');

  const rootRelsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>',
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>',
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>',
    '</Relationships>',
  ].join('');

  const slideMasterXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
    '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>',
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>',
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>',
    '</p:sldMaster>',
  ].join('');

  const slideMasterRelsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>',
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>',
    '</Relationships>',
  ].join('');

  const slideLayoutXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">',
    '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>',
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>',
    '</p:sldLayout>',
  ].join('');

  const slideLayoutRelsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>',
    '</Relationships>',
  ].join('');

  const themeXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Univer PDF Theme">',
    '<a:themeElements>',
    '<a:clrScheme name="Standard"><a:dk1><a:srgbClr val="1B1C1F"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="31363F"/></a:dk2><a:lt2><a:srgbClr val="F9FAFB"/></a:lt2><a:accent1><a:srgbClr val="2C53F1"/></a:accent1><a:accent2><a:srgbClr val="16A34A"/></a:accent2><a:accent3><a:srgbClr val="DC2626"/></a:accent3><a:accent4><a:srgbClr val="EA580C"/></a:accent4><a:accent5><a:srgbClr val="0D9488"/></a:accent5><a:accent6><a:srgbClr val="4F46E5"/></a:accent6><a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="4F46E5"/></a:folHlink></a:clrScheme>',
    '<a:fontScheme name="Standard"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="PingFang SC"/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="PingFang SC"/><a:cs typeface=""/></a:minorFont></a:fontScheme>',
    '<a:fmtScheme name="Standard"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>',
    '</a:themeElements>',
    '</a:theme>',
  ].join('');

  const presPropsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>';
  const viewPropsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>';
  const tableStylesXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>';

  const docTitle = escapeXml(unitData.name || 'Converted Presentation');
  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>${docTitle}</dc:title><dc:creator>Univer PDFs</dc:creator></cp:coreProperties>`;
  const appXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Univer PDFs</Application><Slides>${slideCount}</Slides></Properties>`;

  const entries: Array<{ path: string; data: Uint8Array }> = [
    { path: '[Content_Types].xml', data: enc.encode(contentTypesXml) },
    { path: '_rels/.rels', data: enc.encode(rootRelsXml) },
    { path: 'docProps/core.xml', data: enc.encode(coreXml) },
    { path: 'docProps/app.xml', data: enc.encode(appXml) },
    { path: 'ppt/presentation.xml', data: enc.encode(presentationXml) },
    { path: 'ppt/_rels/presentation.xml.rels', data: enc.encode(presentationRelsXml) },
    { path: 'ppt/presProps.xml', data: enc.encode(presPropsXml) },
    { path: 'ppt/viewProps.xml', data: enc.encode(viewPropsXml) },
    { path: 'ppt/tableStyles.xml', data: enc.encode(tableStylesXml) },
    { path: 'ppt/slideMasters/slideMaster1.xml', data: enc.encode(slideMasterXml) },
    { path: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: enc.encode(slideMasterRelsXml) },
    { path: 'ppt/slideLayouts/slideLayout1.xml', data: enc.encode(slideLayoutXml) },
    { path: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: enc.encode(slideLayoutRelsXml) },
    { path: 'ppt/theme/theme1.xml', data: enc.encode(themeXml) },
  ];

  slideXmlEntries.forEach((s, idx) => {
    entries.push({
      path: `ppt/slides/slide${idx + 1}.xml`,
      data: enc.encode(s.slideXml),
    });
    entries.push({
      path: `ppt/slides/_rels/slide${idx + 1}.xml.rels`,
      data: enc.encode(s.slideRelsXml),
    });
  });

  for (const media of mediaFiles) {
    entries.push({
      path: `ppt/media/${media.fileName}`,
      data: media.bytes,
    });
  }

  return buildPptxZipArchive(entries);
}

/**
 * Imports a raw PDF binary (`Uint8Array`, decrypting with `options.password` when encrypted)
 * via `importPdfBytesToUnit` and converts all pages into an editable OpenXML `.pptx` file.
 */
export async function convertPdfBytesToPptxBytes(
  pdfBytes: Uint8Array,
  options?: { password?: string }
): Promise<Uint8Array> {
  const unit = await importPdfBytesToUnit(pdfBytes, {
    password: options?.password,
  });
  return convertPdfUnitToPptxBytes(unit);
}
