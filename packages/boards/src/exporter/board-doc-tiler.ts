import { generateRandomId } from '@univerjs/core';
import { PDFArray, PDFDocument, PDFName, PDFRawStream } from 'pdf-lib';
import type {
  BoardShapeType,
  IBoardConnectorElement,
  IBoardElement,
  IBoardFrameElement,
  IBoardImageElement,
  IBoardShapeElement,
  IBoardTableElement,
  IBoardTextElement,
} from '../types/board-data';

export interface IImportDocTilerOptions {
  originX?: number;
  originY?: number;
  columns?: number;
  gapX?: number;
  gapY?: number;
  frameWidth?: number;
}

// ============================================================================
// BROWSER-SAFE PURE-TS BASE64, XML, AND PKZIP HELPERS
// ============================================================================

const BASE64_ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

function uint8ToBase64(bytes: Uint8Array): string {
  let out = '';
  const len = bytes.length;
  for (let i = 0; i < len; i += 3) {
    const b0 = bytes[i];
    const b1 = i + 1 < len ? bytes[i + 1] : 0;
    const b2 = i + 2 < len ? bytes[i + 2] : 0;
    const triplet = (b0 << 16) | (b1 << 8) | b2;
    out += BASE64_ALPHABET[(triplet >>> 18) & 0x3f];
    out += BASE64_ALPHABET[(triplet >>> 12) & 0x3f];
    out += i + 1 < len ? BASE64_ALPHABET[(triplet >>> 6) & 0x3f] : '=';
    out += i + 2 < len ? BASE64_ALPHABET[triplet & 0x3f] : '=';
  }
  return out;
}

function unescapeXml(raw: string): string {
  return raw
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, code) => String.fromCharCode(Number(code)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)))
    .replace(/&amp;/g, '&');
}

async function decompressBytesIfSupported(
  compressed: Uint8Array,
  format: 'deflate' | 'deflate-raw'
): Promise<Uint8Array | null> {
  const DecompCtor = (
    globalThis as unknown as {
      DecompressionStream?: new (fmt: string) => ReadableWritablePair<Uint8Array, Uint8Array>;
    }
  ).DecompressionStream;
  if (typeof DecompCtor !== 'function') {
    return null;
  }
  try {
    const copy = compressed.slice().buffer as ArrayBuffer;
    const stream = new Blob([copy]).stream().pipeThrough(new DecompCtor(format));
    const ab = await new Response(stream).arrayBuffer();
    return new Uint8Array(ab);
  } catch {
    return null;
  }
}

async function readZipArchiveEntries(zipBytes: Uint8Array): Promise<Map<string, Uint8Array>> {
  const entries = new Map<string, Uint8Array>();
  if (zipBytes.length < 22) return entries;

  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const decoder = new TextDecoder('utf-8', { fatal: false });

  // Locate End of Central Directory (PK\x05\x06 = 0x06054b50)
  let eocdOffset = -1;
  const minSearch = Math.max(0, zipBytes.length - 65557);
  for (let pos = zipBytes.length - 22; pos >= minSearch; pos -= 1) {
    if (view.getUint32(pos, true) === 0x06054b50) {
      eocdOffset = pos;
      break;
    }
  }

  if (eocdOffset >= 0) {
    const totalRecords = view.getUint16(eocdOffset + 10, true);
    const centralDirOffset = view.getUint32(eocdOffset + 16, true);
    let cursor = centralDirOffset;

    for (let i = 0; i < totalRecords && cursor + 46 <= zipBytes.length; i += 1) {
      if (view.getUint32(cursor, true) !== 0x02014b50) break;
      const compressionMethod = view.getUint16(cursor + 10, true);
      const compressedSize = view.getUint32(cursor + 20, true);
      const fileNameLen = view.getUint16(cursor + 28, true);
      const extraLen = view.getUint16(cursor + 30, true);
      const commentLen = view.getUint16(cursor + 32, true);
      const localHeaderOffset = view.getUint32(cursor + 42, true);

      const rawName = decoder.decode(zipBytes.subarray(cursor + 46, cursor + 46 + fileNameLen));
      const cleanName = rawName.replace(/^\/+/, '');
      cursor += 46 + fileNameLen + extraLen + commentLen;

      if (
        !cleanName ||
        cleanName.endsWith('/') ||
        localHeaderOffset + 30 > zipBytes.length ||
        view.getUint32(localHeaderOffset, true) !== 0x04034b50
      ) {
        continue;
      }

      const localNameLen = view.getUint16(localHeaderOffset + 26, true);
      const localExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
      if (dataStart + compressedSize > zipBytes.length) continue;

      const rawSlice = zipBytes.subarray(dataStart, dataStart + compressedSize);
      if (compressionMethod === 0) {
        entries.set(cleanName, rawSlice);
      } else if (compressionMethod === 8) {
        const inflated = await decompressBytesIfSupported(rawSlice, 'deflate-raw');
        if (inflated) {
          entries.set(cleanName, inflated);
        }
      }
    }
    return entries;
  }

  // Sequential local header fallback
  let offset = 0;
  while (offset + 30 <= zipBytes.length) {
    if (view.getUint32(offset, true) !== 0x04034b50) break;
    const method = view.getUint16(offset + 8, true);
    const compSize = view.getUint32(offset + 18, true);
    const nameLen = view.getUint16(offset + 26, true);
    const extraLen = view.getUint16(offset + 28, true);
    const name = decoder
      .decode(zipBytes.subarray(offset + 30, offset + 30 + nameLen))
      .replace(/^\/+/, '');
    const dataStart = offset + 30 + nameLen + extraLen;
    if (dataStart + compSize > zipBytes.length) break;
    const slice = zipBytes.subarray(dataStart, dataStart + compSize);
    if (name && !name.endsWith('/')) {
      if (method === 0) {
        entries.set(name, slice);
      } else if (method === 8) {
        const inflated = await decompressBytesIfSupported(slice, 'deflate-raw');
        if (inflated) entries.set(name, inflated);
      }
    }
    offset = dataStart + compSize;
  }

  return entries;
}

function findXmlBlocks(xml: string, tagName: string): string[] {
  const results: string[] = [];
  const openToken = `<${tagName}`;
  const closeToken = `</${tagName}>`;
  let searchFrom = 0;

  while (searchFrom < xml.length) {
    const idx = xml.indexOf(openToken, searchFrom);
    if (idx === -1) break;
    const nextCh = xml[idx + openToken.length];
    const isTagBoundary =
      nextCh === '>' ||
      nextCh === '/' ||
      nextCh === ' ' ||
      nextCh === '\t' ||
      nextCh === '\r' ||
      nextCh === '\n';
    if (!isTagBoundary) {
      searchFrom = idx + openToken.length;
      continue;
    }

    const openTagEnd = xml.indexOf('>', idx + openToken.length);
    if (openTagEnd === -1) break;
    if (xml[openTagEnd - 1] === '/') {
      results.push(xml.slice(idx, openTagEnd + 1));
      searchFrom = openTagEnd + 1;
      continue;
    }

    let depth = 1;
    let cursor = openTagEnd + 1;
    while (depth > 0 && cursor < xml.length) {
      const nextOpen = xml.indexOf(openToken, cursor);
      const nextClose = xml.indexOf(closeToken, cursor);
      if (nextClose === -1) {
        cursor = xml.length;
        break;
      }
      if (nextOpen !== -1 && nextOpen < nextClose) {
        const ch = xml[nextOpen + openToken.length];
        if (
          ch === '>' ||
          ch === '/' ||
          ch === ' ' ||
          ch === '\t' ||
          ch === '\r' ||
          ch === '\n'
        ) {
          const subEnd = xml.indexOf('>', nextOpen + openToken.length);
          if (subEnd !== -1 && xml[subEnd - 1] !== '/') {
            depth += 1;
          }
          cursor = subEnd !== -1 ? subEnd + 1 : nextOpen + openToken.length;
          continue;
        }
        cursor = nextOpen + openToken.length;
        continue;
      }
      depth -= 1;
      cursor = nextClose + closeToken.length;
    }
    results.push(xml.slice(idx, cursor));
    searchFrom = cursor;
  }

  return results;
}

function resolveOpcPath(baseDir: string, target: string): string {
  const clean = target.trim();
  if (clean.startsWith('/')) {
    return clean.replace(/^\/+/, '');
  }
  const parts = [...baseDir.split('/').filter(Boolean), ...clean.split('/').filter(Boolean)];
  const stack: string[] = [];
  for (const seg of parts) {
    if (seg === '.') continue;
    if (seg === '..') {
      stack.pop();
    } else {
      stack.push(seg);
    }
  }
  return stack.join('/');
}

function parseRelationshipsMap(relsXml: string, baseDir: string): Map<string, string> {
  const map = new Map<string, string>();
  const relRegex = /<Relationship\b[^>]*>/g;
  let match: RegExpExecArray | null;
  while ((match = relRegex.exec(relsXml)) !== null) {
    const tag = match[0];
    const idMatch = /\bId="([^"]+)"/.exec(tag);
    const targetMatch = /\bTarget="([^"]+)"/.exec(tag);
    if (idMatch && targetMatch) {
      map.set(idMatch[1], resolveOpcPath(baseDir, targetMatch[1]));
    }
  }
  return map;
}

function mapPresetGeomToBoardShape(prst: string | undefined): BoardShapeType {
  switch (prst) {
    case 'roundRect':
    case 'foldedCorner':
      return 'roundRect';
    case 'ellipse':
      return 'ellipse';
    case 'diamond':
    case 'flowChartDecision':
      return 'diamond';
    case 'parallelogram':
    case 'flowChartInputOutput':
      return 'parallelogram';
    case 'can':
    case 'flowChartMagneticDisk':
      return 'cylinder';
    case 'hexagon':
    case 'flowChartPreparation':
      return 'hexagon';
    case 'cloud':
      return 'cloud';
    case 'flowChartDocument':
      return 'document';
    case 'wedgeRectCallout':
    case 'wedgeRoundRectCallout':
      return 'callout';
    default:
      return 'rect';
  }
}

interface IXfrmBox {
  xEmu: number;
  yEmu: number;
  cxEmu: number;
  cyEmu: number;
  flipH: boolean;
  flipV: boolean;
}

function extractXfrmBox(xmlBlock: string): IXfrmBox | null {
  const xfrmMatch = /<(?:a|p):xfrm\b([^>]*)>([\s\S]*?)<\/(?:a|p):xfrm>/.exec(xmlBlock);
  if (!xfrmMatch) return null;
  const attrs = xfrmMatch[1] ?? '';
  const inner = xfrmMatch[2] ?? '';
  const offMatch = /<a:off\b[^>]*\bx="(-?\d+)"[^>]*\by="(-?\d+)"/.exec(inner);
  const extMatch = /<a:ext\b[^>]*\bcx="(-?\d+)"[^>]*\bcy="(-?\d+)"/.exec(inner);
  if (!offMatch || !extMatch) return null;
  return {
    xEmu: Number(offMatch[1]),
    yEmu: Number(offMatch[2]),
    cxEmu: Math.max(0, Number(extMatch[1])),
    cyEmu: Math.max(0, Number(extMatch[2])),
    flipH: /\bflipH="1"|\bflipH="true"/.test(attrs),
    flipV: /\bflipV="1"|\bflipV="true"/.test(attrs),
  };
}

function extractParagraphText(xmlBlock: string): string {
  const paragraphs = findXmlBlocks(xmlBlock, 'a:p');
  if (paragraphs.length === 0) {
    const runs: string[] = [];
    const tRegex = /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g;
    let m: RegExpExecArray | null;
    while ((m = tRegex.exec(xmlBlock)) !== null) {
      runs.push(unescapeXml(m[1]));
    }
    return runs.join('').trim();
  }

  const lines: string[] = [];
  for (const pXml of paragraphs) {
    const runs: string[] = [];
    const tRegex = /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g;
    let m: RegExpExecArray | null;
    while ((m = tRegex.exec(pXml)) !== null) {
      runs.push(unescapeXml(m[1]));
    }
    lines.push(runs.join(''));
  }
  return lines.join('\n').trim();
}

function resolveMediaMimeType(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  return 'image/png';
}

// ============================================================================
// 1. PURE-TS OPENXML .PPTX MULTI-SLIDE TILER
// ============================================================================

/**
 * Pure-TS ZIP/XML `.pptx` reader extracting `ppt/presentation.xml` + `ppt/slides/slide*.xml`
 * (`<p:sp>` text/shapes, `<a:tbl>` tables, `<p:pic>` media images, `<p:cxnSp>` connectors)
 * and tiling each slide into an ordered `IBoardFrameElement` grid on the infinite canvas.
 */
export async function importPptxBytesToBoardElements(
  pptxBytes: Uint8Array,
  options?: IImportDocTilerOptions
): Promise<IBoardElement[]> {
  const zipEntries = await readZipArchiveEntries(pptxBytes);
  if (zipEntries.size === 0) return [];

  const decoder = new TextDecoder('utf-8', { fatal: false });
  const getTextEntry = (name: string): string | undefined => {
    const bytes = zipEntries.get(name);
    return bytes ? decoder.decode(bytes) : undefined;
  };

  let slideWidthEmu = 12192000;
  let slideHeightEmu = 6858000;
  const orderedSlidePaths: string[] = [];

  const presXml = getTextEntry('ppt/presentation.xml');
  const presRelsXml = getTextEntry('ppt/_rels/presentation.xml.rels');

  if (presXml) {
    const szMatch = /<p:sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(presXml);
    if (szMatch) {
      slideWidthEmu = Math.max(914400, Number(szMatch[1]));
      slideHeightEmu = Math.max(914400, Number(szMatch[2]));
    }
    if (presRelsXml) {
      const presRels = parseRelationshipsMap(presRelsXml, 'ppt');
      const sldIdRegex = /<p:sldId\b[^>]*\br:id="([^"]+)"/g;
      let sldMatch: RegExpExecArray | null;
      while ((sldMatch = sldIdRegex.exec(presXml)) !== null) {
        const targetPath = presRels.get(sldMatch[1]);
        if (targetPath && zipEntries.has(targetPath)) {
          orderedSlidePaths.push(targetPath);
        }
      }
    }
  }

  if (orderedSlidePaths.length === 0) {
    const fallbackSlides = Array.from(zipEntries.keys())
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
      .sort((a, b) => {
        const na = Number(/slide(\d+)\.xml/i.exec(a)?.[1] ?? 0);
        const nb = Number(/slide(\d+)\.xml/i.exec(b)?.[1] ?? 0);
        return na - nb;
      });
    orderedSlidePaths.push(...fallbackSlides);
  }

  if (orderedSlidePaths.length === 0) return [];

  const originX = options?.originX ?? 80;
  const originY = options?.originY ?? 80;
  const columns = Math.max(1, options?.columns ?? (orderedSlidePaths.length <= 2 ? orderedSlidePaths.length : 2));
  const gapX = options?.gapX ?? 64;
  const gapY = options?.gapY ?? 64;
  const frameW = options?.frameWidth ?? 780;
  const headerH = 44;
  const pad = 20;
  const innerW = frameW - pad * 2;
  const innerH = Math.max(240, Math.round(innerW * (slideHeightEmu / slideWidthEmu)));
  const frameH = headerH + innerH + pad;

  const frames: IBoardFrameElement[] = [];
  const childElements: IBoardElement[] = [];

  orderedSlidePaths.forEach((slidePath, slideIdx) => {
    const slideXml = getTextEntry(slidePath);
    if (!slideXml) return;

    const slideFileName = slidePath.split('/').pop() ?? `slide${slideIdx + 1}.xml`;
    const slideDir = slidePath.slice(0, Math.max(0, slidePath.lastIndexOf('/')));
    const slideRelsPath = `${slideDir}/_rels/${slideFileName}.rels`;
    const slideRels = zipEntries.has(slideRelsPath)
      ? parseRelationshipsMap(getTextEntry(slideRelsPath) ?? '', slideDir)
      : new Map<string, string>();

    const col = slideIdx % columns;
    const row = Math.floor(slideIdx / columns);
    const fx = originX + col * (frameW + gapX);
    const fy = originY + row * (frameH + gapY);
    const frameId = `frame-pptx-${slideIdx + 1}-${generateRandomId(5)}`;

    const toBoardX = (xEmu: number) =>
      Math.round(fx + pad + (Math.max(0, xEmu) / slideWidthEmu) * innerW);
    const toBoardY = (yEmu: number) =>
      Math.round(fy + headerH + (Math.max(0, yEmu) / slideHeightEmu) * innerH);
    const toBoardW = (wEmu: number) =>
      Math.max(32, Math.round((Math.max(12700, wEmu) / slideWidthEmu) * innerW));
    const toBoardH = (hEmu: number) =>
      Math.max(24, Math.round((Math.max(12700, hEmu) / slideHeightEmu) * innerH));

    let slideTitle = '';
    const slideChildren: IBoardElement[] = [];

    // 1. Extract <p:sp> shapes & text boxes
    const spBlocks = findXmlBlocks(slideXml, 'p:sp');
    spBlocks.forEach((spXml, spIdx) => {
      const cNvPrMatch = /<p:cNvPr\b[^>]*\bname="([^"]*)"/.exec(spXml);
      const spName = cNvPrMatch ? unescapeXml(cNvPrMatch[1]) : '';
      const isTitlePlaceholder = /<p:ph\b[^>]*\btype="(?:title|ctrTitle)"/.test(spXml);
      const text = extractParagraphText(spXml);

      if (spName === 'Slide Frame Title' && text) {
        slideTitle = text;
        return;
      }
      if (!slideTitle && isTitlePlaceholder && text) {
        slideTitle = text;
      }

      const xfrm = extractXfrmBox(spXml);
      const bx = xfrm ? toBoardX(xfrm.xEmu) : fx + pad + (spIdx % 3) * 180;
      const by = xfrm ? toBoardY(xfrm.yEmu) : fy + headerH + 24 + Math.floor(spIdx / 3) * 80;
      const bw = xfrm ? toBoardW(xfrm.cxEmu) : 160;
      const bh = xfrm ? toBoardH(xfrm.cyEmu) : 56;

      const spPrBlock = findXmlBlocks(spXml, 'p:spPr')[0] ?? '';
      const lnBlock = findXmlBlocks(spPrBlock, 'a:ln')[0] ?? '';
      const spPrWithoutLn = lnBlock ? spPrBlock.replace(lnBlock, '') : spPrBlock;

      const hasNoFill = /<a:noFill\s*\/>/.test(spPrWithoutLn);
      const fillClrMatch = /<a:srgbClr\b[^>]*\bval="([0-9a-fA-F]{6})"/.exec(spPrWithoutLn);
      const lnNoFill = !lnBlock || /<a:noFill\s*\/>/.test(lnBlock);
      const strokeClrMatch = /<a:srgbClr\b[^>]*\bval="([0-9a-fA-F]{6})"/.exec(lnBlock);
      const isTxBox = /<p:cNvSpPr\b[^>]*\btxBox="1"/.test(spXml);

      const txBodyBlock = findXmlBlocks(spXml, 'p:txBody')[0] ?? '';
      const textClrMatch = /<a:srgbClr\b[^>]*\bval="([0-9a-fA-F]{6})"/.exec(txBodyBlock);
      const szMatch = /\bsz="(\d+)"/.exec(txBodyBlock);
      const fontSize = szMatch
        ? Math.max(10, Math.min(28, Math.round(Number(szMatch[1]) / 100)))
        : 13;
      const isBold = /\bb="1"|\bb="true"/.test(txBodyBlock);
      const algnMatch = /\balgn="(l|ctr|r)"/.exec(txBodyBlock);
      const align: 'left' | 'center' | 'right' =
        algnMatch?.[1] === 'ctr' ? 'center' : algnMatch?.[1] === 'r' ? 'right' : 'left';

      if ((hasNoFill || (!fillClrMatch && isTxBox)) && (lnNoFill || !strokeClrMatch)) {
        if (!text) return;
        const textEl: IBoardTextElement = {
          id: `pptx-text-${slideIdx + 1}-${spIdx + 1}-${generateRandomId(4)}`,
          type: 'text',
          text,
          fontSize,
          fontWeight: isBold ? 'bold' : 'normal',
          color: textClrMatch ? `#${textClrMatch[1].toUpperCase()}` : '#0F172A',
          align,
          x: bx,
          y: by,
          width: bw,
          height: bh,
          frameId,
        };
        slideChildren.push(textEl);
        return;
      }

      const prstMatch = /<a:prstGeom\b[^>]*\bprst="([^"]+)"/.exec(spPrBlock);
      const shapeType = mapPresetGeomToBoardShape(prstMatch?.[1]);
      const lnWMatch = /<a:ln\b[^>]*\bw="(\d+)"/.exec(lnBlock);
      const strokeWidth = lnWMatch
        ? Math.max(1, Math.min(6, Math.round(Number(lnWMatch[1]) / 12700)))
        : 1.5;
      const dashed = /<a:prstDash\b[^>]*\bval="(?:dash|sysDash|lgDash)"/.test(lnBlock);

      const shapeEl: IBoardShapeElement = {
        id: `pptx-shape-${slideIdx + 1}-${spIdx + 1}-${generateRandomId(4)}`,
        type: 'shape',
        shapeType,
        text: text || spName || '',
        fill: fillClrMatch ? `#${fillClrMatch[1].toUpperCase()}` : '#EFF6FF',
        stroke: strokeClrMatch ? `#${strokeClrMatch[1].toUpperCase()}` : '#2563EB',
        strokeWidth,
        textColor: textClrMatch ? `#${textClrMatch[1].toUpperCase()}` : '#1E293B',
        ...(dashed ? { dashed: true } : {}),
        fontSize,
        x: bx,
        y: by,
        width: bw,
        height: bh,
        frameId,
      };
      slideChildren.push(shapeEl);
    });

    // 2. Extract <a:tbl> tables inside <p:graphicFrame>
    const graphicFrames = findXmlBlocks(slideXml, 'p:graphicFrame');
    graphicFrames.forEach((gfXml, gfIdx) => {
      const tblBlock = findXmlBlocks(gfXml, 'a:tbl')[0];
      if (!tblBlock) return;
      const trBlocks = findXmlBlocks(tblBlock, 'a:tr');
      const parsedRows = trBlocks.map((trXml) =>
        findXmlBlocks(trXml, 'a:tc').map((tcXml) => extractParagraphText(tcXml))
      );
      if (parsedRows.length === 0) return;

      const xfrm = extractXfrmBox(gfXml);
      const cNvPrMatch = /<p:cNvPr\b[^>]*\bname="([^"]*)"/.exec(gfXml);
      const tblTitle = cNvPrMatch ? unescapeXml(cNvPrMatch[1]) : undefined;
      const headers = parsedRows[0];
      const rows = parsedRows.slice(1);

      const tableEl: IBoardTableElement = {
        id: `pptx-table-${slideIdx + 1}-${gfIdx + 1}-${generateRandomId(4)}`,
        type: 'table',
        ...(tblTitle ? { title: tblTitle } : {}),
        headers: headers.length > 0 ? headers : ['列 1'],
        rows,
        headerFill: '#EFF6FF',
        borderColor: '#CBD5E1',
        x: xfrm ? toBoardX(xfrm.xEmu) : fx + pad + 24,
        y: xfrm ? toBoardY(xfrm.yEmu) : fy + headerH + 40,
        width: xfrm ? toBoardW(xfrm.cxEmu) : 360,
        height: xfrm ? toBoardH(xfrm.cyEmu) : 160,
        frameId,
      };
      slideChildren.push(tableEl);
    });

    // 3. Extract <p:pic> media images
    const picBlocks = findXmlBlocks(slideXml, 'p:pic');
    picBlocks.forEach((picXml, picIdx) => {
      const embedMatch = /<a:blip\b[^>]*\br:embed="([^"]+)"/.exec(picXml);
      const mediaPath = embedMatch ? slideRels.get(embedMatch[1]) : undefined;
      const mediaBytes = mediaPath ? zipEntries.get(mediaPath) : undefined;

      let srcDataUrl =
        'data:image/svg+xml;utf8,<svg xmlns="http://www.w3.org/2000/svg" width="240" height="160" viewBox="0 0 240 160"><rect width="240" height="160" rx="10" fill="%23EFF6FF"/><text x="120" y="86" text-anchor="middle" font-size="13" fill="%231D4ED8">PPTX Media</text></svg>';
      if (mediaPath && mediaBytes && mediaBytes.length > 0) {
        const mime = resolveMediaMimeType(mediaPath);
        srcDataUrl = `data:${mime};base64,${uint8ToBase64(mediaBytes)}`;
      }

      const xfrm = extractXfrmBox(picXml);
      const cNvPrMatch = /<p:cNvPr\b[^>]*\b(?:descr|name)="([^"]*)"/.exec(picXml);
      const caption = cNvPrMatch ? unescapeXml(cNvPrMatch[1]) : mediaPath?.split('/').pop();

      const imageEl: IBoardImageElement = {
        id: `pptx-image-${slideIdx + 1}-${picIdx + 1}-${generateRandomId(4)}`,
        type: 'image',
        src: srcDataUrl,
        ...(caption ? { caption } : {}),
        fit: 'contain',
        x: xfrm ? toBoardX(xfrm.xEmu) : fx + pad + 40,
        y: xfrm ? toBoardY(xfrm.yEmu) : fy + headerH + 40,
        width: xfrm ? toBoardW(xfrm.cxEmu) : 240,
        height: xfrm ? toBoardH(xfrm.cyEmu) : 160,
        frameId,
      };
      slideChildren.push(imageEl);
    });

    // 4. Extract <p:cxnSp> connectors
    const cxnBlocks = findXmlBlocks(slideXml, 'p:cxnSp');
    cxnBlocks.forEach((cxnXml, cxnIdx) => {
      const xfrm = extractXfrmBox(cxnXml);
      if (!xfrm) return;
      const xLeft = toBoardX(xfrm.xEmu);
      const yTop = toBoardY(xfrm.yEmu);
      const w = Math.max(4, Math.round((xfrm.cxEmu / slideWidthEmu) * innerW));
      const h = Math.max(4, Math.round((xfrm.cyEmu / slideHeightEmu) * innerH));

      const x1 = xfrm.flipH ? xLeft + w : xLeft;
      const x2 = xfrm.flipH ? xLeft : xLeft + w;
      const y1 = xfrm.flipV ? yTop + h : yTop;
      const y2 = xfrm.flipV ? yTop : yTop + h;

      const lnBlock = findXmlBlocks(cxnXml, 'a:ln')[0] ?? '';
      const strokeMatch = /<a:srgbClr\b[^>]*\bval="([0-9a-fA-F]{6})"/.exec(lnBlock);
      const dashed = /<a:prstDash\b[^>]*\bval="(?:dash|sysDash|lgDash)"/.test(lnBlock);
      const hasStart = /<a:headEnd\b[^>]*\btype="(?!none)[^"]+"/.test(lnBlock);
      const hasEnd = /<a:tailEnd\b[^>]*\btype="(?!none)[^"]+"/.test(lnBlock);
      const isStraight = /<a:prstGeom\b[^>]*\bprst="straightConnector1"/.test(cxnXml);

      const connEl: IBoardConnectorElement = {
        id: `pptx-conn-${slideIdx + 1}-${cxnIdx + 1}-${generateRandomId(4)}`,
        type: 'connector',
        routeType: isStraight ? 'straight' : 'orthogonal',
        from: { x: x1, y: y1 },
        to: { x: x2, y: y2 },
        stroke: strokeMatch ? `#${strokeMatch[1].toUpperCase()}` : '#475569',
        strokeWidth: 2,
        dashed,
        startMarker: hasStart ? 'arrow' : 'none',
        endMarker: hasEnd ? 'arrow' : 'none',
        x: Math.min(x1, x2),
        y: Math.min(y1, y2),
        width: Math.max(8, Math.abs(x2 - x1)),
        height: Math.max(8, Math.abs(y2 - y1)),
        frameId,
      };
      slideChildren.push(connEl);
    });

    if (!slideTitle) {
      const firstTextChild = slideChildren.find(
        (c): c is IBoardShapeElement | IBoardTextElement =>
          (c.type === 'shape' || c.type === 'text') && Boolean(c.text.trim())
      );
      slideTitle = firstTextChild
        ? firstTextChild.text.split(/\r?\n/)[0].slice(0, 36)
        : `幻灯片 ${slideIdx + 1}`;
    }

    const strippedTitle = slideTitle.replace(/^\d+\s*[·.-]\s*/, '').trim() || `幻灯片 ${slideIdx + 1}`;
    const numPrefix = String(slideIdx + 1).padStart(2, '0');

    frames.push({
      id: frameId,
      type: 'frame',
      title: `${numPrefix} · ${strippedTitle}`,
      x: fx,
      y: fy,
      width: frameW,
      height: frameH,
      backgroundColor: '#FFFFFF',
      borderColor: '#93C5FD',
      metadata: {
        importedFrom: 'pptx',
        slideIndex: slideIdx + 1,
      },
    });
    childElements.push(...slideChildren);
  });

  return [...frames, ...childElements];
}

// ============================================================================
// 2. PDF MULTI-PAGE INSPECTOR & CANVAS FRAME TILER (VIA PDF-LIB)
// ============================================================================

function decodePdfLiteralString(raw: string): string {
  let out = '';
  for (let i = 0; i < raw.length; i += 1) {
    const ch = raw[i];
    if (ch !== '\\') {
      out += ch;
      continue;
    }
    i += 1;
    if (i >= raw.length) break;
    const next = raw[i];
    if (next === 'n') out += '\n';
    else if (next === 'r') out += '\r';
    else if (next === 't') out += '\t';
    else if (next >= '0' && next <= '7') {
      let oct = next;
      if (i + 1 < raw.length && raw[i + 1] >= '0' && raw[i + 1] <= '7') {
        oct += raw[++i];
        if (i + 1 < raw.length && raw[i + 1] >= '0' && raw[i + 1] <= '7') {
          oct += raw[++i];
        }
      }
      out += String.fromCharCode(parseInt(oct, 8));
    } else {
      out += next;
    }
  }
  return out;
}

function decodePdfHexString(hexRaw: string): string {
  const clean = hexRaw.replace(/\s+/g, '');
  if (clean.length === 0) return '';
  const padded = clean.length % 2 === 1 ? `${clean}0` : clean;
  // Detect UTF-16BE BOM FEFF
  if (padded.length >= 4 && padded.slice(0, 4).toUpperCase() === 'FEFF') {
    let text = '';
    for (let i = 4; i + 3 < padded.length; i += 4) {
      const code = parseInt(padded.slice(i, i + 4), 16);
      if (code >= 0x20) text += String.fromCharCode(code);
    }
    return text;
  }
  let text = '';
  for (let i = 0; i + 1 < padded.length; i += 2) {
    const byte = parseInt(padded.slice(i, i + 2), 16);
    if (byte >= 0x20 && byte <= 0x7e) {
      text += String.fromCharCode(byte);
    } else if (byte >= 0xa0 && byte <= 0xff) {
      text += String.fromCharCode(byte);
    }
  }
  return text;
}

function parsePdfContentStreamText(streamText: string): string[] {
  const lines: string[] = [];
  const btRegex = /\bBT\b([\s\S]*?)\bET\b/g;
  const targetChunks: string[] = [];
  let btMatch: RegExpExecArray | null;
  while ((btMatch = btRegex.exec(streamText)) !== null) {
    targetChunks.push(btMatch[1]);
  }
  if (targetChunks.length === 0) {
    targetChunks.push(streamText);
  }

  for (const chunk of targetChunks) {
    // Match (...) Tj, <HEX> Tj, and [...] TJ
    const opRegex =
      /\(((?:\\.|[^\\()])*)\)\s*Tj|<([0-9a-fA-F\s]+)>\s*Tj|\[((?:[\s\S]*?))\]\s*TJ/g;
    let m: RegExpExecArray | null;
    while ((m = opRegex.exec(chunk)) !== null) {
      let extracted = '';
      if (m[1] !== undefined) {
        extracted = decodePdfLiteralString(m[1]);
      } else if (m[2] !== undefined) {
        extracted = decodePdfHexString(m[2]);
      } else if (m[3] !== undefined) {
        const arrBody = m[3];
        const parts: string[] = [];
        const subRegex = /\(((?:\\.|[^\\()])*)\)|<([0-9a-fA-F\s]+)>/g;
        let sm: RegExpExecArray | null;
        while ((sm = subRegex.exec(arrBody)) !== null) {
          if (sm[1] !== undefined) parts.push(decodePdfLiteralString(sm[1]));
          else if (sm[2] !== undefined) parts.push(decodePdfHexString(sm[2]));
        }
        extracted = parts.join('');
      }
      const trimmed = extracted.replace(/\s+/g, ' ').trim();
      if (trimmed) {
        lines.push(trimmed);
      }
    }
  }

  return lines.slice(0, 12);
}

async function extractPdfPageTextSnippets(
  pdfDoc: PDFDocument,
  pageIndex: number
): Promise<string[]> {
  try {
    const page = pdfDoc.getPages()[pageIndex];
    if (!page) return [];
    const rawContents = page.node.Contents();
    if (!rawContents) return [];

    const lookedUp = pdfDoc.context.lookup(rawContents);
    const refsOrStreams =
      lookedUp instanceof PDFArray ? lookedUp.asArray() : [rawContents];

    const latin1 = new TextDecoder('latin1');
    const collected: string[] = [];

    for (const item of refsOrStreams) {
      const streamObj = pdfDoc.context.lookup(item);
      if (!(streamObj instanceof PDFRawStream)) continue;

      const filterObj = streamObj.dict.get(PDFName.of('Filter'));
      const filterStr = filterObj ? filterObj.toString() : '';
      let decodedBytes: Uint8Array | null = null;

      if (!filterStr) {
        decodedBytes = streamObj.contents;
      } else if (filterStr.includes('FlateDecode')) {
        decodedBytes = await decompressBytesIfSupported(streamObj.contents, 'deflate');
      }

      if (decodedBytes && decodedBytes.length > 0) {
        const contentStr = latin1.decode(decodedBytes);
        collected.push(...parsePdfContentStreamText(contentStr));
      }
    }

    return Array.from(new Set(collected)).slice(0, 10);
  } catch {
    return [];
  }
}

/**
 * Inspects PDF page count & dimensions via `pdf-lib` `PDFDocument.load(pdfBytes)`
 * (and extracts lightweight text strings from content streams when available)
 * to generate ordered page review `IBoardFrameElement`s (`PDF 第 1 页 (595×842)`, ...)
 * neatly tiled in a grid ready for sticky notes, connectors, and ink markup.
 */
export async function importPdfBytesToBoardElements(
  pdfBytes: Uint8Array,
  options?: IImportDocTilerOptions
): Promise<IBoardElement[]> {
  const pdfDoc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const pages = pdfDoc.getPages();
  if (pages.length === 0) return [];

  const docTitle = pdfDoc.getTitle()?.trim() || 'PDF 文档评审';
  const originX = options?.originX ?? 80;
  const originY = options?.originY ?? 80;
  const columns = Math.max(1, options?.columns ?? (pages.length <= 2 ? pages.length : 3));
  const gapX = options?.gapX ?? 56;
  const gapY = options?.gapY ?? 56;
  const headerH = 44;
  const pad = 20;

  const pageSpecs = pages.map((p) => {
    const { width, height } = p.getSize();
    const wPt = Math.max(72, Math.round(width || 595));
    const hPt = Math.max(72, Math.round(height || 842));
    const targetSheetW = options?.frameWidth
      ? Math.max(240, options.frameWidth - pad * 2)
      : wPt >= hPt
        ? 560
        : 440;
    const scale = targetSheetW / wPt;
    const sheetW = Math.round(wPt * scale);
    const sheetH = Math.max(200, Math.round(hPt * scale));
    return {
      wPt,
      hPt,
      sheetW,
      sheetH,
      frameW: sheetW + pad * 2,
      frameH: headerH + sheetH + pad,
    };
  });

  const cellW = Math.max(...pageSpecs.map((s) => s.frameW));
  const cellH = Math.max(...pageSpecs.map((s) => s.frameH));

  const frames: IBoardFrameElement[] = [];
  const children: IBoardElement[] = [];

  for (let idx = 0; idx < pageSpecs.length; idx += 1) {
    const spec = pageSpecs[idx];
    const col = idx % columns;
    const row = Math.floor(idx / columns);
    const fx = originX + col * (cellW + gapX);
    const fy = originY + row * (cellH + gapY);
    const frameId = `frame-pdf-${idx + 1}-${generateRandomId(5)}`;

    const frameTitle = `PDF 第 ${idx + 1} 页 (${spec.wPt}×${spec.hPt})`;
    frames.push({
      id: frameId,
      type: 'frame',
      title: frameTitle,
      x: fx,
      y: fy,
      width: spec.frameW,
      height: spec.frameH,
      backgroundColor: '#F8FAFC',
      borderColor: '#94A3B8',
      metadata: {
        importedFrom: 'pdf',
        pageNumber: idx + 1,
        pageWidthPt: spec.wPt,
        pageHeightPt: spec.hPt,
      },
    });

    const snippets = await extractPdfPageTextSnippets(pdfDoc, idx);
    const sheetX = fx + pad;
    const sheetY = fy + headerH;

    // Editable page review canvas card inside the Frame
    const sheetCard: IBoardShapeElement = {
      id: `pdf-sheet-${idx + 1}-${generateRandomId(4)}`,
      type: 'shape',
      shapeType: 'rect',
      text:
        snippets.length > 0
          ? ''
          : `${docTitle}\n第 ${idx + 1} / ${pages.length} 页 (${spec.wPt}×${spec.hPt} pt)\n在此处贴上便签或画笔批注`,
      fill: '#FFFFFF',
      stroke: '#CBD5E1',
      strokeWidth: 1.5,
      textColor: '#64748B',
      fontSize: 12,
      x: sheetX,
      y: sheetY,
      width: spec.sheetW,
      height: spec.sheetH,
      frameId,
    };
    children.push(sheetCard);

    if (snippets.length > 0) {
      const textEl: IBoardTextElement = {
        id: `pdf-text-${idx + 1}-${generateRandomId(4)}`,
        type: 'text',
        text: snippets.join('\n'),
        fontSize: 13,
        fontWeight: 'normal',
        color: '#1E293B',
        align: 'left',
        x: sheetX + 20,
        y: sheetY + 20,
        width: Math.max(120, spec.sheetW - 40),
        height: Math.min(spec.sheetH - 40, Math.max(48, snippets.length * 24)),
        frameId,
      };
      children.push(textEl);
    }
  }

  return [...frames, ...children];
}

/**
 * Unified entry point for importing `.pdf` or `.pptx` multi-page documents onto infinite canvas Frames.
 */
export async function importDeckOrPdfToBoardFrames(
  fileBytes: Uint8Array,
  fileNameOrFormat?: string,
  options?: IImportDocTilerOptions
): Promise<IBoardElement[]> {
  if (!fileBytes || fileBytes.length < 4) return [];

  const hint = (fileNameOrFormat ?? '').trim().toLowerCase();
  const isPdfHeader =
    fileBytes[0] === 0x25 &&
    fileBytes[1] === 0x50 &&
    fileBytes[2] === 0x44 &&
    fileBytes[3] === 0x46; // %PDF
  const isZipHeader =
    fileBytes[0] === 0x50 &&
    fileBytes[1] === 0x4b &&
    (fileBytes[2] === 0x03 || fileBytes[2] === 0x05); // PK

  if (hint === 'pdf' || hint.endsWith('.pdf') || (isPdfHeader && !hint.endsWith('.pptx'))) {
    return await importPdfBytesToBoardElements(fileBytes, options);
  }
  if (hint === 'pptx' || hint.endsWith('.pptx') || isZipHeader) {
    return await importPptxBytesToBoardElements(fileBytes, options);
  }
  if (isPdfHeader) {
    return await importPdfBytesToBoardElements(fileBytes, options);
  }
  return [];
}
