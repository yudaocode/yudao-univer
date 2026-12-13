import { Tools } from '@univerjs/core';
import {
  formatInlineLatexPlainText,
  latexToPlainText,
} from '../engine/board-latex-renderer';
import { computeBoardConnectorPath } from '../engine/connector-router';
import { isMindmapNodeCollapsedHidden } from '../engine/mindmap-layout';
import {
  extractConnectorLabelText,
  extractElementPlainText,
  isSpatialParentLink,
  resolveElementWorldPosition,
  syncBoardSnapshotHierarchy,
} from '../presets/board-element-factories';
import {
  type BoardShapeType,
  type IBoardChartElement,
  type IBoardConnectorElement,
  type IBoardContainerElement,
  type IBoardElement,
  type IBoardFrameElement,
  type IBoardSwimlaneElement,
  type IBoardTableElement,
  type IBoardUnitData,
  isElementConcealedByFrame,
  resolveStickyPalette,
} from '../types/board-data';
import { computeBoardBounds, escapeXml, type IBoardBounds } from './board-svg-exporter';

export interface IExportBoardPptxOptions {
  /** `'frames'` (default when frames exist) creates 1 slide per Frame; `'single'` fits entire board onto 1 slide */
  mode?: 'frames' | 'single';
}

// ============================================================================
// PURE-TS STORE (METHOD 0) PKZIP BUILDER (100% Browser + Node Compatible)
// ============================================================================

const CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  return table;
})();

function computeCrc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i += 1) {
    crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

interface IZipFileEntry {
  name: string;
  data: Uint8Array;
}

function writeU16LE(view: DataView, offset: number, val: number): void {
  view.setUint16(offset, val & 0xffff, true);
}

function writeU32LE(view: DataView, offset: number, val: number): void {
  view.setUint32(offset, val >>> 0, true);
}

function buildStoreZipArchive(entries: IZipFileEntry[]): Uint8Array {
  const encoder = new TextEncoder();
  const prepared = entries.map((entry) => {
    const nameBytes = encoder.encode(entry.name);
    const crc = computeCrc32(entry.data);
    return {
      nameBytes,
      data: entry.data,
      crc,
      localHeaderOffset: 0,
    };
  });

  let localTotalSize = 0;
  for (const item of prepared) {
    item.localHeaderOffset = localTotalSize;
    localTotalSize += 30 + item.nameBytes.length + item.data.length;
  }

  let centralDirSize = 0;
  for (const item of prepared) {
    centralDirSize += 46 + item.nameBytes.length;
  }

  const totalSize = localTotalSize + centralDirSize + 22;
  const out = new Uint8Array(totalSize);
  const view = new DataView(out.buffer);

  let cursor = 0;
  for (const item of prepared) {
    // Local file header signature PK\x03\x04
    writeU32LE(view, cursor, 0x04034b50);
    writeU16LE(view, cursor + 4, 20); // version needed 2.0
    writeU16LE(view, cursor + 6, 0x0800); // UTF-8 filename flag
    writeU16LE(view, cursor + 8, 0); // compression method 0 (Store)
    writeU16LE(view, cursor + 10, 0); // mod time
    writeU16LE(view, cursor + 12, 0x21); // mod date
    writeU32LE(view, cursor + 14, item.crc);
    writeU32LE(view, cursor + 18, item.data.length);
    writeU32LE(view, cursor + 22, item.data.length);
    writeU16LE(view, cursor + 26, item.nameBytes.length);
    writeU16LE(view, cursor + 28, 0);
    cursor += 30;
    out.set(item.nameBytes, cursor);
    cursor += item.nameBytes.length;
    out.set(item.data, cursor);
    cursor += item.data.length;
  }

  const centralDirOffset = cursor;
  for (const item of prepared) {
    // Central directory header signature PK\x01\x02
    writeU32LE(view, cursor, 0x02014b50);
    writeU16LE(view, cursor + 4, 20); // version made by
    writeU16LE(view, cursor + 6, 20); // version needed
    writeU16LE(view, cursor + 8, 0x0800); // UTF-8 flag
    writeU16LE(view, cursor + 10, 0); // Store
    writeU16LE(view, cursor + 12, 0);
    writeU16LE(view, cursor + 14, 0x21);
    writeU32LE(view, cursor + 16, item.crc);
    writeU32LE(view, cursor + 20, item.data.length);
    writeU32LE(view, cursor + 24, item.data.length);
    writeU16LE(view, cursor + 28, item.nameBytes.length);
    writeU16LE(view, cursor + 30, 0); // extra len
    writeU16LE(view, cursor + 32, 0); // comment len
    writeU16LE(view, cursor + 34, 0); // disk start
    writeU16LE(view, cursor + 36, 0); // internal attr
    writeU32LE(view, cursor + 38, 0); // external attr
    writeU32LE(view, cursor + 42, item.localHeaderOffset);
    cursor += 46;
    out.set(item.nameBytes, cursor);
    cursor += item.nameBytes.length;
  }

  // End of central directory record PK\x05\x06
  writeU32LE(view, cursor, 0x06054b50);
  writeU16LE(view, cursor + 4, 0);
  writeU16LE(view, cursor + 6, 0);
  writeU16LE(view, cursor + 8, prepared.length);
  writeU16LE(view, cursor + 10, prepared.length);
  writeU32LE(view, cursor + 12, centralDirSize);
  writeU32LE(view, cursor + 16, centralDirOffset);
  writeU16LE(view, cursor + 20, 0);

  return out;
}

// ============================================================================
// OPENXML PRESENTATIONML (.PPTX) SLIDE COMPILER
// ============================================================================

const SLIDE_WIDTH_EMU = 12192000; // 13.333 in (16:9 Widescreen)
const SLIDE_HEIGHT_EMU = 6858000; // 7.5 in
const SLIDE_MARGIN_EMU = 457200; // 0.5 in

function normalizeHex6(raw: string | undefined, fallback = '2563EB'): string {
  if (!raw) return fallback;
  const clean = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return clean.toUpperCase();
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return (clean[0] + clean[0] + clean[1] + clean[1] + clean[2] + clean[2]).toUpperCase();
  }
  return fallback;
}

function mapBoardShapeToPresetGeom(shapeType: BoardShapeType): string {
  switch (shapeType) {
    case 'roundRect':
      return 'roundRect';
    case 'ellipse':
      return 'ellipse';
    case 'diamond':
      return 'diamond';
    case 'parallelogram':
      return 'parallelogram';
    case 'cylinder':
      return 'can';
    case 'hexagon':
      return 'hexagon';
    case 'cloud':
      return 'cloud';
    case 'document':
      return 'flowChartDocument';
    case 'callout':
      return 'wedgeRectCallout';
    case 'actor':
    case 'rect':
    default:
      return 'rect';
  }
}

function buildTextBodyXml(
  lines: string[],
  textHex: string,
  fontSizePt = 12,
  bold = false,
  align: 'l' | 'ctr' | 'r' = 'ctr',
  anchor: 't' | 'ctr' | 'b' = 'ctr'
): string {
  const sz = Math.round(fontSizePt * 100);
  const safeLines = lines.length > 0 ? lines : [''];
  const paragraphs = safeLines
    .map(
      (line) =>
        `<a:p><a:pPr algn="${align}"/><a:r><a:rPr lang="zh-CN" altLang="en-US" sz="${sz}" b="${bold ? '1' : '0'}" dirty="0"><a:solidFill><a:srgbClr val="${textHex}"/></a:solidFill></a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`
    )
    .join('');

  return `<p:txBody><a:bodyPr wrap="square" anchor="${anchor}"/><a:lstStyle/>${paragraphs}</p:txBody>`;
}

const PPTX_CHART_PALETTE = [
  '2563EB',
  '7C3AED',
  '10B981',
  'F59E0B',
  'EC4899',
  '0891B2',
  'EA580C',
];

function buildPptxShapeXml(params: {
  shapeId: number;
  name: string;
  xEmu: number;
  yEmu: number;
  wEmu: number;
  hEmu: number;
  prstGeom: string;
  fillHex?: string;
  strokeHex?: string;
  strokeWidthPt?: number;
  dashed?: boolean;
  lines: string[];
  textHex?: string;
  fontSizePt?: number;
  bold?: boolean;
  align?: 'l' | 'ctr' | 'r';
  anchor?: 't' | 'ctr' | 'b';
}): string {
  const fillXml = params.fillHex
    ? `<a:solidFill><a:srgbClr val="${params.fillHex}"/></a:solidFill>`
    : '<a:noFill/>';
  const lnWidth = Math.round((params.strokeWidthPt ?? 1.5) * 12700);
  const dashXml = params.dashed ? '<a:prstDash val="dash"/>' : '';
  const strokeXml = params.strokeHex
    ? `<a:ln w="${lnWidth}"><a:solidFill><a:srgbClr val="${params.strokeHex}"/></a:solidFill>${dashXml}</a:ln>`
    : '<a:ln><a:noFill/></a:ln>';

  return [
    '<p:sp>',
    `<p:nvSpPr><p:cNvPr id="${params.shapeId}" name="${escapeXml(params.name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`,
    '<p:spPr>',
    `<a:xfrm><a:off x="${Math.round(params.xEmu)}" y="${Math.round(params.yEmu)}"/><a:ext cx="${Math.max(12700, Math.round(params.wEmu))}" cy="${Math.max(12700, Math.round(params.hEmu))}"/></a:xfrm>`,
    `<a:prstGeom prst="${params.prstGeom}"><a:avLst/></a:prstGeom>`,
    fillXml,
    strokeXml,
    '</p:spPr>',
    buildTextBodyXml(
      params.lines,
      params.textHex ?? '1E293B',
      params.fontSizePt ?? 12,
      params.bold ?? false,
      params.align ?? 'ctr',
      params.anchor ?? 'ctr'
    ),
    '</p:sp>',
  ].join('');
}

function buildPptxTableXml(params: {
  shapeId: number;
  name: string;
  xEmu: number;
  yEmu: number;
  wEmu: number;
  hEmu: number;
  headerRow: string[];
  dataRows: string[][];
  headerFillHex: string;
  borderHex: string;
}): string {
  const colCount = Math.max(
    1,
    params.headerRow.length,
    ...params.dataRows.map((r) => r.length)
  );
  const totalRows = Math.max(1, 1 + params.dataRows.length);
  const colWidthEmu = Math.max(25400, Math.round(params.wEmu / colCount));
  const rowHeightEmu = Math.max(25400, Math.round(params.hEmu / totalRows));
  const borderLn = `<a:ln w="12700"><a:solidFill><a:srgbClr val="${params.borderHex}"/></a:solidFill></a:ln>`;

  const gridColsXml = Array.from(
    { length: colCount },
    () => `<a:gridCol w="${colWidthEmu}"/>`
  ).join('');

  const buildCell = (text: string, isHeader: boolean): string => {
    const fill = isHeader
      ? `<a:solidFill><a:srgbClr val="${params.headerFillHex}"/></a:solidFill>`
      : '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>';
    const textHex = isHeader ? '0F172A' : '334155';
    const sz = isHeader ? 1050 : 950;
    const b = isHeader ? '1' : '0';
    return [
      '<a:tc>',
      `<a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:rPr lang="zh-CN" altLang="en-US" sz="${sz}" b="${b}" dirty="0"><a:solidFill><a:srgbClr val="${textHex}"/></a:solidFill></a:rPr><a:t>${escapeXml(text)}</a:t></a:r></a:p></a:txBody>`,
      `<a:tcPr marL="68580" marR="68580" marT="45720" marB="45720" anchor="ctr"><a:lnL w="12700"><a:solidFill><a:srgbClr val="${params.borderHex}"/></a:solidFill></a:lnL><a:lnR w="12700"><a:solidFill><a:srgbClr val="${params.borderHex}"/></a:solidFill></a:lnR><a:lnT w="12700"><a:solidFill><a:srgbClr val="${params.borderHex}"/></a:solidFill></a:lnT><a:lnB w="12700"><a:solidFill><a:srgbClr val="${params.borderHex}"/></a:solidFill></a:lnB>${fill}</a:tcPr>`,
      '</a:tc>',
    ].join('');
  };

  const allRows = [params.headerRow, ...params.dataRows];
  const trsXml = allRows
    .map((row, rIdx) => {
      const cellsXml = Array.from({ length: colCount }, (_, cIdx) =>
        buildCell(row[cIdx] ?? '', rIdx === 0)
      ).join('');
      return `<a:tr h="${rowHeightEmu}">${cellsXml}</a:tr>`;
    })
    .join('');

  void borderLn;
  return [
    '<p:graphicFrame>',
    `<p:nvGraphicFramePr><p:cNvPr id="${params.shapeId}" name="${escapeXml(params.name)}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>`,
    `<p:xfrm><a:off x="${Math.round(params.xEmu)}" y="${Math.round(params.yEmu)}"/><a:ext cx="${Math.max(25400, Math.round(params.wEmu))}" cy="${Math.max(25400, Math.round(params.hEmu))}"/></p:xfrm>`,
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">',
    `<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>${gridColsXml}</a:tblGrid>${trsXml}</a:tbl>`,
    '</a:graphicData></a:graphic>',
    '</p:graphicFrame>',
  ].join('');
}

function getPptxContainerDepth(
  el: IBoardElement,
  elements: Record<string, IBoardElement>
): number {
  let depth = 0;
  let curr: IBoardElement | undefined = el;
  const seen = new Set<string>();
  while (curr?.parentId && isSpatialParentLink(curr, elements) && !seen.has(curr.id)) {
    seen.add(curr.id);
    depth += 1;
    curr = elements[curr.parentId];
  }
  return depth;
}

function isPptxHiddenByCollapsedContainer(
  el: IBoardElement,
  elements: Record<string, IBoardElement>
): boolean {
  let curr: IBoardElement | undefined = el;
  const seen = new Set<string>();
  while (curr?.parentId && isSpatialParentLink(curr, elements) && !seen.has(curr.id)) {
    seen.add(curr.id);
    const parent: IBoardElement | undefined = elements[curr.parentId];
    if (!parent) break;
    if (parent.type === 'container') {
      if (parent.containerData?.collapsed) {
        return true;
      }
      if (curr.laneId && parent.containerData?.swimlane?.lanes) {
        const lane = parent.containerData.swimlane.lanes.find((l) => l.id === curr!.laneId);
        if (lane?.collapsed) {
          return true;
        }
      }
    }
    curr = parent;
  }
  return false;
}

function buildPptxConnectorXml(params: {
  shapeId: number;
  name: string;
  x1Emu: number;
  y1Emu: number;
  x2Emu: number;
  y2Emu: number;
  strokeHex: string;
  strokeWidthPt: number;
  dashed?: boolean;
  hasStartArrow?: boolean;
  hasEndArrow?: boolean;
  prstGeom?: 'straightConnector1' | 'bentConnector3';
}): string {
  const x = Math.min(params.x1Emu, params.x2Emu);
  const y = Math.min(params.y1Emu, params.y2Emu);
  const cx = Math.max(12700, Math.abs(params.x2Emu - params.x1Emu));
  const cy = Math.max(12700, Math.abs(params.y2Emu - params.y1Emu));
  const flipH = params.x2Emu < params.x1Emu ? ' flipH="1"' : '';
  const flipV = params.y2Emu < params.y1Emu ? ' flipV="1"' : '';
  const xfrmAttrs = `${flipH}${flipV}`;

  const lnW = Math.round((params.strokeWidthPt || 1.8) * 12700);
  const dashXml = params.dashed ? '<a:prstDash val="dash"/>' : '';
  const headEnd = params.hasStartArrow ? '<a:headEnd type="triangle"/>' : '';
  const tailEnd = params.hasEndArrow ? '<a:tailEnd type="triangle"/>' : '';

  return [
    '<p:cxnSp>',
    `<p:nvCxnSpPr><p:cNvPr id="${params.shapeId}" name="${escapeXml(params.name)}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>`,
    '<p:spPr>',
    `<a:xfrm${xfrmAttrs}><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(cx)}" cy="${Math.round(cy)}"/></a:xfrm>`,
    `<a:prstGeom prst="${params.prstGeom ?? 'straightConnector1'}"><a:avLst/></a:prstGeom>`,
    `<a:ln w="${lnW}"><a:solidFill><a:srgbClr val="${params.strokeHex}"/></a:solidFill>${dashXml}${headEnd}${tailEnd}</a:ln>`,
    '</p:spPr>',
    '</p:cxnSp>',
  ].join('');
}

function compileSlideXmlForBounds(
  slideTitle: string | undefined,
  bounds: IBoardBounds,
  elements: IBoardElement[],
  snapshot: IBoardUnitData
): string {
  const headerOffsetEmu = slideTitle ? 640000 : 0;
  const availW = SLIDE_WIDTH_EMU - SLIDE_MARGIN_EMU * 2;
  const availH = SLIDE_HEIGHT_EMU - SLIDE_MARGIN_EMU * 2 - headerOffsetEmu;

  const scale = Math.min(availW / Math.max(1, bounds.width), availH / Math.max(1, bounds.height));
  const contentW = bounds.width * scale;
  const contentH = bounds.height * scale;
  const originXEmu = SLIDE_MARGIN_EMU + (availW - contentW) / 2;
  const originYEmu = SLIDE_MARGIN_EMU + headerOffsetEmu + (availH - contentH) / 2;

  const mapX = (bx: number) => originXEmu + (bx - bounds.x) * scale;
  const mapY = (by: number) => originYEmu + (by - bounds.y) * scale;
  const mapDim = (d: number) => Math.max(25400, d * scale);

  let nextId = 2;
  const shapeXmls: string[] = [];

  if (slideTitle) {
    shapeXmls.push(
      buildPptxShapeXml({
        shapeId: nextId++,
        name: 'Slide Frame Title',
        xEmu: SLIDE_MARGIN_EMU,
        yEmu: 228600,
        wEmu: availW,
        hEmu: 457200,
        prstGeom: 'rect',
        lines: [slideTitle],
        textHex: '0F172A',
        fontSizePt: 20,
        bold: true,
        align: 'l',
      })
    );
  }

  const visibleElements = elements.filter(
    (el) => !el.hidden && !isPptxHiddenByCollapsedContainer(el, snapshot.elements)
  );
  const sortedElements: IBoardElement[] = [
    ...visibleElements.filter((el) => el.type === 'frame'),
    ...visibleElements
      .filter((el) => el.type === 'container' || el.type === 'swimlane')
      .sort(
        (a, b) =>
          getPptxContainerDepth(a, snapshot.elements) -
          getPptxContainerDepth(b, snapshot.elements)
      ),
    ...visibleElements.filter(
      (el) =>
        el.type !== 'frame' &&
        el.type !== 'container' &&
        el.type !== 'swimlane' &&
        el.type !== 'connector'
    ),
    ...visibleElements.filter((el) => el.type === 'connector'),
  ];

  for (const el of sortedElements) {
    if (el.hidden) continue;
    if (el.type === 'mindmap' && isMindmapNodeCollapsedHidden(el, snapshot.elements)) continue;
    const worldPos = resolveElementWorldPosition(el, snapshot.elements);
    const wx = worldPos.x;
    const wy = worldPos.y;

    if (el.type === 'frame') {
      if (slideTitle && el.title === slideTitle) continue;
      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: el.title || el.id,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(el.width),
          hEmu: mapDim(el.height),
          prstGeom: 'roundRect',
          fillHex: normalizeHex6(el.backgroundColor, 'FFFFFF'),
          strokeHex: normalizeHex6(el.borderColor, 'CBD5E1'),
          strokeWidthPt: 1.5,
          lines: [el.title],
          textHex: '334155',
          fontSizePt: 12,
          bold: true,
          align: 'l',
          anchor: 't',
        })
      );
    } else if (el.type === 'container') {
      const cEl = el as IBoardContainerElement;
      const cd = cEl.containerData;
      const title = cd?.title ?? cEl.title ?? '';
      const fillHex = normalizeHex6(
        cd?.shapeData?.fill?.color ?? cEl.backgroundColor,
        'FFFFFF'
      );
      const strokeHex = normalizeHex6(
        cd?.shapeData?.stroke?.color ?? cEl.borderColor,
        'CBD5E1'
      );
      const headerFillHex = normalizeHex6(
        cd?.headerFillColor ?? cd?.style?.headerFillColor,
        'F8FAFC'
      );
      const strokeWidthPt = cd?.shapeData?.stroke?.width ?? 1.2;

      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: title || cEl.id,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(cEl.width),
          hEmu: mapDim(cEl.height),
          prstGeom: 'roundRect',
          fillHex,
          strokeHex,
          strokeWidthPt,
          lines: [],
        })
      );

      const sw = cd?.swimlane;
      if ((cd?.kind === 'swimlane' || (sw && sw.lanes.length > 0)) && sw) {
        const headerH = Math.min(cEl.height, sw.headerSize ?? cd?.headerSize ?? 40);
        shapeXmls.push(
          buildPptxShapeXml({
            shapeId: nextId++,
            name: `${cEl.id}-header`,
            xEmu: mapX(wx),
            yEmu: mapY(wy),
            wEmu: mapDim(cEl.width),
            hEmu: mapDim(headerH),
            prstGeom: 'rect',
            fillHex: headerFillHex,
            strokeHex,
            strokeWidthPt: 1,
            lines: title ? [title] : [],
            textHex: '0F172A',
            fontSizePt: 11,
            bold: true,
            align: 'l',
          })
        );

        if (!cd?.collapsed && cEl.height > headerH + 4) {
          const collapsedSize = sw.collapsedLaneSize ?? 36;
          const sortedLanes = [...sw.lanes].sort((a, b) => a.order - b.order);
          const totalSpan = Math.max(
            1,
            sortedLanes.reduce((s, l) => s + (l.collapsed ? collapsedSize : l.size), 0)
          );

          if (sw.orientation === 'vertical') {
            const ly = wy + headerH;
            const lh = Math.max(20, cEl.height - headerH);
            const bandH = Math.min(28, lh);
            let cursorX = wx;
            sortedLanes.forEach((lane, idx) => {
              const colW = ((lane.collapsed ? collapsedSize : lane.size) / totalSpan) * cEl.width;
              if (lane.color && lane.color !== 'transparent') {
                shapeXmls.push(
                  buildPptxShapeXml({
                    shapeId: nextId++,
                    name: `${cEl.id}-lane-body-${lane.id}`,
                    xEmu: mapX(cursorX),
                    yEmu: mapY(ly),
                    wEmu: mapDim(colW),
                    hEmu: mapDim(lh),
                    prstGeom: 'rect',
                    fillHex: normalizeHex6(lane.color, 'FFFFFF'),
                    strokeHex,
                    strokeWidthPt: 0.75,
                    lines: [],
                  })
                );
              }
              shapeXmls.push(
                buildPptxShapeXml({
                  shapeId: nextId++,
                  name: `${cEl.id}-lane-header-${lane.id}`,
                  xEmu: mapX(cursorX),
                  yEmu: mapY(ly),
                  wEmu: mapDim(colW),
                  hEmu: mapDim(bandH),
                  prstGeom: 'rect',
                  fillHex: 'F1F5F9',
                  strokeHex,
                  strokeWidthPt: 0.9,
                  lines: [lane.title],
                  textHex: '334155',
                  fontSizePt: 10,
                  bold: true,
                  align: 'ctr',
                })
              );
              if (idx > 0) {
                shapeXmls.push(
                  buildPptxConnectorXml({
                    shapeId: nextId++,
                    name: `${cEl.id}-divider-${idx}`,
                    x1Emu: mapX(cursorX),
                    y1Emu: mapY(ly),
                    x2Emu: mapX(cursorX),
                    y2Emu: mapY(ly + lh),
                    strokeHex,
                    strokeWidthPt: 1,
                    prstGeom: 'straightConnector1',
                  })
                );
              }
              cursorX += colW;
            });
          } else {
            const bodyH = Math.max(24, cEl.height - headerH);
            const hdrW = Math.min(112, Math.max(48, cEl.width * 0.24));
            let cursorY = wy + headerH;
            sortedLanes.forEach((lane, idx) => {
              const rowH = ((lane.collapsed ? collapsedSize : lane.size) / totalSpan) * bodyH;
              if (lane.color && lane.color !== 'transparent') {
                shapeXmls.push(
                  buildPptxShapeXml({
                    shapeId: nextId++,
                    name: `${cEl.id}-lane-body-${lane.id}`,
                    xEmu: mapX(wx),
                    yEmu: mapY(cursorY),
                    wEmu: mapDim(cEl.width),
                    hEmu: mapDim(rowH),
                    prstGeom: 'rect',
                    fillHex: normalizeHex6(lane.color, 'FFFFFF'),
                    strokeHex,
                    strokeWidthPt: 0.75,
                    lines: [],
                  })
                );
              }
              shapeXmls.push(
                buildPptxShapeXml({
                  shapeId: nextId++,
                  name: `${cEl.id}-lane-header-${lane.id}`,
                  xEmu: mapX(wx),
                  yEmu: mapY(cursorY),
                  wEmu: mapDim(hdrW),
                  hEmu: mapDim(rowH),
                  prstGeom: 'rect',
                  fillHex: 'F1F5F9',
                  strokeHex,
                  strokeWidthPt: 0.9,
                  lines: [lane.title],
                  textHex: '334155',
                  fontSizePt: 10,
                  bold: true,
                  align: 'ctr',
                })
              );
              if (idx > 0) {
                shapeXmls.push(
                  buildPptxConnectorXml({
                    shapeId: nextId++,
                    name: `${cEl.id}-divider-${idx}`,
                    x1Emu: mapX(wx),
                    y1Emu: mapY(cursorY),
                    x2Emu: mapX(wx + cEl.width),
                    y2Emu: mapY(cursorY),
                    strokeHex,
                    strokeWidthPt: 1,
                    prstGeom: 'straightConnector1',
                  })
                );
              }
              cursorY += rowH;
            });
          }
        }
      } else if (cd?.titleVisible !== false && title) {
        const headerH = Math.min(cEl.height, cd?.headerSize ?? 34);
        shapeXmls.push(
          buildPptxShapeXml({
            shapeId: nextId++,
            name: `${cEl.id}-header`,
            xEmu: mapX(wx),
            yEmu: mapY(wy),
            wEmu: mapDim(cEl.width),
            hEmu: mapDim(headerH),
            prstGeom: 'rect',
            fillHex: headerFillHex,
            strokeHex,
            strokeWidthPt: 0.9,
            lines: [title],
            textHex: '0F172A',
            fontSizePt: 11,
            bold: true,
            align: 'l',
          })
        );
      }
    } else if (el.type === 'swimlane') {
      const swEl = el as IBoardSwimlaneElement;
      const headerH = Math.min(swEl.height, swEl.headerSize ?? 38);
      const strokeHex = normalizeHex6(swEl.borderColor, '94A3B8');
      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: swEl.title || swEl.id,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(swEl.width),
          hEmu: mapDim(swEl.height),
          prstGeom: 'roundRect',
          fillHex: normalizeHex6(swEl.backgroundColor, 'FFFFFF'),
          strokeHex,
          strokeWidthPt: 1.4,
          lines: [],
        }),
        buildPptxShapeXml({
          shapeId: nextId++,
          name: `${swEl.id}-header`,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(swEl.width),
          hEmu: mapDim(headerH),
          prstGeom: 'rect',
          fillHex: 'F1F5F9',
          strokeHex,
          strokeWidthPt: 1,
          lines: [swEl.title],
          textHex: '0F172A',
          fontSizePt: 11,
          bold: true,
          align: 'l',
        })
      );
      const lanes = swEl.lanes.length > 0 ? swEl.lanes : [{ id: 'l1', title: 'Lane 1', size: 160 }];
      if (swEl.orientation === 'vertical') {
        const colW = swEl.width / lanes.length;
        const ly = wy + headerH;
        const lh = Math.max(20, swEl.height - headerH);
        const bandH = Math.min(26, lh);
        lanes.forEach((lane, idx) => {
          const lx = wx + idx * colW;
          shapeXmls.push(
            buildPptxShapeXml({
              shapeId: nextId++,
              name: `${swEl.id}-lane-${lane.id}`,
              xEmu: mapX(lx),
              yEmu: mapY(ly),
              wEmu: mapDim(colW),
              hEmu: mapDim(bandH),
              prstGeom: 'rect',
              fillHex: normalizeHex6(lane.color, 'F8FAFC'),
              strokeHex,
              strokeWidthPt: 0.9,
              lines: [lane.title],
              textHex: '334155',
              fontSizePt: 10,
              bold: true,
            })
          );
          if (idx > 0) {
            shapeXmls.push(
              buildPptxConnectorXml({
                shapeId: nextId++,
                name: `${swEl.id}-div-${idx}`,
                x1Emu: mapX(lx),
                y1Emu: mapY(ly),
                x2Emu: mapX(lx),
                y2Emu: mapY(ly + lh),
                strokeHex,
                strokeWidthPt: 1,
              })
            );
          }
        });
      } else {
        const bodyH = Math.max(24, swEl.height - headerH);
        const rowH = bodyH / lanes.length;
        const hdrW = Math.min(112, Math.max(48, swEl.width * 0.24));
        lanes.forEach((lane, idx) => {
          const ly = wy + headerH + idx * rowH;
          shapeXmls.push(
            buildPptxShapeXml({
              shapeId: nextId++,
              name: `${swEl.id}-lane-${lane.id}`,
              xEmu: mapX(wx),
              yEmu: mapY(ly),
              wEmu: mapDim(hdrW),
              hEmu: mapDim(rowH),
              prstGeom: 'rect',
              fillHex: normalizeHex6(lane.color, 'F8FAFC'),
              strokeHex,
              strokeWidthPt: 0.9,
              lines: [lane.title],
              textHex: '334155',
              fontSizePt: 10,
              bold: true,
            })
          );
          if (idx > 0) {
            shapeXmls.push(
              buildPptxConnectorXml({
                shapeId: nextId++,
                name: `${swEl.id}-div-${idx}`,
                x1Emu: mapX(wx),
                y1Emu: mapY(ly),
                x2Emu: mapX(wx + swEl.width),
                y2Emu: mapY(ly),
                strokeHex,
                strokeWidthPt: 1,
              })
            );
          }
        });
      }
    } else if (el.type === 'sticky') {
      const pal = resolveStickyPalette(el.color);
      const lines = formatInlineLatexPlainText(extractElementPlainText(el)).split(/\r?\n/);
      if (el.votes.length > 0) lines.push(`[+${el.votes.length}]`);
      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: `Sticky ${el.id}`,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(el.width),
          hEmu: mapDim(el.height),
          prstGeom: 'foldedCorner',
          fillHex: normalizeHex6(pal.fill, 'FEF3C7'),
          strokeHex: normalizeHex6(pal.border, 'F59E0B'),
          strokeWidthPt: 1.2,
          lines,
          textHex: normalizeHex6(pal.text, '451A03'),
          fontSizePt: 11,
        })
      );
    } else if (el.type === 'shape') {
      const shapeText = extractElementPlainText(el);
      const rawFill = el.shapeData?.fill?.color ?? el.fill;
      const rawStroke = el.shapeData?.stroke?.color ?? el.stroke;
      const strokeW = el.shapeData?.stroke?.width ?? el.strokeWidth ?? 1.5;
      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: shapeText || el.id,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(el.width),
          hEmu: mapDim(el.height),
          prstGeom: mapBoardShapeToPresetGeom(el.shapeType),
          fillHex: rawFill === 'transparent' ? undefined : normalizeHex6(rawFill, 'EFF6FF'),
          strokeHex:
            strokeW <= 0 || rawStroke === 'transparent'
              ? undefined
              : normalizeHex6(rawStroke, '2563EB'),
          strokeWidthPt: strokeW || 1.5,
          dashed: el.dashed,
          lines: formatInlineLatexPlainText(shapeText).split(/\r?\n/),
          textHex: normalizeHex6(el.shapeData?.shapeText?.color ?? el.textColor, '1E293B'),
          fontSizePt: el.shapeData?.shapeText?.fontSize ?? el.fontSize ?? 11,
          bold: true,
        })
      );
    } else if (el.type === 'entityCard') {
      const lines: string[] = [
        el.stereotype ? `<<${el.stereotype}>> ${el.title}` : el.title,
        ...el.fields.map(
          (f) => `${f.pk ? '[PK] ' : f.fk ? '[FK] ' : f.visibility ?? ''}${f.name}: ${f.type}`
        ),
        ...(el.methods ?? []),
      ];
      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: el.title,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(el.width),
          hEmu: mapDim(el.height),
          prstGeom: 'roundRect',
          fillHex: 'FFFFFF',
          strokeHex: normalizeHex6(el.headerColor, '1D4ED8'),
          strokeWidthPt: 1.8,
          lines,
          textHex: '1E293B',
          fontSizePt: 10,
          align: 'l',
        })
      );
    } else if (el.type === 'mindmap') {
      const isRoot = !el.parentId;
      if (el.parentId) {
        const parent = snapshot.elements[el.parentId];
        if (parent && parent.type === 'mindmap' && !parent.collapsed) {
          const isLeft = el.x + el.width / 2 < parent.x + parent.width / 2;
          shapeXmls.push(
            buildPptxConnectorXml({
              shapeId: nextId++,
              name: `Branch ${el.id}`,
              x1Emu: mapX(isLeft ? parent.x : parent.x + parent.width),
              y1Emu: mapY(parent.y + parent.height / 2),
              x2Emu: mapX(isLeft ? el.x + el.width : el.x),
              y2Emu: mapY(el.y + el.height / 2),
              strokeHex: normalizeHex6(el.branchColor || parent.branchColor, '2563EB'),
              strokeWidthPt: 2,
              prstGeom: 'bentConnector3',
            })
          );
        }
      }
      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: el.text,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(el.width),
          hEmu: mapDim(el.height),
          prstGeom: 'roundRect',
          fillHex: normalizeHex6(el.fill, isRoot ? '2563EB' : 'FFFFFF'),
          strokeHex: normalizeHex6(el.branchColor, '2563EB'),
          strokeWidthPt: isRoot ? 2 : 1.5,
          lines: el.text.split(/\r?\n/),
          textHex: normalizeHex6(el.textColor, isRoot ? 'FFFFFF' : '0F172A'),
          fontSizePt: isRoot ? 12 : 10.5,
          bold: isRoot,
        })
      );
    } else if (el.type === 'table') {
      const tblEl = el as IBoardTableElement;
      const matrix: string[][] =
        tblEl.tableData?.cells && tblEl.tableData.cells.length > 0
          ? tblEl.tableData.cells.map((r) => r.map((c) => c?.text ?? ''))
          : [tblEl.headers ?? [], ...(tblEl.rows ?? [])];
      const headerRow = matrix[0] ?? [];
      const dataRows = matrix.slice(1);
      const titleH = tblEl.title ? Math.min(26, tblEl.height * 0.22) : 0;

      if (tblEl.title && titleH > 0) {
        shapeXmls.push(
          buildPptxShapeXml({
            shapeId: nextId++,
            name: `${tblEl.id}-title`,
            xEmu: mapX(wx),
            yEmu: mapY(wy),
            wEmu: mapDim(tblEl.width),
            hEmu: mapDim(titleH),
            prstGeom: 'rect',
            fillHex: 'F8FAFC',
            strokeHex: normalizeHex6(tblEl.borderColor, 'CBD5E1'),
            strokeWidthPt: 1,
            lines: [tblEl.title],
            textHex: '0F172A',
            fontSizePt: 10.5,
            bold: true,
            align: 'l',
          })
        );
      }

      shapeXmls.push(
        buildPptxTableXml({
          shapeId: nextId++,
          name: tblEl.title || tblEl.id,
          xEmu: mapX(wx),
          yEmu: mapY(wy + titleH),
          wEmu: mapDim(tblEl.width),
          hEmu: mapDim(Math.max(24, tblEl.height - titleH)),
          headerRow,
          dataRows,
          headerFillHex: normalizeHex6(tblEl.headerFill, 'EFF6FF'),
          borderHex: normalizeHex6(
            tblEl.tableData?.borderStyle?.color ?? tblEl.borderColor,
            'CBD5E1'
          ),
        })
      );
    } else if (el.type === 'chart') {
      const chartEl = el as IBoardChartElement;
      const title = chartEl.chartData?.title ?? chartEl.title ?? 'Chart';
      const subtitle = chartEl.chartData?.subtitle ?? chartEl.subtitle;
      const chartType = String(chartEl.chartData?.chartType ?? chartEl.chartType ?? 'column');
      const categories =
        chartEl.chartData?.categories?.length
          ? chartEl.chartData.categories
          : chartEl.categories.length > 0
            ? chartEl.categories
            : ['C1', 'C2', 'C3', 'C4'];
      const seriesList =
        chartEl.chartData?.series?.length
          ? chartEl.chartData.series
          : chartEl.series.length > 0
            ? chartEl.series
            : [{ name: 'Series 1', values: [30, 45, 60, 50] }];

      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: title || chartEl.id,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(chartEl.width),
          hEmu: mapDim(chartEl.height),
          prstGeom: 'roundRect',
          fillHex: 'FFFFFF',
          strokeHex: 'CBD5E1',
          strokeWidthPt: 1.2,
          lines: subtitle ? [title, subtitle] : [title],
          textHex: '0F172A',
          fontSizePt: 10.5,
          bold: true,
          align: 'l',
          anchor: 't',
        })
      );

      const headerOffset = subtitle ? 40 : 30;
      const plotX = wx + 18;
      const plotY = wy + headerOffset;
      const plotW = Math.max(48, chartEl.width - 36);
      const plotH = Math.max(36, chartEl.height - headerOffset - 22);
      const allValues = seriesList.flatMap((s) => s.values.map((v) => Math.abs(v)));
      const maxVal = Math.max(1, ...allValues);
      const lowerType = chartType.toLowerCase();

      if (lowerType.includes('pie') || lowerType.includes('donut') || lowerType.includes('doughnut')) {
        const vals = seriesList[0]?.values?.length ? seriesList[0].values : [40, 35, 25];
        const diam = Math.max(24, Math.min(plotW * 0.52, plotH * 0.88));
        shapeXmls.push(
          buildPptxShapeXml({
            shapeId: nextId++,
            name: `${chartEl.id}-pie`,
            xEmu: mapX(plotX + 6),
            yEmu: mapY(plotY + (plotH - diam) / 2),
            wEmu: mapDim(diam),
            hEmu: mapDim(diam),
            prstGeom: lowerType.includes('donut') || lowerType.includes('doughnut') ? 'donut' : 'ellipse',
            fillHex: PPTX_CHART_PALETTE[0],
            strokeHex: 'FFFFFF',
            strokeWidthPt: 1,
            lines: [],
          })
        );
        vals.forEach((v, idx) => {
          const ly = plotY + idx * 18;
          if (ly + 14 > wy + chartEl.height - 4) return;
          shapeXmls.push(
            buildPptxShapeXml({
              shapeId: nextId++,
              name: `${chartEl.id}-slice-${idx}`,
              xEmu: mapX(plotX + plotW * 0.56),
              yEmu: mapY(ly),
              wEmu: mapDim(Math.max(40, plotW * 0.42)),
              hEmu: mapDim(16),
              prstGeom: 'roundRect',
              fillHex: PPTX_CHART_PALETTE[idx % PPTX_CHART_PALETTE.length],
              lines: [`${categories[idx] ?? `S${idx + 1}`}: ${v}`],
              textHex: 'FFFFFF',
              fontSizePt: 8.5,
              bold: true,
            })
          );
        });
      } else if (lowerType.includes('line') || lowerType.includes('area')) {
        const catCount = Math.max(1, categories.length);
        seriesList.forEach((s, sIdx) => {
          const hex = s.color
            ? normalizeHex6(s.color, PPTX_CHART_PALETTE[sIdx % PPTX_CHART_PALETTE.length])
            : PPTX_CHART_PALETTE[sIdx % PPTX_CHART_PALETTE.length];
          const pts = categories.map((_, cIdx) => ({
            x: plotX + (catCount === 1 ? plotW / 2 : (cIdx * plotW) / (catCount - 1)),
            y: plotY + plotH - (Math.max(0, s.values[cIdx] ?? 0) / maxVal) * plotH,
          }));
          for (let i = 0; i < pts.length - 1; i += 1) {
            shapeXmls.push(
              buildPptxConnectorXml({
                shapeId: nextId++,
                name: `${chartEl.id}-line-${sIdx}-${i}`,
                x1Emu: mapX(pts[i].x),
                y1Emu: mapY(pts[i].y),
                x2Emu: mapX(pts[i + 1].x),
                y2Emu: mapY(pts[i + 1].y),
                strokeHex: hex,
                strokeWidthPt: 2,
                prstGeom: 'straightConnector1',
              })
            );
          }
        });
      } else {
        const catCount = Math.max(1, categories.length);
        const sCount = Math.max(1, seriesList.length);
        const groupW = plotW / catCount;
        const barW = Math.max(4, (groupW * 0.74) / sCount - 2);
        categories.forEach((cat, cIdx) => {
          const gx = plotX + cIdx * groupW + groupW * 0.13;
          seriesList.forEach((s, sIdx) => {
            const val = Math.max(0, s.values[cIdx] ?? 0);
            const bh = Math.max(4, (val / maxVal) * plotH);
            const hex = s.color
              ? normalizeHex6(s.color, PPTX_CHART_PALETTE[sIdx % PPTX_CHART_PALETTE.length])
              : PPTX_CHART_PALETTE[sIdx % PPTX_CHART_PALETTE.length];
            shapeXmls.push(
              buildPptxShapeXml({
                shapeId: nextId++,
                name: `${chartEl.id}-bar-${cat}-${s.name}`,
                xEmu: mapX(gx + sIdx * (barW + 2)),
                yEmu: mapY(plotY + plotH - bh),
                wEmu: mapDim(barW),
                hEmu: mapDim(bh),
                prstGeom: 'rect',
                fillHex: hex,
                lines: [],
              })
            );
          });
        });
      }
    } else if (el.type === 'text') {
      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: el.id,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(el.width),
          hEmu: mapDim(el.height),
          prstGeom: 'rect',
          lines: formatInlineLatexPlainText(extractElementPlainText(el)).split(/\r?\n/),
          textHex: normalizeHex6(el.color, '0F172A'),
          fontSizePt: el.fontSize || 14,
          bold: el.fontWeight === 'bold',
          align: el.align === 'center' ? 'ctr' : el.align === 'right' ? 'r' : 'l',
        })
      );
    } else if (el.type === 'latex') {
      const mathReadable = latexToPlainText(el.latex) || el.latex;
      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: `LaTeX ${el.id}`,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(el.width),
          hEmu: mapDim(el.height),
          prstGeom: 'roundRect',
          fillHex: normalizeHex6(el.backgroundColor, 'FFFFFF'),
          strokeHex: normalizeHex6(el.borderColor, 'CBD5E1'),
          strokeWidthPt: 1.4,
          lines: [mathReadable],
          textHex: normalizeHex6(el.color, '0F172A'),
          fontSizePt: el.fontSize || 16,
          bold: true,
          align: 'ctr',
        })
      );
    } else if (el.type === 'image') {
      shapeXmls.push(
        buildPptxShapeXml({
          shapeId: nextId++,
          name: el.caption || el.resourceUri || el.id,
          xEmu: mapX(wx),
          yEmu: mapY(wy),
          wEmu: mapDim(el.width),
          hEmu: mapDim(el.height),
          prstGeom: 'roundRect',
          fillHex: 'F8FAFC',
          strokeHex: 'CBD5E1',
          strokeWidthPt: 1.2,
          lines: [el.caption || el.resourceUri || 'Resource'],
          textHex: '334155',
          fontSizePt: 10,
          bold: true,
          align: 'ctr',
        })
      );
    } else if (el.type === 'connector') {
      const conn = el as IBoardConnectorElement;
      const routed = computeBoardConnectorPath(conn, snapshot.elements);
      const pStart = routed.points[0] ?? { x: conn.x, y: conn.y };
      const pEnd = routed.points[routed.points.length - 1] ?? {
        x: conn.x + conn.width,
        y: conn.y + conn.height,
      };
      const connLabel =
        conn.connectorData?.labels && conn.connectorData.labels.length > 0
          ? extractConnectorLabelText(conn.connectorData.labels[0].content)
          : conn.label;
      shapeXmls.push(
        buildPptxConnectorXml({
          shapeId: nextId++,
          name: connLabel || conn.id,
          x1Emu: mapX(pStart.x),
          y1Emu: mapY(pStart.y),
          x2Emu: mapX(pEnd.x),
          y2Emu: mapY(pEnd.y),
          strokeHex: normalizeHex6(conn.stroke, '475569'),
          strokeWidthPt: conn.strokeWidth || 1.8,
          dashed: conn.dashed,
          hasStartArrow: Boolean(conn.startMarker && conn.startMarker !== 'none'),
          hasEndArrow: Boolean(conn.endMarker && conn.endMarker !== 'none'),
          prstGeom: conn.routeType === 'straight' ? 'straightConnector1' : 'bentConnector3',
        })
      );
      if (connLabel) {
        shapeXmls.push(
          buildPptxShapeXml({
            shapeId: nextId++,
            name: `${conn.id}-label`,
            xEmu: mapX(routed.labelPosition.x) - 360000,
            yEmu: mapY(routed.labelPosition.y) - 114300,
            wEmu: 720000,
            hEmu: 228600,
            prstGeom: 'roundRect',
            fillHex: 'FFFFFF',
            strokeHex: 'CBD5E1',
            strokeWidthPt: 0.75,
            lines: [connLabel],
            textHex: '334155',
            fontSizePt: 9,
            bold: true,
          })
        );
      }
    }
  }

  return [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
    '<p:cSld>',
    `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${normalizeHex6(snapshot.backgroundColor, 'F8FAFC')}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`,
    '<p:spTree>',
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>',
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>',
    ...shapeXmls,
    '</p:spTree>',
    '</p:cSld>',
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>',
    '</p:sld>',
  ].join('');
}

/**
 * Pure-TS OpenXML `.pptx` exporter turning each `Frame` (or the whole board) into
 * native PowerPoint slides with editable `<p:sp>` shapes, sticky notes, text, and `<p:cxnSp>` connectors.
 */
export function exportBoardToPptxBytes(
  rawSnapshot: IBoardUnitData,
  options?: IExportBoardPptxOptions
): Uint8Array {
  const snapshot = syncBoardSnapshotHierarchy(Tools.deepClone(rawSnapshot));
  const encoder = new TextEncoder();
  const orderedElements = (
    snapshot.elementOrder.length ? snapshot.elementOrder : Object.keys(snapshot.elements)
  )
    .map((id) => snapshot.elements[id])
    .filter((el): el is IBoardElement => Boolean(el && !el.hidden && !isElementConcealedByFrame(el, snapshot)));

  const frames =
    options?.mode === 'single'
      ? []
      : snapshot.frameOrder
          .map((fid) => snapshot.elements[fid])
          .filter((el): el is IBoardFrameElement => Boolean(el && el.type === 'frame' && !el.hidden));

  const slideXmlList: Array<{ xml: string; presenterNotes?: string }> = [];

  if (frames.length > 0) {
    for (const frame of frames) {
      const bounds: IBoardBounds = {
        x: frame.x,
        y: frame.y,
        width: Math.max(120, frame.width),
        height: Math.max(120, frame.height),
      };
      const scoped = frame.concealed
        ? []
        : orderedElements.filter((el) => {
            if (el.id === frame.id || el.type === 'frame') return false;
            if (el.frameId === frame.id) return true;
            const wPos = resolveElementWorldPosition(el, snapshot.elements);
            const cx = wPos.x + el.width / 2;
            const cy = wPos.y + el.height / 2;
            return (
              cx >= frame.x &&
              cx <= frame.x + frame.width &&
              cy >= frame.y &&
              cy <= frame.y + frame.height
            );
          });
      slideXmlList.push({
        xml: compileSlideXmlForBounds(frame.title, bounds, scoped, snapshot),
        presenterNotes: frame.presenterNotes,
      });
    }
  } else {
    const fullBounds = computeBoardBounds(snapshot, undefined, 32);
    slideXmlList.push({
      xml: compileSlideXmlForBounds(snapshot.name, fullBounds, orderedElements, snapshot),
    });
  }

  const slideContentTypes = slideXmlList
    .map(
      (_, i) =>
        `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    )
    .join('');

  const notesContentTypes = slideXmlList
    .map((item, i) =>
      item.presenterNotes && item.presenterNotes.trim().length > 0
        ? `<Override PartName="/ppt/notesSlides/notesSlide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`
        : ''
    )
    .join('');

  const contentTypesXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    slideContentTypes,
    notesContentTypes,
    '</Types>',
  ].join('');

  const rootRelsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>',
    '</Relationships>',
  ].join('');

  const slideIdEntries = slideXmlList
    .map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 3}"/>`)
    .join('');

  const presentationXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>',
    `<p:sldIdLst>${slideIdEntries}</p:sldIdLst>`,
    `<p:sldSz cx="${SLIDE_WIDTH_EMU}" cy="${SLIDE_HEIGHT_EMU}" type="screen16x9"/>`,
    '<p:notesSz cx="6858000" cy="9144000"/>',
    '</p:presentation>',
  ].join('');

  const presSlideRels = slideXmlList
    .map(
      (_, i) =>
        `<Relationship Id="rId${i + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`
    )
    .join('');

  const presentationRelsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
    presSlideRels,
    '</Relationships>',
  ].join('');

  const slideMasterXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
    '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>',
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
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="UniverBoardsTheme">',
    '<a:themeElements>',
    '<a:clrScheme name="Boards"><a:dk1><a:srgbClr val="0F172A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1E293B"/></a:dk2><a:lt2><a:srgbClr val="F8FAFC"/></a:lt2><a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="7C3AED"/></a:accent2><a:accent3><a:srgbClr val="059669"/></a:accent3><a:accent4><a:srgbClr val="EA580C"/></a:accent4><a:accent5><a:srgbClr val="DB2777"/></a:accent5><a:accent6><a:srgbClr val="0891B2"/></a:accent6><a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink></a:clrScheme>',
    '<a:fontScheme name="BoardsFont"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="PingFang SC"/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="PingFang SC"/><a:cs typeface=""/></a:minorFont></a:fontScheme>',
    '<a:fmtScheme name="BoardsFmt"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>',
    '</a:themeElements>',
    '</a:theme>',
  ].join('');

  const slideRelTemplate = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>',
    '</Relationships>',
  ].join('');

  const files: IZipFileEntry[] = [
    { name: '[Content_Types].xml', data: encoder.encode(contentTypesXml) },
    { name: '_rels/.rels', data: encoder.encode(rootRelsXml) },
    { name: 'ppt/presentation.xml', data: encoder.encode(presentationXml) },
    { name: 'ppt/_rels/presentation.xml.rels', data: encoder.encode(presentationRelsXml) },
    { name: 'ppt/slideMasters/slideMaster1.xml', data: encoder.encode(slideMasterXml) },
    { name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: encoder.encode(slideMasterRelsXml) },
    { name: 'ppt/slideLayouts/slideLayout1.xml', data: encoder.encode(slideLayoutXml) },
    { name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: encoder.encode(slideLayoutRelsXml) },
    { name: 'ppt/theme/theme1.xml', data: encoder.encode(themeXml) },
  ];

  slideXmlList.forEach((item, idx) => {
    const num = idx + 1;
    const hasNotes = Boolean(item.presenterNotes && item.presenterNotes.trim().length > 0);
    files.push({ name: `ppt/slides/slide${num}.xml`, data: encoder.encode(item.xml) });

    if (hasNotes) {
      const slideRelWithNotes = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>',
        `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${num}.xml"/>`,
        '</Relationships>',
      ].join('');
      files.push({
        name: `ppt/slides/_rels/slide${num}.xml.rels`,
        data: encoder.encode(slideRelWithNotes),
      });

      const noteLines = item.presenterNotes!.split(/\r?\n/);
      const noteParagraphs = noteLines
        .map((line) => `<a:p><a:r><a:rPr lang="zh-CN" sz="1200"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`)
        .join('');
      const notesXml = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
        '<p:cSld><p:spTree>',
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>',
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>',
        `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${noteParagraphs}</p:txBody></p:sp>`,
        '</p:spTree></p:cSld>',
        '</p:notes>',
      ].join('');
      const notesRelXml = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${num}.xml"/>`,
        '</Relationships>',
      ].join('');
      files.push({
        name: `ppt/notesSlides/notesSlide${num}.xml`,
        data: encoder.encode(notesXml),
      });
      files.push({
        name: `ppt/notesSlides/_rels/notesSlide${num}.xml.rels`,
        data: encoder.encode(notesRelXml),
      });
    } else {
      files.push({
        name: `ppt/slides/_rels/slide${num}.xml.rels`,
        data: encoder.encode(slideRelTemplate),
      });
    }
  });

  return buildStoreZipArchive(files);
}
