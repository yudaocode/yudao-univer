import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type ISectionBreak,
  type ITableCell,
  type ITableRow,
  type ITextRun,
  NumberUnitType,
  TableRowHeightRule,
  Tools,
} from '@univerjs/core';
import { exportDocToPdfBytes } from '../exporter/doc-pdf-exporter';
import { exportDocHtmlString, exportDocxBytes } from '../exporter/docx-exporter';
import type {
  DocCaptionCategory,
  DocFieldType,
  DocMailMergeBatchFormat,
  DocSmartArtLayout,
  IDocBuildingBlockEntry,
  IDocCaptionEntry,
  IDocCitationSource,
  IDocFieldContext,
  IDocFieldEntry,
  IDocImageTransformSpec,
  IDocMailMergeBatchResultItem,
  IDocSmartArtNode,
  IDocSmartArtSpec,
} from '../types/doc-sdt';
import { encodeUtf8Base64DataUri, insertInlineDrawingIntoSnapshot } from './doc-medical-and-blocks';
import {
  evaluateComputedSdtControlsInPlace,
  evaluateDocTableFormulas,
  fillDatasetIntoDocSnapshot,
  insertSdtControlIntoBody,
  normalizeDocDrawingsAndPluginResource,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  resolveSegmentBodyInSnapshot,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
  writeSegmentBodyInSnapshot,
} from './doc-sdt-utils';
import {
  clampSafeInsertOffset,
  listDocBookmarks,
  recalculateInlineFormulasInPlace,
  spliceMultiParagraphBodySpan,
} from './doc-v204-enhancements';

function escapeSvgText(raw: string): string {
  return String(raw ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

// ============================================================================
// 1. Image Crop, Rotation & Text-Wrap Transform
// ============================================================================

export function updateDocImageTransformInSnapshot(
  sourceSnapshot: IDocumentData,
  drawingId: string,
  spec: IDocImageTransformSpec
): IDocumentData | null {
  if (!drawingId) return null;
  const existingDrw = (sourceSnapshot.drawings as Record<string, any> | undefined)?.[drawingId];
  const hasBlock = (sourceSnapshot.body?.customBlocks ?? []).some((b) => b.blockId === drawingId);
  if (!existingDrw && !hasBlock) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const prevTransform = meta.imageTransforms?.[drawingId] ?? existingDrw?.yudaoTransform ?? {};

  const mergedTransform: IDocImageTransformSpec = {
    ...Tools.deepClone(prevTransform),
    ...Tools.deepClone(spec),
    ...(spec.crop
      ? {
          crop: {
            left: Number(spec.crop.left) || 0,
            top: Number(spec.crop.top) || 0,
            right: Number(spec.crop.right) || 0,
            bottom: Number(spec.crop.bottom) || 0,
          },
        }
      : prevTransform.crop
        ? { crop: Tools.deepClone(prevTransform.crop) }
        : {}),
  };

  if (!nextSnapshot.drawings) {
    nextSnapshot.drawings = {};
  }
  const drwMap = nextSnapshot.drawings as Record<string, any>;
  if (!drwMap[drawingId]) {
    drwMap[drawingId] = {
      drawingId,
      drawingType: 0,
      docTransform: { size: { width: 140, height: 90 } },
    };
  }
  const drw = drwMap[drawingId];
  drw.yudaoTransform = Tools.deepClone(mergedTransform);
  if (typeof mergedTransform.rotationDeg === 'number') {
    drw.docTransform = {
      ...(drw.docTransform ?? {}),
      angle: mergedTransform.rotationDeg,
    };
    drw.transform = {
      ...(drw.transform ?? {}),
      angle: mergedTransform.rotationDeg,
    };
  }
  if (mergedTransform.wrapType) {
    drw.wrapType = mergedTransform.wrapType;
  }

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    imageTransforms: {
      ...(meta.imageTransforms ?? {}),
      [drawingId]: mergedTransform,
    },
  });
  normalizeDocDrawingsAndPluginResource(nextSnapshot);

  return nextSnapshot;
}

export function getDocImageTransformFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined,
  drawingId: string
): IDocImageTransformSpec | undefined {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (meta.imageTransforms?.[drawingId]) {
    return Tools.deepClone(meta.imageTransforms[drawingId]);
  }
  const drw = (snapshot?.drawings as Record<string, any> | undefined)?.[drawingId];
  if (drw?.yudaoTransform) {
    return Tools.deepClone(drw.yudaoTransform);
  }
  return undefined;
}

// ============================================================================
// 2. SmartArt Structured Diagrams (`process | hierarchy | cycle | pyramid | matrix`)
// ============================================================================

const SMARTART_FILLS = ['#F3F5FF', '#E9EDFF', '#F9FAFB', '#EEEFF1'];
const SMARTART_BORDERS = ['#2C53F1', '#D2DAFA', '#7D8698', '#4E5565'];

export function renderSmartArtSvg(spec: IDocSmartArtSpec): string {
  const layout: DocSmartArtLayout = spec.layout ?? 'process';
  const nodes: IDocSmartArtNode[] =
    spec.nodes && spec.nodes.length > 0
      ? spec.nodes
      : [
          { id: 'n1', label: '步骤一' },
          { id: 'n2', label: '步骤二' },
          { id: 'n3', label: '步骤三' },
        ];
  const width = Math.max(240, Math.round(spec.width ?? 420));
  const height = Math.max(140, Math.round(spec.height ?? (layout === 'process' ? 150 : 210)));
  const hasTitle = Boolean(spec.title?.trim());
  const topOffset = hasTitle ? 32 : 14;
  const plotH = height - topOffset - 14;
  const parts: string[] = [];

  // Crisp outer card in Univer `defaultTheme` neutral palette
  parts.push(
    `<rect x="1" y="1" width="${width - 2}" height="${height - 2}" rx="8" fill="#FFFFFF" stroke="#E3E5EA" stroke-width="1"/>`
  );
  if (hasTitle) {
    parts.push(
      `<text x="16" y="22" fill="#1B1C1F" font-size="12" font-weight="700" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(spec.title!.trim())}</text>`
    );
  }

  if (layout === 'process') {
    const n = nodes.length;
    const padX = 16;
    const arrowGap = n > 1 ? 20 : 0;
    const boxW = Math.max(54, Math.floor((width - padX * 2 - arrowGap * (n - 1)) / Math.max(1, n)));
    const boxH = Math.min(76, Math.max(48, plotH - 16));
    const boxY = topOffset + Math.floor((plotH - boxH) / 2);

    nodes.forEach((node, idx) => {
      const bx = padX + idx * (boxW + arrowGap);
      const fill = idx === 0 ? '#F3F5FF' : SMARTART_FILLS[idx % SMARTART_FILLS.length];
      const stroke = idx === 0 ? '#2C53F1' : '#D2DAFA';
      parts.push(
        `<rect x="${bx}" y="${boxY}" width="${boxW}" height="${boxH}" rx="6" fill="${fill}" stroke="${stroke}" stroke-width="1.2"/>`
      );
      parts.push(
        `<rect x="${bx}" y="${boxY}" width="${boxW}" height="4" rx="2" fill="#2C53F1"/>`
      );
      const labelY = node.subLabel ? boxY + boxH * 0.44 : boxY + boxH * 0.56;
      parts.push(
        `<text x="${bx + boxW / 2}" y="${Math.round(labelY)}" text-anchor="middle" fill="#1B1C1F" font-size="11" font-weight="600" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(node.label)}</text>`
      );
      if (node.subLabel) {
        parts.push(
          `<text x="${bx + boxW / 2}" y="${Math.round(boxY + boxH * 0.72)}" text-anchor="middle" fill="#4E5565" font-size="9.5" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(node.subLabel)}</text>`
        );
      }
      if (idx < n - 1) {
        const ax1 = bx + boxW + 3;
        const ax2 = bx + boxW + arrowGap - 4;
        const ay = boxY + boxH / 2;
        parts.push(
          `<line x1="${ax1}" y1="${ay}" x2="${ax2}" y2="${ay}" stroke="#2C53F1" stroke-width="1.5"/>`
        );
        parts.push(
          `<polygon points="${ax2 + 3},${ay} ${ax2 - 3},${ay - 3.5} ${ax2 - 3},${ay + 3.5}" fill="#2C53F1"/>`
        );
      }
    });
  } else if (layout === 'hierarchy') {
    const idSet = new Set(nodes.map((n) => n.id));
    const roots = nodes.filter((n) => !n.parentId || !idSet.has(n.parentId));
    const effectiveRoot = roots[0] ?? nodes[0];
    const children =
      roots.length === nodes.length && nodes.length > 1
        ? nodes.slice(1)
        : nodes.filter((n) => n.id !== effectiveRoot.id && (!n.parentId || n.parentId === effectiveRoot.id));
    const grandchildren = nodes.filter(
      (n) => n.id !== effectiveRoot.id && !children.some((c) => c.id === n.id)
    );

    const rootW = Math.min(150, width - 40);
    const rootH = 38;
    const rootX = (width - rootW) / 2;
    const rootY = topOffset + 4;

    parts.push(
      `<rect x="${rootX}" y="${rootY}" width="${rootW}" height="${rootH}" rx="6" fill="#2C53F1" stroke="#2C53F1" stroke-width="1"/>`
    );
    parts.push(
      `<text x="${width / 2}" y="${rootY + (effectiveRoot.subLabel ? 16 : 23)}" text-anchor="middle" fill="#FFFFFF" font-size="11" font-weight="600" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(effectiveRoot.label)}</text>`
    );
    if (effectiveRoot.subLabel) {
      parts.push(
        `<text x="${width / 2}" y="${rootY + 30}" text-anchor="middle" fill="#E9EDFF" font-size="9" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(effectiveRoot.subLabel)}</text>`
      );
    }

    const tier2 = children.length > 0 ? children : grandchildren;
    if (tier2.length > 0) {
      const gap = 12;
      const pad = 18;
      const cw = Math.max(58, Math.floor((width - pad * 2 - gap * (tier2.length - 1)) / tier2.length));
      const ch = 40;
      const cy = rootY + rootH + (grandchildren.length > 0 && children.length > 0 ? 26 : 36);
      const midBusY = Math.round((rootY + rootH + cy) / 2);

      parts.push(
        `<line x1="${width / 2}" y1="${rootY + rootH}" x2="${width / 2}" y2="${midBusY}" stroke="#7D8698" stroke-width="1.3"/>`
      );
      if (tier2.length > 1) {
        const firstCx = pad + cw / 2;
        const lastCx = pad + (tier2.length - 1) * (cw + gap) + cw / 2;
        parts.push(
          `<line x1="${firstCx}" y1="${midBusY}" x2="${lastCx}" y2="${midBusY}" stroke="#7D8698" stroke-width="1.3"/>`
        );
      }

      tier2.forEach((child, idx) => {
        const cx = pad + idx * (cw + gap);
        const centerX = cx + cw / 2;
        parts.push(
          `<line x1="${centerX}" y1="${midBusY}" x2="${centerX}" y2="${cy}" stroke="#7D8698" stroke-width="1.3"/>`
        );
        parts.push(
          `<rect x="${cx}" y="${cy}" width="${cw}" height="${ch}" rx="5" fill="#F3F5FF" stroke="#D2DAFA" stroke-width="1.2"/>`
        );
        parts.push(
          `<text x="${centerX}" y="${cy + (child.subLabel ? 17 : 24)}" text-anchor="middle" fill="#1B1C1F" font-size="10.5" font-weight="600" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(child.label)}</text>`
        );
        if (child.subLabel) {
          parts.push(
            `<text x="${centerX}" y="${cy + 31}" text-anchor="middle" fill="#4E5565" font-size="8.5" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(child.subLabel)}</text>`
          );
        }
      });

      if (grandchildren.length > 0 && children.length > 0) {
        const gGap = 10;
        const gw = Math.max(
          52,
          Math.floor((width - pad * 2 - gGap * (grandchildren.length - 1)) / grandchildren.length)
        );
        const gh = 32;
        const gy = Math.min(height - gh - 8, cy + ch + 22);
        grandchildren.forEach((gc, gIdx) => {
          const gx = pad + gIdx * (gw + gGap);
          const gCenterX = gx + gw / 2;
          parts.push(
            `<line x1="${gCenterX}" y1="${cy + ch}" x2="${gCenterX}" y2="${gy}" stroke="#E3E5EA" stroke-width="1.1"/>`
          );
          parts.push(
            `<rect x="${gx}" y="${gy}" width="${gw}" height="${gh}" rx="4" fill="#F9FAFB" stroke="#E3E5EA" stroke-width="1"/>`
          );
          parts.push(
            `<text x="${gCenterX}" y="${gy + 20}" text-anchor="middle" fill="#31363F" font-size="9.5" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(gc.label)}</text>`
          );
        });
      }
    }
  } else if (layout === 'cycle') {
    const cx = width / 2;
    const cy = topOffset + plotH / 2;
    const orbitR = Math.max(36, Math.min(width * 0.3, plotH * 0.34));
    parts.push(
      `<circle cx="${cx}" cy="${cy}" r="${orbitR}" fill="none" stroke="#D2DAFA" stroke-width="2" stroke-dasharray="5,3"/>`
    );
    const n = nodes.length;
    const nodeW = 86;
    const nodeH = 36;
    nodes.forEach((node, idx) => {
      const angle = -Math.PI / 2 + (idx * 2 * Math.PI) / Math.max(1, n);
      const nx = cx + orbitR * Math.cos(angle) - nodeW / 2;
      const ny = cy + orbitR * Math.sin(angle) - nodeH / 2;
      parts.push(
        `<rect x="${nx.toFixed(1)}" y="${ny.toFixed(1)}" width="${nodeW}" height="${nodeH}" rx="18" fill="${idx === 0 ? '#2C53F1' : '#F3F5FF'}" stroke="#2C53F1" stroke-width="1.2"/>`
      );
      parts.push(
        `<text x="${(nx + nodeW / 2).toFixed(1)}" y="${(ny + (node.subLabel ? 15 : 22)).toFixed(1)}" text-anchor="middle" fill="${idx === 0 ? '#FFFFFF' : '#1B1C1F'}" font-size="10" font-weight="600" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(node.label)}</text>`
      );
      if (node.subLabel) {
        parts.push(
          `<text x="${(nx + nodeW / 2).toFixed(1)}" y="${(ny + 28).toFixed(1)}" text-anchor="middle" fill="${idx === 0 ? '#E9EDFF' : '#4E5565'}" font-size="8.5" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(node.subLabel)}</text>`
        );
      }
    });
  } else if (layout === 'pyramid') {
    const n = nodes.length;
    const tierGap = 4;
    const tierH = Math.max(22, Math.floor((plotH - tierGap * (n - 1)) / Math.max(1, n)));
    const topWidth = Math.max(84, width * 0.24);
    const bottomWidth = width - 44;

    nodes.forEach((node, idx) => {
      const ratioTop = n <= 1 ? 0.4 : idx / n;
      const ratioBot = n <= 1 ? 1 : (idx + 1) / n;
      const w1 = topWidth + (bottomWidth - topWidth) * ratioTop;
      const w2 = topWidth + (bottomWidth - topWidth) * ratioBot;
      const y1 = topOffset + idx * (tierH + tierGap);
      const y2 = y1 + tierH;
      const x1L = (width - w1) / 2;
      const x1R = x1L + w1;
      const x2L = (width - w2) / 2;
      const x2R = x2L + w2;
      const fill = idx === 0 ? '#2C53F1' : SMARTART_FILLS[idx % SMARTART_FILLS.length];
      const stroke = idx === 0 ? '#2C53F1' : SMARTART_BORDERS[idx % SMARTART_BORDERS.length];
      const textFill = idx === 0 ? '#FFFFFF' : '#1B1C1F';

      parts.push(
        `<polygon points="${x1L.toFixed(1)},${y1} ${x1R.toFixed(1)},${y1} ${x2R.toFixed(1)},${y2} ${x2L.toFixed(1)},${y2}" fill="${fill}" stroke="${stroke}" stroke-width="1.1"/>`
      );
      const labelText = node.subLabel ? `${node.label} · ${node.subLabel}` : node.label;
      parts.push(
        `<text x="${width / 2}" y="${Math.round((y1 + y2) / 2 + 4)}" text-anchor="middle" fill="${textFill}" font-size="10.5" font-weight="600" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(labelText)}</text>`
      );
    });
  } else {
    // `'matrix'` (2-column structured quadrant grid)
    const cols = 2;
    const rows = Math.max(1, Math.ceil(nodes.length / cols));
    const padX = 18;
    const gap = 10;
    const cellW = Math.floor((width - padX * 2 - gap) / cols);
    const cellH = Math.max(38, Math.floor((plotH - gap * (rows - 1)) / rows));

    nodes.forEach((node, idx) => {
      const r = Math.floor(idx / cols);
      const c = idx % cols;
      const cx = padX + c * (cellW + gap);
      const cy = topOffset + r * (cellH + gap);
      const fill = SMARTART_FILLS[idx % SMARTART_FILLS.length];
      const bdr = idx === 0 ? '#2C53F1' : '#D2DAFA';
      parts.push(
        `<rect x="${cx}" y="${cy}" width="${cellW}" height="${cellH}" rx="6" fill="${fill}" stroke="${bdr}" stroke-width="1.2"/>`
      );
      parts.push(
        `<text x="${cx + 12}" y="${cy + (node.subLabel ? 20 : Math.round(cellH / 2 + 4))}" fill="#1B1C1F" font-size="11" font-weight="600" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(node.label)}</text>`
      );
      if (node.subLabel) {
        parts.push(
          `<text x="${cx + 12}" y="${cy + 36}" fill="#4E5565" font-size="9.5" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(node.subLabel)}</text>`
        );
      }
    });
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" width="${width}" height="${height}" data-smartart-layout="${layout}">${parts.join('')}</svg>`;
}

export function renderSmartArtToSvgDataUri(spec: IDocSmartArtSpec): {
  svg: string;
  dataUri: string;
  widthPt: number;
  heightPt: number;
} {
  const widthPt = Math.max(240, Math.round(spec.width ?? 420));
  const heightPt = Math.max(
    140,
    Math.round(spec.height ?? ((spec.layout ?? 'process') === 'process' ? 150 : 210))
  );
  const svg = renderSmartArtSvg({ ...spec, width: widthPt, height: heightPt });
  return {
    svg,
    dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
    widthPt,
    heightPt,
  };
}

export function attachSmartArtMetaRangeOnBody(
  body: IDocumentBody,
  blockId: string,
  insertOffset: number,
  spec: IDocSmartArtSpec & { id: string }
): void {
  if (!body.customRanges) body.customRanges = [];
  const metaRangeId = `drw_meta_${blockId}`;
  body.customRanges = body.customRanges.filter((r) => r.rangeId !== metaRangeId);
  body.customRanges.push({
    rangeId: metaRangeId,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: insertOffset,
    endIndex: insertOffset,
    wholeEntity: true,
    properties: {
      yudaoBlockKind: 'smartArt',
      blockId,
      spec: Tools.deepClone(spec),
    },
  });
  body.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
}

export function insertSmartArtIntoSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocSmartArtSpec,
  offset?: number
): { snapshot: IDocumentData; smartArt: IDocSmartArtSpec & { id: string }; endOffset: number } | null {
  if (!sourceSnapshot.body) return null;
  const id = spec.id || `smartart_${generateRandomId(6)}`;
  const fullSpec: IDocSmartArtSpec & { id: string } = {
    ...Tools.deepClone(spec),
    id,
    layout: spec.layout ?? 'process',
    nodes: spec.nodes ?? [],
  };
  const rendered = renderSmartArtToSvgDataUri(fullSpec);
  const inserted = insertInlineDrawingIntoSnapshot(sourceSnapshot, {
    offset,
    blockId: id,
    dataUri: rendered.dataUri,
    widthPt: rendered.widthPt,
    heightPt: rendered.heightPt,
    title: fullSpec.title || `SmartArt_${fullSpec.layout}`,
  });

  attachSmartArtMetaRangeOnBody(inserted.snapshot.body!, id, inserted.insertOffset, fullSpec);

  const meta = readDocTemplateMetadataFromSnapshot(inserted.snapshot);
  writeDocTemplateMetadataToSnapshot(inserted.snapshot, {
    ...meta,
    smartArts: {
      ...(meta.smartArts ?? {}),
      [id]: fullSpec,
    },
  });

  return {
    snapshot: inserted.snapshot,
    smartArt: fullSpec,
    endOffset: inserted.endOffset,
  };
}

export function updateSmartArtInSnapshot(
  sourceSnapshot: IDocumentData,
  id: string,
  patch: Partial<IDocSmartArtSpec>
): { snapshot: IDocumentData; smartArt: IDocSmartArtSpec & { id: string } } | null {
  const body = sourceSnapshot.body;
  if (!body || !id) return null;

  const currentList = listLiveSmartArts(sourceSnapshot);
  const existing = currentList.find((s) => s.id === id);
  const blk = (body.customBlocks ?? []).find((b) => b.blockId === id);
  if (!existing && !blk) return null;

  const merged: IDocSmartArtSpec & { id: string } = {
    ...(existing ?? { id, layout: 'process', nodes: [] }),
    ...Tools.deepClone(patch),
    id,
  };
  const rendered = renderSmartArtToSvgDataUri(merged);
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const drw = (nextSnapshot.drawings as Record<string, any> | undefined)?.[id];
  if (drw) {
    drw.source = rendered.dataUri;
    drw.title = merged.title || `SmartArt_${merged.layout}`;
    drw.transform = {
      ...(drw.transform ?? {}),
      width: rendered.widthPt,
      height: rendered.heightPt,
    };
    drw.docTransform = {
      ...(drw.docTransform ?? {}),
      size: { width: rendered.widthPt, height: rendered.heightPt },
    };
  }
  if (blk && nextSnapshot.body) {
    attachSmartArtMetaRangeOnBody(nextSnapshot.body, id, blk.startIndex, merged);
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    smartArts: {
      ...(meta.smartArts ?? {}),
      [id]: merged,
    },
  });

  return { snapshot: nextSnapshot, smartArt: merged };
}

export function listLiveSmartArts(
  snapshot: Partial<IDocumentData> | null | undefined
): Array<IDocSmartArtSpec & { id: string }> {
  const body = snapshot?.body;
  const liveBlockIds = new Set((body?.customBlocks ?? []).map((b) => b.blockId));
  const fromRanges = new Map<string, { order: number; spec: IDocSmartArtSpec & { id: string } }>();

  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'smartArt' && props.blockId && props.spec) {
      if (liveBlockIds.has(props.blockId)) {
        fromRanges.set(props.blockId, {
          order: r.startIndex,
          spec: { ...(Tools.deepClone(props.spec) as IDocSmartArtSpec), id: props.blockId },
        });
      }
    }
  }

  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  for (const [id, spec] of Object.entries(meta.smartArts ?? {})) {
    if (!fromRanges.has(id) && (liveBlockIds.size === 0 || liveBlockIds.has(id))) {
      const blk = (body?.customBlocks ?? []).find((b) => b.blockId === id);
      fromRanges.set(id, { order: blk?.startIndex ?? 999999, spec: { ...Tools.deepClone(spec), id } });
    }
  }

  return Array.from(fromRanges.values())
    .sort((a, b) => a.order - b.order)
    .map((x) => x.spec);
}

// ============================================================================
// 3. Programmatic Document Table Manipulation (Row/Col Insert/Delete + Merge/Split)
// ============================================================================

function makeDefaultTableCell(): ITableCell {
  const border = {
    color: { rgb: '#E3E5EA' },
    width: { v: 1, u: NumberUnitType.POINT },
  };
  return {
    margin: {
      start: { v: 8, u: NumberUnitType.POINT },
      end: { v: 8, u: NumberUnitType.POINT },
      top: { v: 4, u: NumberUnitType.POINT },
      bottom: { v: 4, u: NumberUnitType.POINT },
    },
    rowSpan: 1,
    columnSpan: 1,
    borderTop: border,
    borderBottom: border,
    borderLeft: border,
    borderRight: border,
  };
}

function shiftBodyAfterTableDelta(
  body: IDocumentBody,
  tableIndex: number,
  changeOffset: number,
  oldLen: number,
  delta: number,
  addedParas: IParagraph[] = [],
  addedSections: ISectionBreak[] = []
): void {
  const regionEnd = changeOffset + oldLen;

  body.paragraphs = [
    ...(body.paragraphs ?? []).filter((p) => p.startIndex < changeOffset),
    ...addedParas,
    ...(body.paragraphs ?? [])
      .filter((p) => p.startIndex >= regionEnd)
      .map((p) => ({ ...p, startIndex: p.startIndex + delta })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  body.sectionBreaks = [
    ...(body.sectionBreaks ?? []).filter((s) => s.startIndex < changeOffset),
    ...addedSections,
    ...(body.sectionBreaks ?? [])
      .filter((s) => s.startIndex >= regionEnd)
      .map((s) => ({ ...s, startIndex: s.startIndex + delta })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  if (body.customBlocks) {
    body.customBlocks = body.customBlocks
      .filter((b) => b.startIndex < changeOffset || b.startIndex >= regionEnd)
      .map((b) => (b.startIndex >= regionEnd ? { ...b, startIndex: b.startIndex + delta } : b));
  }

  if (body.customRanges) {
    body.customRanges = body.customRanges
      .filter((r) => r.endIndex < changeOffset || r.startIndex >= regionEnd)
      .map((r) =>
        r.startIndex >= regionEnd
          ? { ...r, startIndex: r.startIndex + delta, endIndex: r.endIndex + delta }
          : r
      );
  }

  if (body.textRuns) {
    const nextRuns: ITextRun[] = [];
    for (const tr of body.textRuns) {
      if (tr.ed <= changeOffset) {
        nextRuns.push(tr);
      } else if (tr.st >= regionEnd) {
        nextRuns.push({ ...tr, st: tr.st + delta, ed: tr.ed + delta });
      } else {
        if (tr.st < changeOffset) nextRuns.push({ ...tr, ed: changeOffset });
        if (tr.ed > regionEnd) {
          nextRuns.push({ ...tr, st: changeOffset + oldLen + delta, ed: tr.ed + delta });
        }
      }
    }
    body.textRuns = nextRuns.filter((r) => r.ed > r.st).sort((a, b) => a.st - b.st || a.ed - b.ed);
  }

  if (body.tables) {
    body.tables = body.tables.map((t, idx) => {
      if (idx === tableIndex) {
        return { ...t, endIndex: t.endIndex + delta };
      }
      if (t.startIndex >= regionEnd) {
        return { ...t, startIndex: t.startIndex + delta, endIndex: t.endIndex + delta };
      }
      return t;
    });
  }
}

export function insertDocTableRowInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndex: number,
  rowIndex: number,
  position: 'above' | 'below' = 'below'
): IDocumentData | null {
  const body = sourceSnapshot.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef) return null;

  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  if (parsedRows.length === 0) return null;

  const clampedRow = Math.max(0, Math.min(rowIndex, parsedRows.length - 1));
  const targetSpan = parsedRows[clampedRow];
  const insertAt = position === 'above' ? targetSpan.rowStart : targetSpan.rowEndInclusive + 1;
  const targetRowIdx = position === 'above' ? clampedRow : clampedRow + 1;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const tblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  const colCount = Math.max(
    1,
    tblDef?.tableColumns?.length || 0,
    targetSpan.cells.length
  );

  let rowStream: string = DataStreamTreeTokenType.TABLE_ROW_START;
  const addedParas: IParagraph[] = [];
  const addedSections: ISectionBreak[] = [];

  for (let c = 0; c < colCount; c++) {
    rowStream += DataStreamTreeTokenType.TABLE_CELL_START;
    const pPos = insertAt + rowStream.length;
    rowStream += DataStreamTreeTokenType.PARAGRAPH;
    addedParas.push({ startIndex: pPos, paragraphId: `p_insr_${generateRandomId(6)}` });
    const sPos = insertAt + rowStream.length;
    rowStream += DataStreamTreeTokenType.SECTION_BREAK;
    addedSections.push({ startIndex: sPos, sectionId: `s_insr_${generateRandomId(6)}` });
    rowStream += DataStreamTreeTokenType.TABLE_CELL_END;
  }
  rowStream += DataStreamTreeTokenType.TABLE_ROW_END;

  nextBody.dataStream =
    nextBody.dataStream.slice(0, insertAt) + rowStream + nextBody.dataStream.slice(insertAt);
  shiftBodyAfterTableDelta(nextBody, tableIndex, insertAt, 0, rowStream.length, addedParas, addedSections);

  if (tblDef?.tableRows) {
    const newRowDef: ITableRow = {
      tableCells: Array.from({ length: colCount }, () => makeDefaultTableCell()),
      trHeight: {
        val: { v: 24, u: NumberUnitType.POINT },
        hRule: TableRowHeightRule.AT_LEAST,
      },
      isFirstRow: targetRowIdx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      repeatHeaderRow: BooleanNumber.FALSE,
    };
    tblDef.tableRows.splice(targetRowIdx, 0, newRowDef);
    tblDef.tableRows = tblDef.tableRows.map((r, idx) => ({
      ...r,
      isFirstRow: idx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    }));
  }

  return nextSnapshot;
}

export function deleteDocTableRowInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndex: number,
  rowIndex: number
): IDocumentData | null {
  const body = sourceSnapshot.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef) return null;

  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  if (rowIndex < 0 || rowIndex >= parsedRows.length) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;

  // If deleting the sole remaining row, remove the entire table cleanly
  if (parsedRows.length === 1) {
    const rmStart = tblRef.startIndex;
    const rmLen = tblRef.endIndex - tblRef.startIndex;
    nextBody.dataStream =
      nextBody.dataStream.slice(0, rmStart) + nextBody.dataStream.slice(tblRef.endIndex);
    shiftBodyAfterTableDelta(nextBody, tableIndex, rmStart, rmLen, -rmLen);
    nextBody.tables = (nextBody.tables ?? []).filter((_, idx) => idx !== tableIndex);
    if (nextSnapshot.tableSource) {
      delete nextSnapshot.tableSource[tblRef.tableId];
    }
    return nextSnapshot;
  }

  const targetSpan = parsedRows[rowIndex];
  const rmStart = targetSpan.rowStart;
  const rmLen = targetSpan.rowEndInclusive - targetSpan.rowStart + 1;
  nextBody.dataStream =
    nextBody.dataStream.slice(0, rmStart) + nextBody.dataStream.slice(targetSpan.rowEndInclusive + 1);
  shiftBodyAfterTableDelta(nextBody, tableIndex, rmStart, rmLen, -rmLen);

  const tblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  if (tblDef?.tableRows && rowIndex < tblDef.tableRows.length) {
    tblDef.tableRows.splice(rowIndex, 1);
    tblDef.tableRows = tblDef.tableRows.map((r, idx) => ({
      ...r,
      isFirstRow: idx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    }));
  }

  return nextSnapshot;
}

export function insertDocTableColumnInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndex: number,
  colIndex: number,
  position: 'left' | 'right' = 'right'
): IDocumentData | null {
  const body = sourceSnapshot.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef) return null;

  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  if (parsedRows.length === 0) return null;

  const curColCount = Math.max(1, ...parsedRows.map((r) => r.cells.length));
  const clampedCol = Math.max(0, Math.min(colIndex, curColCount - 1));
  const insertColIdx = position === 'left' ? clampedCol : clampedCol + 1;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;

  // Insert one cell per row from bottom row to top row so earlier row offsets stay stable
  for (let rIdx = parsedRows.length - 1; rIdx >= 0; rIdx--) {
    const rSpan = parsedRows[rIdx];
    const refCell = rSpan.cells[Math.min(clampedCol, rSpan.cells.length - 1)];
    const insertAt = position === 'left' ? refCell.cellStart : refCell.cellEndInclusive + 1;

    const cellStream =
      DataStreamTreeTokenType.TABLE_CELL_START +
      DataStreamTreeTokenType.PARAGRAPH +
      DataStreamTreeTokenType.SECTION_BREAK +
      DataStreamTreeTokenType.TABLE_CELL_END;
    const pPos = insertAt + 1;
    const sPos = insertAt + 2;

    nextBody.dataStream =
      nextBody.dataStream.slice(0, insertAt) + cellStream + nextBody.dataStream.slice(insertAt);
    shiftBodyAfterTableDelta(
      nextBody,
      tableIndex,
      insertAt,
      0,
      cellStream.length,
      [{ startIndex: pPos, paragraphId: `p_insc_${generateRandomId(6)}` }],
      [{ startIndex: sPos, sectionId: `s_insc_${generateRandomId(6)}` }]
    );
  }

  const tblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  if (tblDef) {
    const nextColCount = curColCount + 1;
    const colW = Math.max(48, Math.floor(460 / nextColCount));
    if (tblDef.tableColumns) {
      tblDef.tableColumns.splice(insertColIdx, 0, {
        size: { width: { v: colW, u: NumberUnitType.POINT }, type: 0 as any },
      });
      tblDef.tableColumns = tblDef.tableColumns.map((c) => ({
        ...c,
        size: { width: { v: colW, u: NumberUnitType.POINT }, type: 0 as any },
      }));
    }
    if (tblDef.tableRows) {
      for (const row of tblDef.tableRows) {
        row.tableCells.splice(insertColIdx, 0, makeDefaultTableCell());
      }
    }
  }

  return nextSnapshot;
}

export function deleteDocTableColumnInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndex: number,
  colIndex: number
): IDocumentData | null {
  const body = sourceSnapshot.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef) return null;

  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  if (parsedRows.length === 0) return null;

  const curColCount = Math.max(1, ...parsedRows.map((r) => r.cells.length));
  if (colIndex < 0 || colIndex >= curColCount) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;

  if (curColCount === 1) {
    const rmStart = tblRef.startIndex;
    const rmLen = tblRef.endIndex - tblRef.startIndex;
    nextBody.dataStream =
      nextBody.dataStream.slice(0, rmStart) + nextBody.dataStream.slice(tblRef.endIndex);
    shiftBodyAfterTableDelta(nextBody, tableIndex, rmStart, rmLen, -rmLen);
    nextBody.tables = (nextBody.tables ?? []).filter((_, idx) => idx !== tableIndex);
    if (nextSnapshot.tableSource) {
      delete nextSnapshot.tableSource[tblRef.tableId];
    }
    return nextSnapshot;
  }

  for (let rIdx = parsedRows.length - 1; rIdx >= 0; rIdx--) {
    const rSpan = parsedRows[rIdx];
    const targetCell = rSpan.cells[colIndex];
    if (!targetCell) continue;
    const rmStart = targetCell.cellStart;
    const rmLen = targetCell.cellEndInclusive - targetCell.cellStart + 1;
    nextBody.dataStream =
      nextBody.dataStream.slice(0, rmStart) + nextBody.dataStream.slice(targetCell.cellEndInclusive + 1);
    shiftBodyAfterTableDelta(nextBody, tableIndex, rmStart, rmLen, -rmLen);
  }

  const tblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  if (tblDef) {
    if (tblDef.tableColumns && colIndex < tblDef.tableColumns.length) {
      tblDef.tableColumns.splice(colIndex, 1);
    }
    if (tblDef.tableRows) {
      for (const row of tblDef.tableRows) {
        if (colIndex < row.tableCells.length) {
          row.tableCells.splice(colIndex, 1);
        }
      }
    }
  }

  return nextSnapshot;
}

export function findMergedMasterInTableRows(
  tableRows: ITableRow[] | undefined,
  row: number,
  col: number
): { row: number; col: number; rowSpan: number; colSpan: number } | null {
  if (!tableRows) return null;
  for (let r = 0; r <= row && r < tableRows.length; r++) {
    const cells = tableRows[r]?.tableCells ?? [];
    for (let c = 0; c <= col && c < cells.length; c++) {
      const cell = cells[c];
      if (!cell || cell.rowSpan === 0 || cell.columnSpan === 0) continue;
      const rs = Math.max(1, cell.rowSpan ?? 1);
      const cs = Math.max(1, cell.columnSpan ?? 1);
      if (rs === 1 && cs === 1) continue;
      if (row >= r && row < r + rs && col >= c && col < c + cs) {
        return { row: r, col: c, rowSpan: rs, colSpan: cs };
      }
    }
  }
  return null;
}

export function mergeDocTableCellsInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndex: number,
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number
): IDocumentData | null {
  const body = sourceSnapshot.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef) return null;

  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  if (parsedRows.length === 0) return null;
  const colCount = Math.max(1, ...parsedRows.map((r) => r.cells.length));

  const r1 = Math.max(0, Math.min(startRow, endRow));
  const r2 = Math.min(parsedRows.length - 1, Math.max(startRow, endRow));
  const c1 = Math.max(0, Math.min(startCol, endCol));
  const c2 = Math.min(colCount - 1, Math.max(startCol, endCol));
  if (r1 === r2 && c1 === c2) return Tools.deepClone(sourceSnapshot);

  const rowSpan = r2 - r1 + 1;
  const colSpan = c2 - c1 + 1;

  // Gather non-empty texts across the merged rectangle
  const mergedTexts: string[] = [];
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      const txt = (parsedRows[r]?.cells[c]?.rawText ?? '').replace(/[\r\n\u0000-\u001F]/g, '').trim();
      if (txt) mergedTexts.push(txt);
    }
  }
  const combinedText = mergedTexts.join(' ');

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  let workingBody = nextSnapshot.body!;

  // Update cells from bottom-right to top-left so earlier cell offsets stay valid
  for (let r = r2; r >= r1; r--) {
    for (let c = c2; c >= c1; c--) {
      const cellSpan = parsedRows[r]?.cells[c];
      if (!cellSpan) continue;
      const nextText = r === r1 && c === c1 ? combinedText : '';
      workingBody = spliceDocumentBodySpan(
        workingBody,
        cellSpan.contentStart,
        cellSpan.textEndExclusive - 1,
        nextText
      );
    }
  }
  nextSnapshot.body = workingBody;

  if (!nextSnapshot.tableSource) nextSnapshot.tableSource = {};
  if (!nextSnapshot.tableSource[tblRef.tableId]) {
    nextSnapshot.tableSource[tblRef.tableId] = {
      tableId: tblRef.tableId,
      tableRows: parsedRows.map((_, rIdx) => ({
        tableCells: Array.from({ length: colCount }, () => makeDefaultTableCell()),
        isFirstRow: rIdx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      })),
      tableColumns: Array.from({ length: colCount }, () => ({
        size: { width: { v: Math.floor(460 / colCount), u: NumberUnitType.POINT }, type: 0 as any },
      })),
    } as any;
  }

  const tblDef = nextSnapshot.tableSource[tblRef.tableId];
  for (let r = r1; r <= r2; r++) {
    const rowObj = tblDef.tableRows?.[r];
    if (!rowObj) continue;
    while (rowObj.tableCells.length < colCount) {
      rowObj.tableCells.push(makeDefaultTableCell());
    }
    for (let c = c1; c <= c2; c++) {
      if (r === r1 && c === c1) {
        rowObj.tableCells[c] = {
          ...rowObj.tableCells[c],
          rowSpan,
          columnSpan: colSpan,
        };
      } else if (r === r1) {
        // Horizontally covered on master row (`columnSpan = 0, rowSpan = 1`)
        rowObj.tableCells[c] = {
          ...rowObj.tableCells[c],
          rowSpan: 1,
          columnSpan: 0,
        };
      } else if (c === c1) {
        // Vertically covered below master left edge (`rowSpan = 0, columnSpan = colSpan`)
        rowObj.tableCells[c] = {
          ...rowObj.tableCells[c],
          rowSpan: 0,
          columnSpan: colSpan,
        };
      } else {
        rowObj.tableCells[c] = {
          ...rowObj.tableCells[c],
          rowSpan: 0,
          columnSpan: 0,
        };
      }
    }
  }

  return nextSnapshot;
}

export function splitDocTableCellInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndex: number,
  row: number,
  col: number
): IDocumentData | null {
  const body = sourceSnapshot.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef) return null;

  const tblDef = sourceSnapshot.tableSource?.[tblRef.tableId];
  const master = findMergedMasterInTableRows(tblDef?.tableRows, row, col);
  if (!master) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextTblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  if (!nextTblDef?.tableRows) return null;

  for (let r = master.row; r < master.row + master.rowSpan; r++) {
    const rowObj = nextTblDef.tableRows[r];
    if (!rowObj) continue;
    for (let c = master.col; c < master.col + master.colSpan; c++) {
      if (rowObj.tableCells[c]) {
        rowObj.tableCells[c] = {
          ...rowObj.tableCells[c],
          rowSpan: 1,
          columnSpan: 1,
        };
      }
    }
  }

  return nextSnapshot;
}

// ============================================================================
// 4. Word Dynamic Fields (`<w:fldSimple>`), Captions, Cross-References & Citations
// ============================================================================

function formatTodayIso(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function formatTimeIso(): string {
  const now = new Date();
  const hh = String(now.getHours()).padStart(2, '0');
  const mm = String(now.getMinutes()).padStart(2, '0');
  const ss = String(now.getSeconds()).padStart(2, '0');
  return `${hh}:${mm}:${ss}`;
}

export function parseFieldInstrString(rawInstr: string): {
  fieldType: DocFieldType;
  instructionArgs?: string;
} {
  const trimmed = rawInstr.trim().replace(/^\\+/, '');
  const parts = trimmed.split(/\s+/);
  const head = (parts[0] || 'PAGE').toUpperCase();
  const rest = parts.slice(1).join(' ').replace(/^"|"$/g, '').trim();
  const allowed: DocFieldType[] = [
    'PAGE',
    'NUMPAGES',
    'SECTIONPAGES',
    'DATE',
    'TIME',
    'AUTHOR',
    'FILENAME',
    'SEQ',
    'REF',
    'DOCPROPERTY',
    'COMPANY',
    'TITLE',
  ];
  const fieldType: DocFieldType = allowed.includes(head as DocFieldType)
    ? (head as DocFieldType)
    : 'PAGE';
  return {
    fieldType,
    ...(rest ? { instructionArgs: rest } : {}),
  };
}

function evaluateSingleFieldValue(
  snapshot: Partial<IDocumentData>,
  fieldType: DocFieldType,
  instructionArgs: string | undefined,
  seqCounters: Map<string, number>,
  context?: IDocFieldContext
): string {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  switch (fieldType) {
    case 'PAGE':
      return String(context?.page ?? 1);
    case 'NUMPAGES':
    case 'SECTIONPAGES': {
      if (typeof context?.numPages === 'number') return String(context.numPages);
      const stream = snapshot.body?.dataStream ?? '';
      let breaks = 1;
      for (let i = 0; i < stream.length; i++) {
        if (stream[i] === DataStreamTreeTokenType.PAGE_BREAK) breaks++;
      }
      return String(breaks);
    }
    case 'DATE':
      return context?.date || formatTodayIso();
    case 'TIME':
      return context?.time || formatTimeIso();
    case 'AUTHOR':
      return context?.author || meta.trackAuthor || '法务起草人';
    case 'FILENAME':
      return context?.fileName || `${snapshot.title || 'document'}.docx`;
    case 'TITLE':
      return context?.title || snapshot.title || '未命名文档';
    case 'COMPANY':
      return (
        context?.company ||
        meta.company ||
        String(meta.customProperties?.Company ?? meta.customProperties?.company ?? '')
      );
    case 'DOCPROPERTY': {
      const propKey = (instructionArgs || '').trim().replace(/^["']|["']$/g, '').split(/\s+/)[0] || '';
      if (!propKey) return '';
      const mergedProps = {
        ...(meta.customProperties ?? {}),
        ...(context?.customProperties ?? {}),
      };
      if (Object.prototype.hasOwnProperty.call(mergedProps, propKey)) {
        return String(mergedProps[propKey]);
      }
      const lowerTarget = propKey.toLowerCase();
      if (lowerTarget === 'company') {
        return context?.company || meta.company || '';
      }
      if (lowerTarget === 'title') {
        return context?.title || snapshot.title || '';
      }
      if (lowerTarget === 'author') {
        return context?.author || meta.trackAuthor || '';
      }
      const caseHit = Object.entries(mergedProps).find(([k]) => k.toLowerCase() === lowerTarget);
      return caseHit ? String(caseHit[1]) : '';
    }
    case 'SEQ': {
      const seqKey = (instructionArgs || 'Figure').trim().split(/\s+/)[0] || 'Figure';
      const nextVal = (seqCounters.get(seqKey) ?? 0) + 1;
      seqCounters.set(seqKey, nextVal);
      return String(nextVal);
    }
    case 'REF': {
      const targetKey = (instructionArgs || '').trim().split(/\s+/)[0] || '';
      if (!targetKey) return '[未找到引用源]';
      // 1) Check captions by id or bookmarkName
      const captions = listDocCaptions(snapshot);
      const hitCap = captions.find(
        (c) => c.id === targetKey || c.bookmarkName === targetKey
      );
      if (hitCap) {
        return `${hitCap.category} ${hitCap.number}`;
      }
      // 2) Check bookmarks by id or name
      const bookmarks = listDocBookmarks(snapshot);
      const hitBm = bookmarks.find((b) => b.id === targetKey || b.name === targetKey);
      if (hitBm && snapshot.body?.dataStream) {
        const sliced = snapshot.body.dataStream
          .slice(hitBm.startOffset, Math.max(hitBm.startOffset + 1, hitBm.endOffset))
          .replace(/[\r\n\u0000-\u001F]/g, '')
          .trim();
        return sliced || hitBm.name;
      }
      return `[引用:${targetKey}]`;
    }
  }
}

export function insertDocFieldIntoSnapshot(
  sourceSnapshot: IDocumentData,
  fieldType: DocFieldType,
  instructionArgs?: string,
  offset?: number,
  context?: IDocFieldContext
): { snapshot: IDocumentData; field: IDocFieldEntry; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const id = `fld_${generateRandomId(6)}`;
  const cleanArgs = instructionArgs?.trim();
  const instrText = cleanArgs ? `${fieldType} ${cleanArgs}` : fieldType;

  // Count prior SEQ fields of same category when inserting a new SEQ field
  const seqCounters = new Map<string, number>();
  const insertAt = clampSafeInsertOffset(nextBody, offset);
  for (const existing of listDocFields(nextSnapshot)) {
    if (existing.fieldType === 'SEQ' && (existing.startIndex ?? 0) < insertAt) {
      const k = (existing.instructionArgs || 'Figure').trim().split(/\s+/)[0] || 'Figure';
      seqCounters.set(k, (seqCounters.get(k) ?? 0) + 1);
    }
  }

  const displayText = evaluateSingleFieldValue(
    nextSnapshot,
    fieldType,
    cleanArgs,
    seqCounters,
    context
  );

  const spliced = spliceDocumentBodySpan(nextBody, insertAt, insertAt - 1, displayText, {
    textStyle: {
      cl: { rgb: '#2C53F1' },
      bg: { rgb: '#F3F5FF' },
    },
  });

  const entry: IDocFieldEntry = {
    id,
    fieldType,
    ...(cleanArgs ? { instructionArgs: cleanArgs } : {}),
    instrText,
    value: displayText,
    startIndex: insertAt,
    endIndex: insertAt + displayText.length - 1,
  };

  if (!spliced.customRanges) spliced.customRanges = [];
  spliced.customRanges.push({
    rangeId: id,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: entry.startIndex!,
    endIndex: entry.endIndex!,
    properties: {
      yudaoBlockKind: 'docField',
      fieldInstr: entry.instrText,
      fieldSimple: true,
      field: Tools.deepClone(entry),
    },
  });
  spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = spliced;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    docFields: {
      ...(meta.docFields ?? {}),
      [id]: entry,
    },
  });

  return {
    snapshot: nextSnapshot,
    field: entry,
    endOffset: insertAt + displayText.length,
  };
}

export function setDocCustomPropertiesInSnapshot(
  sourceSnapshot: IDocumentData,
  customProperties: Record<string, string | number | boolean>,
  company?: string
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextCustom = {
    ...(meta.customProperties ?? {}),
    ...customProperties,
  };
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    ...(company !== undefined ? { company } : {}),
    customProperties: nextCustom,
  });
  updateAllDocFieldsInSnapshot(nextSnapshot);
  return nextSnapshot;
}

export function getDocCustomPropertiesFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): {
  company?: string;
  customProperties: Record<string, string | number | boolean>;
} {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return {
    ...(meta.company ? { company: meta.company } : {}),
    customProperties: { ...(meta.customProperties ?? {}) },
  };
}

export function listDocFields(snapshot: Partial<IDocumentData> | null | undefined): IDocFieldEntry[] {
  const out: IDocFieldEntry[] = [];

  const scanStoryBody = (storyBody: IDocumentBody | undefined, segmentId?: string) => {
    if (!storyBody) return;
    const stream = storyBody.dataStream ?? '';
    const items: IDocFieldEntry[] = [];
    for (const r of storyBody.customRanges ?? []) {
      const props = r.properties as Record<string, any> | undefined;
      if (props?.yudaoBlockKind === 'tableFormulaField') continue;
      const candidateInstr = String(props?.fieldInstr || props?.field?.instrText || '').trim();
      if (candidateInstr.startsWith('=')) continue;
      if (props?.yudaoBlockKind === 'docField' && props.field) {
        const f = props.field as IDocFieldEntry;
        const liveVal = stream.slice(r.startIndex, r.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '');
        items.push({
          ...Tools.deepClone(f),
          id: r.rangeId,
          instrText: String(props.fieldInstr || f.instrText || f.fieldType),
          value: liveVal || f.value,
          ...(segmentId ? { segmentId } : {}),
          startIndex: r.startIndex,
          endIndex: r.endIndex,
        });
      } else if (typeof props?.fieldInstr === 'string' && props.fieldInstr.trim()) {
        const parsedInstr = parseFieldInstrString(props.fieldInstr);
        const liveVal = stream.slice(r.startIndex, r.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '');
        items.push({
          id: r.rangeId,
          fieldType: parsedInstr.fieldType,
          ...(parsedInstr.instructionArgs ? { instructionArgs: parsedInstr.instructionArgs } : {}),
          instrText: props.fieldInstr.trim(),
          value: liveVal || '1',
          sourceKind: props.fieldSimple === false ? 'complex' : 'simple',
          ...(segmentId ? { segmentId } : {}),
          startIndex: r.startIndex,
          endIndex: r.endIndex,
        });
      }
    }
    items.sort((a, b) => (a.startIndex ?? 0) - (b.startIndex ?? 0));
    out.push(...items);
  };

  scanStoryBody(snapshot?.body, undefined);
  for (const [hdrId, hdr] of Object.entries(snapshot?.headers ?? {})) {
    scanStoryBody(hdr?.body, hdrId);
  }
  for (const [ftrId, ftr] of Object.entries(snapshot?.footers ?? {})) {
    scanStoryBody(ftr?.body, ftrId);
  }

  return out;
}

export function updateAllDocFieldsInSnapshot(
  snapshot: IDocumentData,
  context?: IDocFieldContext
): boolean {
  if (!snapshot.body) return false;
  const initialFields = listDocFields(snapshot);
  if (initialFields.length === 0) return false;

  let changed = false;
  const seqCounters = new Map<string, number>();

  // Pass 1: Update non-REF fields (especially SEQ numbers in document order!)
  for (const fld of initialFields) {
    if (fld.fieldType === 'REF') continue;
    const liveBody = resolveSegmentBodyInSnapshot(snapshot, fld.segmentId);
    if (!liveBody) continue;
    const range = (liveBody.customRanges ?? []).find(
      (r) =>
        r.rangeId === fld.id &&
        ((r.properties as any)?.yudaoBlockKind === 'docField' ||
          typeof (r.properties as any)?.fieldInstr === 'string')
    );
    if (!range) continue;

    const nextVal = evaluateSingleFieldValue(
      snapshot,
      fld.fieldType,
      fld.instructionArgs,
      seqCounters,
      context
    );
    const curVal = liveBody.dataStream
      .slice(range.startIndex, range.endIndex + 1)
      .replace(/[\r\n\u0000-\u001F]/g, '');

    const updatedEntry: IDocFieldEntry = {
      ...fld,
      value: nextVal,
      startIndex: range.startIndex,
      endIndex: range.startIndex + Math.max(0, nextVal.length - 1),
    };

    if (curVal !== nextVal) {
      const nextBody = spliceDocumentBodySpan(
        liveBody,
        range.startIndex,
        range.endIndex,
        nextVal,
        {
          targetRangeId: fld.id,
          updatedRangeProperties: {
            yudaoBlockKind: 'docField',
            fieldInstr: updatedEntry.instrText,
            ...(updatedEntry.sourceKind
              ? { fieldSimple: updatedEntry.sourceKind === 'simple' }
              : {}),
            field: Tools.deepClone(updatedEntry),
          },
          textStyle: fld.preserveStyle
            ? undefined
            : { cl: { rgb: '#2C53F1' }, bg: { rgb: '#F3F5FF' } },
        }
      );
      writeSegmentBodyInSnapshot(snapshot, nextBody, fld.segmentId);
      changed = true;
    }
  }

  // Reconcile caption numbers after SEQ pass so REF pass sees fresh caption numbers!
  const refreshedMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  const liveCaptions = listDocCaptions(snapshot);
  if (liveCaptions.length > 0) {
    writeDocTemplateMetadataToSnapshot(snapshot, {
      ...refreshedMeta,
      captions: liveCaptions,
    });
  }

  // Pass 2: Update REF cross-reference fields
  for (const fld of listDocFields(snapshot)) {
    if (fld.fieldType !== 'REF') continue;
    const liveBody = resolveSegmentBodyInSnapshot(snapshot, fld.segmentId);
    if (!liveBody) continue;
    const range = (liveBody.customRanges ?? []).find(
      (r) =>
        r.rangeId === fld.id &&
        ((r.properties as any)?.yudaoBlockKind === 'docField' ||
          typeof (r.properties as any)?.fieldInstr === 'string')
    );
    if (!range) continue;

    const nextVal = evaluateSingleFieldValue(
      snapshot,
      'REF',
      fld.instructionArgs,
      seqCounters,
      context
    );
    const curVal = liveBody.dataStream
      .slice(range.startIndex, range.endIndex + 1)
      .replace(/[\r\n\u0000-\u001F]/g, '');

    const updatedEntry: IDocFieldEntry = {
      ...fld,
      value: nextVal,
      startIndex: range.startIndex,
      endIndex: range.startIndex + Math.max(0, nextVal.length - 1),
    };

    if (curVal !== nextVal) {
      const nextBody = spliceDocumentBodySpan(
        liveBody,
        range.startIndex,
        range.endIndex,
        nextVal,
        {
          targetRangeId: fld.id,
          updatedRangeProperties: {
            yudaoBlockKind: 'docField',
            fieldInstr: updatedEntry.instrText,
            ...(updatedEntry.sourceKind
              ? { fieldSimple: updatedEntry.sourceKind === 'simple' }
              : {}),
            field: Tools.deepClone(updatedEntry),
          },
          textStyle: fld.preserveStyle
            ? undefined
            : { cl: { rgb: '#2C53F1' }, bg: { rgb: '#F3F5FF' } },
        }
      );
      writeSegmentBodyInSnapshot(snapshot, nextBody, fld.segmentId);
      changed = true;
    }
  }

  // Persist refreshed field map & captions
  const finalFieldsMap: Record<string, IDocFieldEntry> = {};
  for (const f of listDocFields(snapshot)) {
    finalFieldsMap[f.id] = f;
  }
  const finalMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  writeDocTemplateMetadataToSnapshot(snapshot, {
    ...finalMeta,
    docFields: finalFieldsMap,
    ...(liveCaptions.length > 0 ? { captions: listDocCaptions(snapshot) } : {}),
  });

  return changed;
}

export function insertCaptionIntoSnapshot(
  sourceSnapshot: IDocumentData,
  category: DocCaptionCategory,
  title: string,
  offset?: number
): { snapshot: IDocumentData; caption: IDocCaptionEntry; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const insertAt = clampSafeInsertOffset(nextBody, offset);
  const sortedParas = [...(nextBody.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;
  const needsLeadingBreak = insertAt > hostStart;

  // Count prior SEQ fields of this category before `insertAt`
  let priorCount = 0;
  for (const f of listDocFields(nextSnapshot)) {
    if (f.fieldType === 'SEQ' && f.instructionArgs?.trim() === category && (f.startIndex ?? 0) < insertAt) {
      priorCount++;
    }
  }
  const seqNumber = priorCount + 1;
  const numStr = String(seqNumber);
  const cleanTitle = (title ?? '').replace(/[\r\n]/g, ' ').trim();
  const prefixStr = `${category} `;
  const suffixStr = cleanTitle ? `：${cleanTitle}` : '';
  const captionLine = `${prefixStr}${numStr}${suffixStr}`;

  const chunk =
    (needsLeadingBreak ? DataStreamTreeTokenType.PARAGRAPH : '') +
    captionLine +
    DataStreamTreeTokenType.PARAGRAPH;

  const spliced = spliceMultiParagraphBodySpan(nextBody, insertAt, insertAt - 1, chunk, {
    textStyle: { fs: 10, bl: 1, cl: { rgb: '#31363F' } },
  });

  const lineStart = needsLeadingBreak ? insertAt + 1 : insertAt;
  const lineEndInclusive = lineStart + captionLine.length - 1;
  const numStart = lineStart + prefixStr.length;
  const numEndInclusive = numStart + numStr.length - 1;
  const crPos = lineStart + captionLine.length;

  const captionId = `cap_${generateRandomId(6)}`;
  const fieldId = `fld_seq_${generateRandomId(6)}`;
  const bookmarkName = `_Ref_${captionId}`;

  if (spliced.paragraphs) {
    spliced.paragraphs = spliced.paragraphs.map((p) =>
      p.startIndex === crPos
        ? {
            ...p,
            paragraphStyle: {
              ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
              horizontalAlign: 2,
              keepNext: category === '表' ? 1 : 0,
              yudaoCaptionId: captionId,
            } as any,
          }
        : p
    );
  }

  const fieldEntry: IDocFieldEntry = {
    id: fieldId,
    fieldType: 'SEQ',
    instructionArgs: category,
    instrText: `SEQ ${category}`,
    value: numStr,
    startIndex: numStart,
    endIndex: numEndInclusive,
  };

  const captionEntry: IDocCaptionEntry = {
    id: captionId,
    category,
    number: seqNumber,
    title: cleanTitle,
    fullText: captionLine,
    bookmarkName,
    fieldId,
    startIndex: lineStart,
    endIndex: lineEndInclusive,
  };

  if (!spliced.customRanges) spliced.customRanges = [];
  spliced.customRanges.push(
    {
      rangeId: fieldId,
      rangeType: CustomRangeType.CUSTOM,
      startIndex: numStart,
      endIndex: numEndInclusive,
      properties: {
        yudaoBlockKind: 'docField',
        field: Tools.deepClone(fieldEntry),
      },
    },
    {
      rangeId: captionId,
      rangeType: CustomRangeType.CUSTOM,
      startIndex: lineStart,
      endIndex: lineEndInclusive,
      properties: {
        yudaoBlockKind: 'caption',
        caption: Tools.deepClone(captionEntry),
      },
    },
    {
      rangeId: `bm_${captionId}`,
      rangeType: CustomRangeType.BOOKMARK,
      startIndex: lineStart,
      endIndex: numEndInclusive,
      properties: {
        yudaoBlockKind: 'bookmark',
        bookmarkId: `bm_${captionId}`,
        bookmarkName,
        collapsed: false,
      },
    }
  );
  spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  nextSnapshot.body = spliced;
  // Re-number any subsequent captions of same category!
  updateAllDocFieldsInSnapshot(nextSnapshot);

  const refreshedCaptions = listDocCaptions(nextSnapshot);
  const updatedCap = refreshedCaptions.find((c) => c.id === captionId) ?? captionEntry;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    captions: refreshedCaptions,
    bookmarks: listDocBookmarks(nextSnapshot),
  });

  return {
    snapshot: nextSnapshot,
    caption: updatedCap,
    endOffset: Math.min(Math.max(0, nextSnapshot.body!.dataStream.length - 2), crPos + 1),
  };
}

export function listDocCaptions(snapshot: Partial<IDocumentData> | null | undefined): IDocCaptionEntry[] {
  const body = snapshot?.body;
  const stream = body?.dataStream ?? '';
  const fields = listDocFields(snapshot);
  const out: IDocCaptionEntry[] = [];

  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'caption' && props.caption) {
      const cap = props.caption as IDocCaptionEntry;
      const linkedField = fields.find((f) => f.id === cap.fieldId);
      const liveNum = linkedField ? Number(linkedField.value) || cap.number : cap.number;
      const liveText = stream.slice(r.startIndex, r.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '');
      out.push({
        ...Tools.deepClone(cap),
        id: r.rangeId,
        number: liveNum,
        fullText: liveText || `${cap.category} ${liveNum}${cap.title ? `：${cap.title}` : ''}`,
        startIndex: r.startIndex,
        endIndex: r.endIndex,
      });
    }
  }

  return out.sort((a, b) => (a.startIndex ?? 0) - (b.startIndex ?? 0));
}

export function insertCrossReferenceIntoSnapshot(
  sourceSnapshot: IDocumentData,
  targetBookmarkOrCaptionId: string,
  offset?: number
): { snapshot: IDocumentData; field: IDocFieldEntry; endOffset: number } | null {
  if (!targetBookmarkOrCaptionId?.trim()) return null;
  return insertDocFieldIntoSnapshot(
    sourceSnapshot,
    'REF',
    targetBookmarkOrCaptionId.trim(),
    offset
  );
}

export function insertCitationIntoSnapshot(
  sourceSnapshot: IDocumentData,
  source: IDocCitationSource,
  offset?: number
): { snapshot: IDocumentData; citationIndex: number; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body || !source?.id) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const existingSources = [...(meta.citationSources ?? [])];
  let idx = existingSources.findIndex((s) => s.id === source.id);
  if (idx >= 0) {
    existingSources[idx] = Tools.deepClone(source);
  } else {
    existingSources.push(Tools.deepClone(source));
    idx = existingSources.length - 1;
  }
  const citationNumber = idx + 1;
  const badgeText = `[${citationNumber}]`;
  const insertAt = clampSafeInsertOffset(nextSnapshot.body!, offset);

  const spliced = spliceDocumentBodySpan(nextSnapshot.body!, insertAt, insertAt - 1, badgeText, {
    textStyle: {
      cl: { rgb: '#2C53F1' },
      fs: 9.5,
      bl: 1,
    },
  });
  const rangeId = `cit_${generateRandomId(6)}`;
  if (!spliced.customRanges) spliced.customRanges = [];
  spliced.customRanges.push({
    rangeId,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: insertAt,
    endIndex: insertAt + badgeText.length - 1,
    properties: {
      yudaoBlockKind: 'citation',
      sourceId: source.id,
      citationNumber,
    },
  });
  spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = spliced;

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    citationSources: existingSources,
  });

  return {
    snapshot: nextSnapshot,
    citationIndex: citationNumber,
    endOffset: insertAt + badgeText.length,
  };
}

export function listDocCitations(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocCitationSource[] {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return Tools.deepClone(meta.citationSources ?? []);
}

export function insertBibliographyIntoSnapshot(
  sourceSnapshot: IDocumentData,
  offset?: number,
  title?: string
): { snapshot: IDocumentData; lineCount: number; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const sources = listDocCitations(nextSnapshot);

  const lines: string[] = [title?.trim() || '参考文献'];
  if (sources.length === 0) {
    lines.push('（暂无引文条目）');
  } else {
    sources.forEach((src, idx) => {
      const pub = src.publisher ? `${src.publisher}, ` : '';
      lines.push(`[${idx + 1}] ${src.author}. ${src.title}. ${pub}${src.year}.`);
    });
  }
  const bibStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);

  const existingRange = (nextBody.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'bibliography'
  );
  if (existingRange && offset === undefined) {
    const updatedBody = spliceMultiParagraphBodySpan(
      nextBody,
      existingRange.startIndex,
      existingRange.endIndex,
      bibStream,
      {
        targetRangeId: existingRange.rangeId,
        updatedRangeProperties: { yudaoBlockKind: 'bibliography' },
        textStyle: { fs: 10, cl: { rgb: '#31363F' } },
      }
    );
    nextSnapshot.body = updatedBody;
    return {
      snapshot: nextSnapshot,
      lineCount: lines.length,
      endOffset: existingRange.startIndex + bibStream.length,
    };
  }

  const insertAt = clampSafeInsertOffset(nextBody, offset);
  const sortedParas = [...(nextBody.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;
  const needsLeadingBreak = insertAt > hostStart;

  const fullInsert =
    (needsLeadingBreak ? DataStreamTreeTokenType.PARAGRAPH : '') +
    bibStream +
    DataStreamTreeTokenType.PARAGRAPH;

  const updatedBody = spliceMultiParagraphBodySpan(nextBody, insertAt, insertAt - 1, fullInsert, {
    textStyle: { fs: 10, cl: { rgb: '#31363F' } },
  });
  const bibStart = needsLeadingBreak ? insertAt + 1 : insertAt;
  const bibEndInclusive = bibStart + bibStream.length - 1;
  const titleEnd = bibStart + lines[0].length;

  updatedBody.textRuns = [
    ...(updatedBody.textRuns ?? []).filter((r) => r.ed <= bibStart || r.st >= titleEnd),
    { st: bibStart, ed: titleEnd, ts: { bl: 1, fs: 12.5, cl: { rgb: '#1B1C1F' } } },
  ].sort((a, b) => a.st - b.st || a.ed - b.ed);

  if (!updatedBody.customRanges) updatedBody.customRanges = [];
  updatedBody.customRanges.push({
    rangeId: `bib_${generateRandomId(6)}`,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: bibStart,
    endIndex: bibEndInclusive,
    properties: { yudaoBlockKind: 'bibliography' },
  });
  updatedBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  nextSnapshot.body = updatedBody;
  return {
    snapshot: nextSnapshot,
    lineCount: lines.length,
    endOffset: Math.min(Math.max(0, updatedBody.dataStream.length - 2), bibEndInclusive + 2),
  };
}

// ============================================================================
// 5. Reusable Building Blocks Insertion + Built-in Mail Merge Batch Output
// ============================================================================

export function insertBuildingBlockIntoSnapshot(
  sourceSnapshot: IDocumentData,
  block: IDocBuildingBlockEntry,
  offset?: number
): { snapshot: IDocumentData; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body || !block) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  let workingBody = nextSnapshot.body!;
  const insertAt = clampSafeInsertOffset(workingBody, offset);
  const normalizedText = (block.content ?? '').replace(/\r\n/g, '\n').replace(/\n/g, DataStreamTreeTokenType.PARAGRAPH);

  workingBody = spliceMultiParagraphBodySpan(workingBody, insertAt, insertAt - 1, normalizedText);
  let cursor = insertAt + normalizedText.length;

  if (Array.isArray(block.sdtSpecs) && block.sdtSpecs.length > 0) {
    for (const sdtSpec of block.sdtSpecs) {
      const inserted = insertSdtControlIntoBody(workingBody, cursor, {
        ...Tools.deepClone(sdtSpec),
        id: `sdt_${generateRandomId(6)}`,
      });
      workingBody = inserted.body;
      cursor = inserted.endOffset;
    }
  }

  nextSnapshot.body = workingBody;
  return {
    snapshot: nextSnapshot,
    endOffset: Math.min(Math.max(0, workingBody.dataStream.length - 2), cursor),
  };
}

export async function runMailMergeBatchOnSnapshot(
  templateSnapshot: IDocumentData,
  records: Array<Record<string, unknown>>,
  format: DocMailMergeBatchFormat
): Promise<IDocMailMergeBatchResultItem[]> {
  const effectiveRecords = records.length > 0 ? records : [{}];
  const results: IDocMailMergeBatchResultItem[] = [];

  for (let index = 0; index < effectiveRecords.length; index++) {
    const record = effectiveRecords[index];
    const cloned = Tools.deepClone(templateSnapshot);
    const filled = fillDatasetIntoDocSnapshot(cloned, record);
    evaluateComputedSdtControlsInPlace(filled, record);
    recalculateInlineFormulasInPlace(filled, record);
    const evaluated = evaluateDocTableFormulas(filled);
    updateAllDocFieldsInSnapshot(evaluated, {
      page: 1,
      fileName: `${evaluated.title || 'document'}_${index + 1}.${format}`,
    });

    let output: Uint8Array | string;
    if (format === 'docx') {
      output = exportDocxBytes(evaluated);
    } else if (format === 'pdf') {
      output = exportDocToPdfBytes(evaluated);
    } else {
      output = exportDocHtmlString(evaluated);
    }

    results.push({ index, output });
  }

  return results;
}
