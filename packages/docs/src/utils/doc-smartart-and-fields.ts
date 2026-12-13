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
  CitationStyle,
  DocAuthorityCategory,
  DocCaptionCategory,
  DocCaptionCategoryKey,
  DocCrossRefDisplayMode,
  DocFieldType,
  DocMailMergeBatchFormat,
  DocSmartArtLayout,
  DocTableOfAuthoritiesLeader,
  IDocAuthorityCitation,
  IDocAuthorityEntry,
  IDocBuildingBlockEntry,
  IDocCaptionEntry,
  IDocCitationSource,
  IDocCrossReference,
  IDocFieldContext,
  IDocFieldEntry,
  IDocImageTransformSpec,
  IDocInsertTableOfAuthoritiesOptions,
  IDocMailMergeBatchResultItem,
  IDocMarkAuthorityCitationOptions,
  IDocSmartArtNode,
  IDocSmartArtSpec,
  IDocTableOfAuthoritiesBlockConfig,
  IDocTableOfAuthoritiesOptions,
  IDocTableOfAuthoritiesResult,
  IDocTableOfAuthoritiesSection,
  IDocTableOfFiguresItem,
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
  estimateDocOffsetPageNumber,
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
// 2. SmartArt Structured Diagrams (`process | hierarchy | cycle | list | pyramid | matrix`)
// ============================================================================

const SMARTART_FILLS = ['#F3F5FF', '#E9EDFF', '#F9FAFB', '#EEEFF1'];
const SMARTART_BORDERS = ['#2C53F1', '#D2DAFA', '#7D8698', '#4E5565'];

function mixSoftHexTint(hexColor: string, fallback = '#F3F5FF'): string {
  const clean = (hexColor || '').trim().replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return fallback;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const tint = (c: number) =>
    Math.min(255, Math.round(c * 0.1 + 255 * 0.9))
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `#${tint(r)}${tint(g)}${tint(b)}`;
}

function preserveSmartArtNodeTree(rawNodes: IDocSmartArtNode[] | undefined): IDocSmartArtNode[] {
  if (!Array.isArray(rawNodes) || rawNodes.length === 0) return [];
  return rawNodes
    .filter(Boolean)
    .map((item) => {
      const id = item.id || `sa_n_${generateRandomId(5)}`;
      const subLabel = item.subLabel ?? item.subtitle;
      const children =
        Array.isArray(item.children) && item.children.length > 0
          ? preserveSmartArtNodeTree(item.children)
          : undefined;
      return {
        ...Tools.deepClone(item),
        id,
        label: item.label || '节点',
        ...(subLabel !== undefined ? { subLabel, subtitle: item.subtitle ?? subLabel } : {}),
        ...(children ? { children } : {}),
      };
    });
}

export function normalizeSmartArtNodes(rawNodes: IDocSmartArtNode[] | undefined): IDocSmartArtNode[] {
  if (!Array.isArray(rawNodes) || rawNodes.length === 0) return [];
  const flat: IDocSmartArtNode[] = [];
  const walk = (items: IDocSmartArtNode[], inheritedParentId?: string) => {
    for (const item of items) {
      if (!item) continue;
      const id = item.id || `sa_n_${generateRandomId(5)}`;
      const subLabel = item.subLabel ?? item.subtitle;
      const parentId = item.parentId ?? inheritedParentId;
      flat.push({
        id,
        label: item.label || '节点',
        ...(subLabel ? { subLabel } : {}),
        ...(parentId ? { parentId } : {}),
        ...(item.color ? { color: item.color } : {}),
      });
      if (Array.isArray(item.children) && item.children.length > 0) {
        walk(item.children, id);
      }
    }
  };
  walk(rawNodes, undefined);
  return flat;
}

export function renderSmartArtSvg(spec: IDocSmartArtSpec): string {
  const layout: DocSmartArtLayout = spec.layout ?? 'process';
  const accent = (spec.accentColor || '#2C53F1').trim();
  const softTint = mixSoftHexTint(accent, '#F3F5FF');
  const normalized = normalizeSmartArtNodes(spec.nodes);
  const nodes: IDocSmartArtNode[] =
    normalized.length > 0
      ? normalized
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
      const nodeAccent = node.color || accent;
      const fill = idx === 0 ? mixSoftHexTint(nodeAccent, softTint) : SMARTART_FILLS[idx % SMARTART_FILLS.length];
      const stroke = idx === 0 ? nodeAccent : '#D2DAFA';
      parts.push(
        `<rect x="${bx}" y="${boxY}" width="${boxW}" height="${boxH}" rx="6" fill="${fill}" stroke="${stroke}" stroke-width="1.2"/>`
      );
      parts.push(
        `<rect x="${bx}" y="${boxY}" width="${boxW}" height="4" rx="2" fill="${nodeAccent}"/>`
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
          `<line x1="${ax1}" y1="${ay}" x2="${ax2}" y2="${ay}" stroke="${accent}" stroke-width="1.5"/>`
        );
        parts.push(
          `<polygon points="${ax2 + 3},${ay} ${ax2 - 3},${ay - 3.5} ${ax2 - 3},${ay + 3.5}" fill="${accent}"/>`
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
    const rootColor = effectiveRoot.color || accent;

    parts.push(
      `<rect x="${rootX}" y="${rootY}" width="${rootW}" height="${rootH}" rx="6" fill="${rootColor}" stroke="${rootColor}" stroke-width="1"/>`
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

      const tier2CenterById = new Map<string, number>();
      tier2.forEach((child, idx) => {
        const cx = pad + idx * (cw + gap);
        const centerX = cx + cw / 2;
        tier2CenterById.set(child.id, centerX);
        const cCol = child.color || accent;
        parts.push(
          `<line x1="${centerX}" y1="${midBusY}" x2="${centerX}" y2="${cy}" stroke="#7D8698" stroke-width="1.3"/>`
        );
        parts.push(
          `<rect x="${cx}" y="${cy}" width="${cw}" height="${ch}" rx="5" fill="${mixSoftHexTint(cCol, softTint)}" stroke="${cCol}" stroke-width="1.2"/>`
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
          const parentCx = (gc.parentId && tier2CenterById.get(gc.parentId)) ?? gCenterX;
          parts.push(
            `<line x1="${parentCx}" y1="${cy + ch}" x2="${gCenterX}" y2="${gy}" stroke="#CBD5E1" stroke-width="1.1"/>`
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
      `<circle cx="${cx}" cy="${cy}" r="${orbitR}" fill="none" stroke="${accent}" stroke-opacity="0.35" stroke-width="2" stroke-dasharray="5,3"/>`
    );
    const n = nodes.length;
    const nodeW = 86;
    const nodeH = 36;
    nodes.forEach((node, idx) => {
      const angle = -Math.PI / 2 + (idx * 2 * Math.PI) / Math.max(1, n);
      const nx = cx + orbitR * Math.cos(angle) - nodeW / 2;
      const ny = cy + orbitR * Math.sin(angle) - nodeH / 2;
      const nodeAccent = node.color || accent;
      parts.push(
        `<rect x="${nx.toFixed(1)}" y="${ny.toFixed(1)}" width="${nodeW}" height="${nodeH}" rx="18" fill="${idx === 0 ? nodeAccent : mixSoftHexTint(nodeAccent, softTint)}" stroke="${nodeAccent}" stroke-width="1.2"/>`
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
  } else if (layout === 'list') {
    const idSet = new Set(nodes.map((n) => n.id));
    const groups = nodes.filter((n) => !n.parentId || !idSet.has(n.parentId));
    const effGroups = groups.length > 0 ? groups : nodes;
    const padX = 16;
    const gap = 10;
    const gCount = effGroups.length;
    const colW = Math.max(76, Math.floor((width - padX * 2 - gap * (gCount - 1)) / Math.max(1, gCount)));
    const cardH = Math.max(64, plotH - 8);
    const cardY = topOffset + 4;

    effGroups.forEach((grp, idx) => {
      const gx = padX + idx * (colW + gap);
      const grpAccent = grp.color || accent;
      const childItems = nodes.filter((n) => n.parentId === grp.id);
      parts.push(
        `<rect x="${gx}" y="${cardY}" width="${colW}" height="${cardH}" rx="6" fill="#F9FAFB" stroke="#E3E5EA" stroke-width="1.1"/>`
      );
      parts.push(
        `<rect x="${gx}" y="${cardY}" width="${colW}" height="26" rx="6" fill="${grpAccent}"/>`
      );
      parts.push(
        `<text x="${gx + 10}" y="${cardY + 17}" fill="#FFFFFF" font-size="10.5" font-weight="600" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(grp.label)}</text>`
      );
      let itemY = cardY + 42;
      if (grp.subLabel) {
        parts.push(
          `<text x="${gx + 10}" y="${itemY}" fill="#4E5565" font-size="9.5" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(grp.subLabel)}</text>`
        );
        itemY += 16;
      }
      childItems.slice(0, 4).forEach((ci) => {
        if (itemY <= cardY + cardH - 6) {
          parts.push(`<circle cx="${gx + 12}" cy="${itemY - 3}" r="2.2" fill="${grpAccent}"/>`);
          parts.push(
            `<text x="${gx + 18}" y="${itemY}" fill="#1B1C1F" font-size="9.5" font-family="PingFang SC, Microsoft YaHei, sans-serif">${escapeSvgText(ci.label)}</text>`
          );
          itemY += 16;
        }
      });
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
      const nodeAccent = node.color || accent;
      const fill = idx === 0 ? nodeAccent : SMARTART_FILLS[idx % SMARTART_FILLS.length];
      const stroke = idx === 0 ? nodeAccent : SMARTART_BORDERS[idx % SMARTART_BORDERS.length];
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
      const nodeAccent = node.color || accent;
      const fill = idx === 0 ? mixSoftHexTint(nodeAccent, softTint) : SMARTART_FILLS[idx % SMARTART_FILLS.length];
      const bdr = idx === 0 ? nodeAccent : '#D2DAFA';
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
  const preservedNodes = preserveSmartArtNodeTree(spec.nodes);
  const fullSpec: IDocSmartArtSpec & { id: string } = {
    ...Tools.deepClone(spec),
    id,
    layout: spec.layout ?? 'process',
    nodes:
      preservedNodes.length > 0
        ? preservedNodes
        : [
            { id: 'n1', label: '步骤一' },
            { id: 'n2', label: '步骤二' },
            { id: 'n3', label: '步骤三' },
          ],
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

  const mergedRaw: IDocSmartArtSpec & { id: string } = {
    ...(existing ?? { id, layout: 'process', nodes: [] }),
    ...Tools.deepClone(patch),
    id,
  };
  const merged: IDocSmartArtSpec & { id: string } = {
    ...mergedRaw,
    nodes: patch.nodes
      ? preserveSmartArtNodeTree(patch.nodes)
      : preserveSmartArtNodeTree(mergedRaw.nodes),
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

export function normalizeDocCaptionCategory(
  rawCategory?: DocCaptionCategory | string,
  explicitPrefixLabel?: string
): {
  categoryKey: DocCaptionCategoryKey;
  prefixLabel: string;
  ooxmlSeqIdent: 'Figure' | 'Table' | 'Equation';
} {
  const clean = String(rawCategory || 'figure').trim().toLowerCase();
  if (clean === 'table' || clean === '表') {
    return {
      categoryKey: 'table',
      prefixLabel: explicitPrefixLabel?.trim() || '表',
      ooxmlSeqIdent: 'Table',
    };
  }
  if (clean === 'equation' || clean === '公式') {
    return {
      categoryKey: 'equation',
      prefixLabel: explicitPrefixLabel?.trim() || '公式',
      ooxmlSeqIdent: 'Equation',
    };
  }
  return {
    categoryKey: 'figure',
    prefixLabel: explicitPrefixLabel?.trim() || '图',
    ooxmlSeqIdent: 'Figure',
  };
}

function normalizeSeqCounterKey(rawSeqIdent?: string): string {
  const head = (rawSeqIdent || 'Figure').trim().split(/[\s\\]+/)[0] || 'Figure';
  const lower = head.toLowerCase();
  if (lower === 'figure' || lower === '图') return 'figure';
  if (lower === 'table' || lower === '表') return 'table';
  if (lower === 'equation' || lower === '公式') return 'equation';
  return lower;
}

function formatCrossRefDisplayByMode(
  snapshot: Partial<IDocumentData>,
  cap: IDocCaptionEntry,
  displayMode: DocCrossRefDisplayMode = 'labelAndNumber'
): string {
  const pfx = cap.prefixLabel || normalizeDocCaptionCategory(cap.category).prefixLabel;
  const seq = cap.seqNumber ?? cap.number ?? 1;
  if (displayMode === 'fullCaption') {
    return cap.fullText || `${pfx} ${seq}${cap.title ? `：${cap.title}` : ''}`;
  }
  if (displayMode === 'pageNumber') {
    const pg = estimateDocOffsetPageNumber(snapshot, cap.anchorIndex ?? cap.startIndex ?? 0);
    return String(pg);
  }
  return `${pfx} ${seq}`;
}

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
    'XE',
    'INDEX',
    'TA',
    'TOA',
    'CITATION',
    'BIBLIOGRAPHY',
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
      const seqKey = normalizeSeqCounterKey(instructionArgs);
      const nextVal = (seqCounters.get(seqKey) ?? 0) + 1;
      seqCounters.set(seqKey, nextVal);
      return String(nextVal);
    }
    case 'REF': {
      const tokens = (instructionArgs || '').trim().split(/\s+/).filter(Boolean);
      const targetKey = tokens[0] || '';
      if (!targetKey) return '[未找到引用源]';
      const hasPageSwitch = tokens.some((t) => t === '\\p');
      const hasFullSwitch = tokens.some((t) => t === '\\f');
      const mode: DocCrossRefDisplayMode = hasPageSwitch
        ? 'pageNumber'
        : hasFullSwitch
          ? 'fullCaption'
          : 'labelAndNumber';
      // 1) Check captions by id or bookmarkName
      const captions = listDocCaptions(snapshot);
      const hitCap = captions.find(
        (c) => c.id === targetKey || c.bookmarkName === targetKey
      );
      if (hitCap) {
        return formatCrossRefDisplayByMode(snapshot, hitCap, mode);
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
    case 'XE':
    case 'TA':
      return '';
    case 'INDEX':
      return '术语索引';
    case 'TOA':
      return 'Table of Authorities';
    case 'CITATION': {
      const tag = (instructionArgs || '').trim().split(/\s+/)[0]?.replace(/^["']|["']$/g, '') || '';
      const sources = listDocCitations(snapshot);
      const style = meta.citationStyle ?? 'GBT7714';
      const hit = sources.find((s) => s.id === tag || s.tag === tag);
      return hit ? formatCitationMarker(sources, [hit.id], style) : '[1]';
    }
    case 'BIBLIOGRAPHY':
      return '参考文献';
    default:
      return '';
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
      const k = normalizeSeqCounterKey(existing.instructionArgs);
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
  offset?: number,
  explicitPrefixLabel?: string
): { snapshot: IDocumentData; caption: IDocCaptionEntry; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const { categoryKey, prefixLabel, ooxmlSeqIdent } = normalizeDocCaptionCategory(
    category,
    explicitPrefixLabel
  );

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const insertAt = clampSafeInsertOffset(nextBody, offset);
  const sortedParas = [...(nextBody.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;
  const needsLeadingBreak = insertAt > hostStart;

  let priorCount = 0;
  for (const existingCap of listDocCaptions(nextSnapshot)) {
    const normExisting = normalizeDocCaptionCategory(existingCap.category).categoryKey;
    if (normExisting === categoryKey && (existingCap.anchorIndex ?? existingCap.startIndex ?? 0) < insertAt) {
      priorCount++;
    }
  }
  const seqNumber = priorCount + 1;
  const numStr = String(seqNumber);
  const cleanTitle = (title ?? '').replace(/[\r\n]/g, ' ').trim();
  const prefixStr = `${prefixLabel} `;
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

  const shortToken = generateRandomId(6).replace(/[^A-Za-z0-9_]/g, '_');
  const captionId = `cap_${shortToken}`;
  const fieldId = `fld_seq_${shortToken}`;
  const bookmarkName = `_RefCap_${shortToken}`;
  const seqInstrArgs = `${ooxmlSeqIdent} \\* ARABIC`;
  const seqInstrText = `SEQ ${seqInstrArgs}`;

  if (spliced.paragraphs) {
    spliced.paragraphs = spliced.paragraphs.map((p) =>
      p.startIndex === crPos
        ? {
            ...p,
            paragraphStyle: {
              ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
              horizontalAlign: 2,
              keepNext: categoryKey === 'table' ? 1 : 0,
              yudaoCaptionId: captionId,
            } as any,
          }
        : p
    );
  }

  const fieldEntry: IDocFieldEntry = {
    id: fieldId,
    fieldType: 'SEQ',
    instructionArgs: seqInstrArgs,
    instrText: seqInstrText,
    value: numStr,
    sourceKind: 'simple',
    startIndex: numStart,
    endIndex: numEndInclusive,
  };

  const captionEntry: IDocCaptionEntry = {
    id: captionId,
    category: categoryKey,
    prefixLabel,
    seqNumber,
    number: seqNumber,
    title: cleanTitle,
    anchorIndex: lineStart,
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
        fieldInstr: seqInstrText,
        fieldSimple: true,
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
  // Auto-renumber all captions in document order AND auto-refresh all cross-references & TOF!
  recalculateDocCaptionsAndCrossRefs(nextSnapshot);

  const refreshedCaptions = listDocCaptions(nextSnapshot);
  const updatedCap = refreshedCaptions.find((c) => c.id === captionId) ?? captionEntry;
  const liveEndOff = updatedCap.endIndex !== undefined ? updatedCap.endIndex + 2 : crPos + 1;

  return {
    snapshot: nextSnapshot,
    caption: updatedCap,
    endOffset: Math.min(Math.max(0, nextSnapshot.body!.dataStream.length - 2), liveEndOff),
  };
}

export function listDocCaptions(snapshot: Partial<IDocumentData> | null | undefined): IDocCaptionEntry[] {
  const body = snapshot?.body;
  const stream = body?.dataStream ?? '';
  const fields = listDocFields(snapshot);
  const out: IDocCaptionEntry[] = [];
  const seenIds = new Set<string>();

  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'caption' && props.caption) {
      const cap = props.caption as IDocCaptionEntry;
      const normCat = normalizeDocCaptionCategory(cap.category, cap.prefixLabel);
      const linkedField = fields.find((f) => f.id === cap.fieldId);
      const fallbackNum = cap.seqNumber ?? cap.number ?? 1;
      const liveNum = linkedField ? Number(linkedField.value) || fallbackNum : fallbackNum;
      const liveText = stream.slice(r.startIndex, r.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '');
      const extractedTitle =
        cap.title !== undefined
          ? cap.title
          : liveText.replace(/^[^：:]+[：:]\s*/, '').trim();
      const id = r.rangeId || cap.id;
      seenIds.add(id);
      out.push({
        ...Tools.deepClone(cap),
        id,
        category: normCat.categoryKey,
        prefixLabel: cap.prefixLabel || normCat.prefixLabel,
        seqNumber: liveNum,
        number: liveNum,
        title: extractedTitle,
        anchorIndex: r.startIndex,
        fullText: liveText || `${normCat.prefixLabel} ${liveNum}${extractedTitle ? `：${extractedTitle}` : ''}`,
        startIndex: r.startIndex,
        endIndex: r.endIndex,
      });
    }
  }

  // Fallback to metadata/resource captions if snapshot has no customRanges populated yet
  if (out.length === 0) {
    const meta = readDocTemplateMetadataFromSnapshot(snapshot);
    for (const cap of meta.captions ?? []) {
      if (!cap || seenIds.has(cap.id)) continue;
      const normCat = normalizeDocCaptionCategory(cap.category, cap.prefixLabel);
      const seqNum = cap.seqNumber ?? cap.number ?? 1;
      const anchor = cap.anchorIndex ?? cap.startIndex ?? 0;
      out.push({
        ...Tools.deepClone(cap),
        category: normCat.categoryKey,
        prefixLabel: cap.prefixLabel || normCat.prefixLabel,
        seqNumber: seqNum,
        number: seqNum,
        anchorIndex: anchor,
        startIndex: cap.startIndex ?? anchor,
        fullText:
          cap.fullText ||
          `${cap.prefixLabel || normCat.prefixLabel} ${seqNum}${cap.title ? `：${cap.title}` : ''}`,
      });
    }
  }

  return out.sort((a, b) => a.anchorIndex - b.anchorIndex);
}

export function listDocCrossRefs(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocCrossReference[] {
  const body = snapshot?.body;
  const stream = body?.dataStream ?? '';
  const captions = listDocCaptions(snapshot);
  const out: IDocCrossReference[] = [];
  const seenIds = new Set<string>();

  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (!props) continue;
    const explicitXref = props.crossRef as IDocCrossReference | undefined;
    const rawInstr = String(props.fieldInstr || props.field?.instrText || '').trim();
    const isRefField = /^REF\s+/i.test(rawInstr);
    if (!explicitXref && !isRefField) continue;

    const tokens = rawInstr.replace(/^REF\s+/i, '').trim().split(/\s+/).filter(Boolean);
    const refTargetToken = tokens[0] || explicitXref?.bookmarkName || explicitXref?.targetCaptionId || '';
    const matchedCap = captions.find(
      (c) =>
        c.id === explicitXref?.targetCaptionId ||
        c.id === refTargetToken ||
        c.bookmarkName === refTargetToken
    );
    if (!explicitXref && !matchedCap && !refTargetToken.startsWith('_RefCap_') && !refTargetToken.startsWith('_Ref_')) {
      continue;
    }

    const displayMode: DocCrossRefDisplayMode =
      explicitXref?.displayMode ??
      (tokens.includes('\\p')
        ? 'pageNumber'
        : tokens.includes('\\f')
          ? 'fullCaption'
          : 'labelAndNumber');
    const liveRendered = stream
      .slice(r.startIndex, r.endIndex + 1)
      .replace(/[\r\n\u0000-\u001F]/g, '');
    const id = explicitXref?.id || r.rangeId;
    seenIds.add(id);
    out.push({
      id,
      targetCaptionId: matchedCap?.id || explicitXref?.targetCaptionId || refTargetToken,
      displayMode,
      renderedText: liveRendered || explicitXref?.renderedText || '',
      anchorIndex: r.startIndex,
      bookmarkName: matchedCap?.bookmarkName || explicitXref?.bookmarkName || refTargetToken,
      fieldId: r.rangeId,
      startIndex: r.startIndex,
      endIndex: r.endIndex,
    });
  }

  if (out.length === 0) {
    const meta = readDocTemplateMetadataFromSnapshot(snapshot);
    for (const xr of meta.crossRefs ?? []) {
      if (!xr || seenIds.has(xr.id)) continue;
      out.push({
        ...Tools.deepClone(xr),
        anchorIndex: xr.anchorIndex ?? xr.startIndex ?? 0,
      });
    }
  }

  return out.sort((a, b) => a.anchorIndex - b.anchorIndex);
}

export function insertCrossReferenceIntoSnapshot(
  sourceSnapshot: IDocumentData,
  targetBookmarkOrCaptionId: string,
  offset?: number,
  options?: {
    displayMode?: DocCrossRefDisplayMode;
    prefixText?: string;
  }
): {
  snapshot: IDocumentData;
  field: IDocFieldEntry;
  crossRef?: IDocCrossReference;
  endOffset: number;
} | null {
  const rawTarget = targetBookmarkOrCaptionId?.trim();
  if (!rawTarget || !sourceSnapshot.body) return null;

  const displayMode: DocCrossRefDisplayMode = options?.displayMode ?? 'labelAndNumber';
  const captions = listDocCaptions(sourceSnapshot);
  const hitCap = captions.find((c) => c.id === rawTarget || c.bookmarkName === rawTarget);

  let workingSnapshot = Tools.deepClone(sourceSnapshot);
  let insertAt = clampSafeInsertOffset(workingSnapshot.body!, offset);

  if (options?.prefixText) {
    workingSnapshot.body = spliceDocumentBodySpan(
      workingSnapshot.body!,
      insertAt,
      insertAt - 1,
      options.prefixText
    );
    insertAt += options.prefixText.length;
  }

  if (!hitCap) {
    return insertDocFieldIntoSnapshot(workingSnapshot, 'REF', `${rawTarget} \\h`, insertAt);
  }

  const bmName =
    hitCap.bookmarkName || `_RefCap_${hitCap.id.replace(/^cap_/, '').replace(/[^A-Za-z0-9_]/g, '_')}`;
  const modeSwitch =
    displayMode === 'pageNumber' ? ' \\p \\h' : displayMode === 'fullCaption' ? ' \\f \\h' : ' \\h';
  const instrArgs = `${bmName}${modeSwitch}`;
  const instrText = `REF ${instrArgs}`;
  const renderedText = formatCrossRefDisplayByMode(workingSnapshot, hitCap, displayMode);

  const xrefId = `xref_${generateRandomId(6)}`;
  const spliced = spliceDocumentBodySpan(
    workingSnapshot.body!,
    insertAt,
    insertAt - 1,
    renderedText,
    {
      textStyle: {
        cl: { rgb: '#2C53F1' },
        bg: { rgb: '#F3F5FF' },
      },
    }
  );

  const fieldEntry: IDocFieldEntry = {
    id: xrefId,
    fieldType: 'REF',
    instructionArgs: instrArgs,
    instrText,
    value: renderedText,
    sourceKind: 'simple',
    startIndex: insertAt,
    endIndex: insertAt + Math.max(0, renderedText.length - 1),
  };

  const crossRefEntry: IDocCrossReference = {
    id: xrefId,
    targetCaptionId: hitCap.id,
    displayMode,
    renderedText,
    anchorIndex: insertAt,
    bookmarkName: bmName,
    fieldId: xrefId,
    startIndex: insertAt,
    endIndex: insertAt + Math.max(0, renderedText.length - 1),
  };

  if (!spliced.customRanges) spliced.customRanges = [];
  spliced.customRanges.push({
    rangeId: xrefId,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: fieldEntry.startIndex!,
    endIndex: fieldEntry.endIndex!,
    properties: {
      yudaoBlockKind: 'docField',
      fieldInstr: instrText,
      fieldSimple: true,
      field: Tools.deepClone(fieldEntry),
      crossRef: Tools.deepClone(crossRefEntry),
    },
  });
  spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  workingSnapshot.body = spliced;

  const meta = readDocTemplateMetadataFromSnapshot(workingSnapshot);
  const refreshedCrossRefs = listDocCrossRefs(workingSnapshot);
  writeDocTemplateMetadataToSnapshot(workingSnapshot, {
    ...meta,
    docFields: {
      ...(meta.docFields ?? {}),
      [xrefId]: fieldEntry,
    },
    captions: listDocCaptions(workingSnapshot),
    crossRefs: refreshedCrossRefs,
  });

  return {
    snapshot: workingSnapshot,
    field: fieldEntry,
    crossRef: refreshedCrossRefs.find((x) => x.id === xrefId) ?? crossRefEntry,
    endOffset: insertAt + renderedText.length,
  };
}

export function buildTableOfFiguresEntries(
  docData: Partial<IDocumentData> | null | undefined,
  categoryFilter?: 'all' | DocCaptionCategory
): IDocTableOfFiguresItem[] {
  if (!docData) return [];
  const captions = listDocCaptions(docData);
  const filterKey =
    categoryFilter && categoryFilter !== 'all'
      ? normalizeDocCaptionCategory(categoryFilter).categoryKey
      : null;

  const out: IDocTableOfFiguresItem[] = [];
  for (const cap of captions) {
    const norm = normalizeDocCaptionCategory(cap.category, cap.prefixLabel);
    if (filterKey && norm.categoryKey !== filterKey) continue;
    const seq = cap.seqNumber ?? cap.number ?? 1;
    const pfx = cap.prefixLabel || norm.prefixLabel;
    const labelAndNumber = `${pfx} ${seq}`;
    const fullCaption = cap.title ? `${labelAndNumber}：${cap.title}` : labelAndNumber;
    const pageNumber = estimateDocOffsetPageNumber(docData, cap.anchorIndex ?? cap.startIndex ?? 0);
    out.push({
      captionId: cap.id,
      category: norm.categoryKey,
      prefixLabel: pfx,
      seqNumber: seq,
      title: cap.title || '',
      labelAndNumber,
      fullCaption,
      pageNumber,
      anchorIndex: cap.anchorIndex ?? cap.startIndex ?? 0,
      formattedLine: `${fullCaption}\t${pageNumber}`,
    });
  }
  return out;
}

export function insertTableOfFiguresIntoSnapshot(
  sourceSnapshot: IDocumentData,
  options?: {
    offset?: number;
    title?: string;
    category?: 'all' | DocCaptionCategory;
    showPageNumbers?: boolean;
  }
): { snapshot: IDocumentData; entries: IDocTableOfFiguresItem[]; endOffset: number } | null {
  if (!sourceSnapshot.body) return null;
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  recalculateDocCaptionsAndCrossRefs(nextSnapshot);

  const category = options?.category ?? 'all';
  const showPageNumbers = options?.showPageNumbers ?? true;
  const entries = buildTableOfFiguresEntries(nextSnapshot, category);
  const headerTitle =
    options?.title?.trim() ||
    (category === 'all'
      ? '图表目录'
      : `${normalizeDocCaptionCategory(category).prefixLabel}目录`);

  const lines: string[] = [headerTitle];
  if (entries.length === 0) {
    lines.push('（暂无题注条目）');
  } else {
    for (const item of entries) {
      lines.push(showPageNumbers ? `${item.fullCaption}\t${item.pageNumber}` : item.fullCaption);
    }
  }
  const tofStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);
  const body = nextSnapshot.body!;

  const existingRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'tableOfFigures'
  );
  if (existingRange && options?.offset === undefined) {
    const updatedBody = spliceMultiParagraphBodySpan(
      body,
      existingRange.startIndex,
      existingRange.endIndex,
      tofStream,
      {
        targetRangeId: existingRange.rangeId,
        updatedRangeProperties: {
          yudaoBlockKind: 'tableOfFigures',
          title: headerTitle,
          category,
          showPageNumbers,
        },
        textStyle: { fs: 10.5, cl: { rgb: '#31363F' } },
      }
    );
    applyTableOfFiguresParagraphStyles(updatedBody, existingRange.startIndex, lines, showPageNumbers);
    nextSnapshot.body = updatedBody;
    return {
      snapshot: nextSnapshot,
      entries,
      endOffset: existingRange.startIndex + tofStream.length,
    };
  }

  const insertAt = clampSafeInsertOffset(body, options?.offset);
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;
  const needsLeadingBreak = insertAt > hostStart;

  const fullChunk =
    (needsLeadingBreak ? DataStreamTreeTokenType.PARAGRAPH : '') +
    tofStream +
    DataStreamTreeTokenType.PARAGRAPH;
  const updatedBody = spliceMultiParagraphBodySpan(body, insertAt, insertAt - 1, fullChunk, {
    textStyle: { fs: 10.5, cl: { rgb: '#31363F' } },
  });

  const blockStart = needsLeadingBreak ? insertAt + 1 : insertAt;
  const blockEndInclusive = blockStart + tofStream.length - 1;
  applyTableOfFiguresParagraphStyles(updatedBody, blockStart, lines, showPageNumbers);

  if (!updatedBody.customRanges) updatedBody.customRanges = [];
  updatedBody.customRanges.push({
    rangeId: `tof_${generateRandomId(6)}`,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: blockStart,
    endIndex: blockEndInclusive,
    properties: {
      yudaoBlockKind: 'tableOfFigures',
      title: headerTitle,
      category,
      showPageNumbers,
    },
  });
  updatedBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  nextSnapshot.body = updatedBody;
  return {
    snapshot: nextSnapshot,
    entries,
    endOffset: Math.min(Math.max(0, updatedBody.dataStream.length - 2), blockEndInclusive + 2),
  };
}

function applyTableOfFiguresParagraphStyles(
  body: IDocumentBody,
  blockStart: number,
  lines: string[],
  showPageNumbers: boolean
): void {
  const titleEnd = blockStart + (lines[0]?.length ?? 0);
  if (titleEnd > blockStart) {
    body.textRuns = [
      ...(body.textRuns ?? []).filter((r) => r.ed <= blockStart || r.st >= titleEnd),
      { st: blockStart, ed: titleEnd, ts: { bl: 1, fs: 13, cl: { rgb: '#1B1C1F' } } },
    ].sort((a, b) => a.st - b.st || a.ed - b.ed);
  }
  if (!showPageNumbers || !body.paragraphs) return;

  const itemParaEnds = new Set<number>();
  let cursor = blockStart;
  lines.forEach((ln, idx) => {
    const pEnd = cursor + ln.length;
    if (idx > 0 && ln.includes('\t')) {
      itemParaEnds.add(pEnd);
    }
    cursor = pEnd + 1;
  });

  body.paragraphs = body.paragraphs.map((p) =>
    itemParaEnds.has(p.startIndex)
      ? {
          ...p,
          paragraphStyle: {
            ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
            yudaoTabStops: [{ positionPt: 440, alignment: 'right', leader: 'dot' }],
          } as any,
        }
      : p
  );
}

/**
 * Automatically renumbers all `'figure'` (`图 1`, `图 2`...), `'table'` (`表 1`, `表 2`...), and `'equation'`
 * captions in document order (`anchorIndex`), updates every `IDocCrossReference` & `REF` field text in
 * `docData.body.dataStream` (e.g. `见图 1` -> `见图 2`), refreshes any in-document Table of Figures,
 * and persists `YUDAO_DOCS_CAPTIONS` + `YUDAO_DOCS_CROSS_REFS` on `docData`.
 */
export function recalculateDocCaptionsAndCrossRefs(docData: IDocumentData): IDocumentData {
  if (!docData?.body) return docData;

  const counters: Record<DocCaptionCategoryKey, number> = {
    figure: 0,
    table: 0,
    equation: 0,
  };

  // Pass 1: Renumber all live caption ranges in ascending `startIndex` (`anchorIndex`) order
  const captionRangeIds = (docData.body.customRanges ?? [])
    .filter((r) => (r.properties as any)?.yudaoBlockKind === 'caption')
    .sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex)
    .map((r) => r.rangeId);

  for (const capRangeId of captionRangeIds) {
    const liveBody = docData.body!;
    const capRange = (liveBody.customRanges ?? []).find(
      (r) => r.rangeId === capRangeId && (r.properties as any)?.yudaoBlockKind === 'caption'
    );
    if (!capRange) continue;

    const rawCap = ((capRange.properties as any)?.caption ?? {}) as Partial<IDocCaptionEntry>;
    const norm = normalizeDocCaptionCategory(rawCap.category, rawCap.prefixLabel);
    const nextSeq = ++counters[norm.categoryKey];
    const nextNumStr = String(nextSeq);
    const seqInstrArgs = `${norm.ooxmlSeqIdent} \\* ARABIC`;
    const seqInstrText = `SEQ ${seqInstrArgs}`;

    // Locate the inner `SEQ` field range inside `[capRange.startIndex, capRange.endIndex]`
    const seqRange = (liveBody.customRanges ?? []).find((r) => {
      if (r.rangeId === rawCap.fieldId) return true;
      if (r.startIndex < capRange.startIndex || r.endIndex > capRange.endIndex) return false;
      const p = r.properties as Record<string, any> | undefined;
      const instr = String(p?.fieldInstr || p?.field?.instrText || '');
      return /^SEQ\b/i.test(instr.trim());
    });

    if (seqRange) {
      const curNumStr = liveBody.dataStream
        .slice(seqRange.startIndex, seqRange.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      const nextSeqField: IDocFieldEntry = {
        ...((seqRange.properties as any)?.field ?? {}),
        id: seqRange.rangeId,
        fieldType: 'SEQ',
        instructionArgs: seqInstrArgs,
        instrText: seqInstrText,
        value: nextNumStr,
        sourceKind: 'simple',
        startIndex: seqRange.startIndex,
        endIndex: seqRange.startIndex + nextNumStr.length - 1,
      };
      if (curNumStr !== nextNumStr) {
        docData.body = spliceDocumentBodySpan(
          liveBody,
          seqRange.startIndex,
          seqRange.endIndex,
          nextNumStr,
          {
            targetRangeId: seqRange.rangeId,
            updatedRangeProperties: {
              yudaoBlockKind: 'docField',
              fieldInstr: seqInstrText,
              fieldSimple: true,
              field: Tools.deepClone(nextSeqField),
            },
            textStyle: { fs: 10, bl: 1, cl: { rgb: '#31363F' } },
          }
        );
      } else {
        seqRange.properties = {
          ...(seqRange.properties ?? {}),
          yudaoBlockKind: 'docField',
          fieldInstr: seqInstrText,
          fieldSimple: true,
          field: Tools.deepClone(nextSeqField),
        };
      }
    } else {
      // Direct caption line rewrite if inner SEQ range was absent
      const expectedLine = `${norm.prefixLabel} ${nextNumStr}${rawCap.title ? `：${rawCap.title}` : ''}`;
      const curLine = liveBody.dataStream
        .slice(capRange.startIndex, capRange.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      if (curLine !== expectedLine) {
        docData.body = spliceDocumentBodySpan(
          liveBody,
          capRange.startIndex,
          capRange.endIndex,
          expectedLine,
          {
            targetRangeId: capRange.rangeId,
            textStyle: { fs: 10, bl: 1, cl: { rgb: '#31363F' } },
          }
        );
      }
    }

    // Sync updated `caption` properties on the re-shifted `capRange`
    const refreshedCapRange = (docData.body!.customRanges ?? []).find(
      (r) => r.rangeId === capRangeId && (r.properties as any)?.yudaoBlockKind === 'caption'
    );
    if (refreshedCapRange) {
      const liveFull = docData.body!.dataStream
        .slice(refreshedCapRange.startIndex, refreshedCapRange.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      const cleanTitle =
        rawCap.title !== undefined
          ? rawCap.title
          : liveFull.replace(/^[^：:]+[：:]\s*/, '').trim();
      const bmName =
        rawCap.bookmarkName || `_RefCap_${capRangeId.replace(/^cap_/, '').replace(/[^A-Za-z0-9_]/g, '_')}`;
      const updatedCaption: IDocCaptionEntry = {
        id: capRangeId,
        category: norm.categoryKey,
        prefixLabel: norm.prefixLabel,
        seqNumber: nextSeq,
        number: nextSeq,
        title: cleanTitle,
        anchorIndex: refreshedCapRange.startIndex,
        fullText: liveFull || `${norm.prefixLabel} ${nextSeq}${cleanTitle ? `：${cleanTitle}` : ''}`,
        bookmarkName: bmName,
        fieldId: seqRange?.rangeId || rawCap.fieldId || '',
        startIndex: refreshedCapRange.startIndex,
        endIndex: refreshedCapRange.endIndex,
      };
      refreshedCapRange.properties = {
        ...(refreshedCapRange.properties ?? {}),
        yudaoBlockKind: 'caption',
        caption: Tools.deepClone(updatedCaption),
      };
    }
  }

  // Pass 2: Refresh all Cross-Reference (`IDocCrossReference` & `REF`) spans in `docData.body.dataStream`
  const captionsNow = listDocCaptions(docData);
  const xrefRangeIds = (docData.body!.customRanges ?? [])
    .filter((r) => {
      const p = r.properties as Record<string, any> | undefined;
      if (!p) return false;
      if (p.crossRef) return true;
      const instr = String(p.fieldInstr || p.field?.instrText || '').trim();
      return /^REF\s+/i.test(instr);
    })
    .sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex)
    .map((r) => r.rangeId);

  for (const xrRangeId of xrefRangeIds) {
    const liveBody = docData.body!;
    const xrRange = (liveBody.customRanges ?? []).find((r) => r.rangeId === xrRangeId);
    if (!xrRange) continue;
    const props = (xrRange.properties ?? {}) as Record<string, any>;
    const explicitXr = props.crossRef as IDocCrossReference | undefined;
    const rawInstr = String(props.fieldInstr || props.field?.instrText || '').trim();
    const tokens = rawInstr.replace(/^REF\s+/i, '').trim().split(/\s+/).filter(Boolean);
    const refTarget = tokens[0] || explicitXr?.bookmarkName || explicitXr?.targetCaptionId || '';

    const hitCap = captionsNow.find(
      (c) =>
        c.id === explicitXr?.targetCaptionId ||
        c.id === refTarget ||
        c.bookmarkName === refTarget
    );
    if (!hitCap) continue;

    const displayMode: DocCrossRefDisplayMode =
      explicitXr?.displayMode ??
      (tokens.includes('\\p')
        ? 'pageNumber'
        : tokens.includes('\\f')
          ? 'fullCaption'
          : 'labelAndNumber');
    const nextRendered = formatCrossRefDisplayByMode(docData, hitCap, displayMode);
    const curRendered = liveBody.dataStream
      .slice(xrRange.startIndex, xrRange.endIndex + 1)
      .replace(/[\r\n\u0000-\u001F]/g, '');

    const bmName =
    hitCap.bookmarkName || `_RefCap_${hitCap.id.replace(/^cap_/, '').replace(/[^A-Za-z0-9_]/g, '_')}`;
    const modeSwitch =
      displayMode === 'pageNumber' ? ' \\p \\h' : displayMode === 'fullCaption' ? ' \\f \\h' : ' \\h';
    const nextInstrArgs = `${bmName}${modeSwitch}`;
    const nextInstrText = `REF ${nextInstrArgs}`;

    const nextStart = xrRange.startIndex;
    const nextEnd = nextStart + Math.max(0, nextRendered.length - 1);
    const updatedField: IDocFieldEntry = {
      ...(props.field ?? {}),
      id: xrRangeId,
      fieldType: 'REF',
      instructionArgs: nextInstrArgs,
      instrText: nextInstrText,
      value: nextRendered,
      sourceKind: props.field?.sourceKind ?? 'simple',
      startIndex: nextStart,
      endIndex: nextEnd,
    };
    const updatedXref: IDocCrossReference = {
      id: explicitXr?.id || xrRangeId,
      targetCaptionId: hitCap.id,
      displayMode,
      renderedText: nextRendered,
      anchorIndex: nextStart,
      bookmarkName: bmName,
      fieldId: xrRangeId,
      startIndex: nextStart,
      endIndex: nextEnd,
    };

    const nextProps = {
      ...props,
      yudaoBlockKind: 'docField',
      fieldInstr: nextInstrText,
      fieldSimple: updatedField.sourceKind !== 'complex',
      field: Tools.deepClone(updatedField),
      crossRef: Tools.deepClone(updatedXref),
    };

    if (curRendered !== nextRendered) {
      docData.body = spliceDocumentBodySpan(
        liveBody,
        xrRange.startIndex,
        xrRange.endIndex,
        nextRendered,
        {
          targetRangeId: xrRangeId,
          updatedRangeProperties: nextProps,
          textStyle: props.field?.preserveStyle
            ? undefined
            : { cl: { rgb: '#2C53F1' }, bg: { rgb: '#F3F5FF' } },
        }
      );
    } else {
      xrRange.properties = nextProps;
    }
  }

  // Pass 3: Refresh existing Table of Figures block if present in document body
  const tofRange = (docData.body!.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'tableOfFigures'
  );
  if (tofRange) {
    const tProps = (tofRange.properties ?? {}) as Record<string, any>;
    const cat = (tProps.category ?? 'all') as 'all' | DocCaptionCategory;
    const showPg = tProps.showPageNumbers !== false;
    const hdrTitle = String(tProps.title || '图表目录');
    const items = buildTableOfFiguresEntries(docData, cat);
    const lines = [hdrTitle];
    if (items.length === 0) {
      lines.push('（暂无题注条目）');
    } else {
      for (const it of items) {
        lines.push(showPg ? `${it.fullCaption}\t${it.pageNumber}` : it.fullCaption);
      }
    }
    const tofStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);
    const updatedBody = spliceMultiParagraphBodySpan(
      docData.body!,
      tofRange.startIndex,
      tofRange.endIndex,
      tofStream,
      {
        targetRangeId: tofRange.rangeId,
        updatedRangeProperties: tProps,
        textStyle: { fs: 10.5, cl: { rgb: '#31363F' } },
      }
    );
    applyTableOfFiguresParagraphStyles(updatedBody, tofRange.startIndex, lines, showPg);
    docData.body = updatedBody;
  }

  // Persist refreshed `captions`, `crossRefs`, `docFields`, and `bookmarks` into resources
  const finalCaptions = listDocCaptions(docData);
  const finalCrossRefs = listDocCrossRefs(docData);
  const finalFieldsMap: Record<string, IDocFieldEntry> = {};
  for (const f of listDocFields(docData)) {
    finalFieldsMap[f.id] = f;
  }
  const meta = readDocTemplateMetadataFromSnapshot(docData);
  writeDocTemplateMetadataToSnapshot(docData, {
    ...meta,
    docFields: finalFieldsMap,
    captions: finalCaptions,
    crossRefs: finalCrossRefs,
    bookmarks: listDocBookmarks(docData),
  });

  return docData;
}

function resolveGbt7714TypeCode(source: IDocCitationSource): string {
  const raw = String(source.sourceType || source.type || '').trim();
  const upper = raw.toUpperCase();
  if (upper === 'J' || raw === 'journal') return 'J';
  if (upper === 'M' || raw === 'book') return 'M';
  if (upper === 'C' || raw === 'conference') return 'C';
  if (upper === 'EB/OL' || raw === 'online') return 'EB/OL';
  if (upper === 'S' || raw === 'standard') return 'S';
  if (upper === 'D' || raw === 'thesis') return 'D';
  if (upper === 'R' || raw === 'report') return 'R';
  if (upper === 'P' || raw === 'patent') return 'P';

  if (source.standardNumber) return 'S';
  if (source.journal) return 'J';
  if (source.conferenceName) return 'C';
  if (source.url && !source.publisher) return 'EB/OL';
  return 'M';
}

function hasExtendedCitationFields(source: IDocCitationSource): boolean {
  return Boolean(
    source.sourceType ||
      source.type ||
      source.journal ||
      source.conferenceName ||
      source.volume ||
      source.issue ||
      source.pages ||
      source.city ||
      source.url ||
      source.accessDate ||
      source.doi ||
      source.standardNumber
  );
}

function extractInTextAuthorLabel(authorStr: string, style: CitationStyle): string {
  const raw = (authorStr ?? '').trim();
  if (!raw) return 'Anon';

  const useAmpersand = style === 'APA' || style === 'Harvard';
  const hasCjk = /[\u4e00-\u9fa5]/.test(raw);
  if (hasCjk) {
    const parts = raw
      .split(/[,，;；、]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (parts.length <= 1) return parts[0] || raw;
    if (parts.length === 2) {
      return useAmpersand ? `${parts[0]} & ${parts[1]}` : `${parts[0]}、${parts[1]}`;
    }
    return `${parts[0]} 等`;
  }

  // Western author strings separated by `;` or ` and ` or `&`
  const multiBySemiOrAnd = raw
    .split(/\s*(?:;|&|\band\b)\s*/i)
    .map((s) => s.trim())
    .filter(Boolean);
  const toSurname = (person: string): string => {
    if (person.includes(',')) {
      return person.split(',')[0].trim();
    }
    const words = person.split(/\s+/).filter(Boolean);
    return words.length > 1 ? words[words.length - 1] : person;
  };

  if (multiBySemiOrAnd.length > 1) {
    if (multiBySemiOrAnd.length === 2) {
      return useAmpersand
        ? `${toSurname(multiBySemiOrAnd[0])} & ${toSurname(multiBySemiOrAnd[1])}`
        : `${toSurname(multiBySemiOrAnd[0])} and ${toSurname(multiBySemiOrAnd[1])}`;
    }
    return `${toSurname(multiBySemiOrAnd[0])} et al.`;
  }

  // Single `"Last, First"` vs `"Author1, Author2"`
  if (raw.includes(',')) {
    const commaParts = raw.split(',').map((s) => s.trim()).filter(Boolean);
    if (commaParts.length === 2 && /^[A-Z]\.?$|^[A-Z][a-z]+(\s+[A-Z]\.?)?$/.test(commaParts[1])) {
      return commaParts[0];
    }
    if (commaParts.length >= 3) {
      return `${toSurname(commaParts[0])} et al.`;
    }
  }

  return toSurname(raw);
}

function compressSortedCitationNumbers(nums: number[]): string {
  if (nums.length === 0) return '1';
  const sorted = Array.from(new Set(nums)).sort((a, b) => a - b);
  const segments: string[] = [];
  let i = 0;
  while (i < sorted.length) {
    let j = i;
    while (j + 1 < sorted.length && sorted[j + 1] === sorted[j] + 1) {
      j++;
    }
    const runLen = j - i + 1;
    if (runLen >= 3) {
      segments.push(`${sorted[i]}-${sorted[j]}`);
    } else if (runLen === 2) {
      segments.push(`${sorted[i]}, ${sorted[j]}`);
    } else {
      segments.push(String(sorted[i]));
    }
    i = j + 1;
  }
  return segments.join(', ');
}

export function formatCitationMarker(
  sources: IDocCitationSource[],
  citationIds: string | string[],
  style: CitationStyle = 'GBT7714',
  options?: { page?: string | number }
): string {
  const idList = Array.isArray(citationIds) ? citationIds : [citationIds];
  const resolved = idList
    .map((cid) => {
      const idx = sources.findIndex((s) => s.id === cid || s.tag === cid);
      return idx >= 0 ? { index: idx + 1, source: sources[idx] } : null;
    })
    .filter((x): x is { index: number; source: IDocCitationSource } => x !== null);

  const authorDateStyles = new Set<CitationStyle>([
    'APA',
    'MLA',
    'Chicago',
    'Harvard',
    'Turabian',
  ]);
  if (resolved.length === 0) {
    if (authorDateStyles.has(style)) return '(?)';
    if (style === 'Vancouver' || style === 'ACS') return '(1)';
    return '[1]';
  }

  const compressedNums = compressSortedCitationNumbers(resolved.map((r) => r.index));

  if (style === 'GBT7714' || style === 'IEEE' || style === 'AMA' || style === 'OSCOLA') {
    return `[${compressedNums}]`;
  }

  if (style === 'Vancouver' || style === 'ACS') {
    return `(${compressedNums})`;
  }

  if (style === 'Bluebook') {
    const parts = resolved.map(({ source }) => {
      const shortLbl = source.shortCitation?.trim() || source.title?.trim() || extractInTextAuthorLabel(source.author, 'Bluebook');
      const pg = options?.page !== undefined ? ` at ${options.page}` : source.pages ? `, ${source.pages}` : '';
      const yr = source.year ? ` (${source.year})` : '';
      return `${shortLbl}${pg}${yr}`;
    });
    return `(${parts.join('; ')})`;
  }

  if (style === 'APA') {
    const parts = resolved.map(({ source }) => {
      const authorLbl = extractInTextAuthorLabel(source.author, 'APA');
      const yr = source.year || 'n.d.';
      const pg = options?.page !== undefined ? `, p. ${options.page}` : '';
      return `${authorLbl}, ${yr}${pg}`;
    });
    return `(${parts.join('; ')})`;
  }

  if (style === 'Harvard') {
    const parts = resolved.map(({ source }) => {
      const authorLbl = extractInTextAuthorLabel(source.author, 'Harvard');
      const yr = source.year || 'n.d.';
      const pg = options?.page !== undefined ? `: ${options.page}` : '';
      return `${authorLbl}, ${yr}${pg}`;
    });
    return `(${parts.join('; ')})`;
  }

  if (style === 'Chicago' || style === 'Turabian') {
    const parts = resolved.map(({ source }) => {
      const authorLbl = extractInTextAuthorLabel(source.author, style);
      const yr = source.year || 'n.d.';
      const pg = options?.page !== undefined ? `, ${options.page}` : '';
      return `${authorLbl} ${yr}${pg}`;
    });
    return `(${parts.join('; ')})`;
  }

  // `MLA` (`(Author 42)`)
  const mlaParts = resolved.map(({ source }) => {
    const authorLbl = extractInTextAuthorLabel(source.author, 'MLA');
    const rawPage =
      options?.page !== undefined
        ? String(options.page).trim()
        : source.pages
          ? source.pages.split(/[-–—]/)[0].trim()
          : '';
    return rawPage ? `${authorLbl} ${rawPage}` : authorLbl;
  });
  return `(${mlaParts.join('; ')})`;
}

export function formatBibliographyEntry(
  source: IDocCitationSource,
  index: number,
  style: CitationStyle = 'GBT7714'
): string {
  const num = index >= 1 ? Math.floor(index) : 1;
  const author = (source.author ?? '').trim().replace(/\.$/, '');
  const title = (source.title ?? '').trim().replace(/\.$/, '');
  const year = (source.year ?? '').trim();
  const publisher = source.publisher?.trim();
  const journal = source.journal?.trim();
  const conf = source.conferenceName?.trim();
  const vol = source.volume?.trim();
  const issue = source.issue?.trim();
  const pages = source.pages?.trim();
  const city = source.city?.trim();
  const url = source.url?.trim();
  const doi = source.doi?.trim();

  if (style === 'APA') {
    let entry = `${author}. (${year || 'n.d.'}). ${title}.`;
    if (journal) {
      const volIssue = vol ? `, ${vol}${issue ? `(${issue})` : ''}` : issue ? ` (${issue})` : '';
      const pgPart = pages ? `, ${pages}` : '';
      entry += ` ${journal}${volIssue}${pgPart}.`;
    } else if (conf) {
      entry += ` In ${conf}${pages ? ` (pp. ${pages})` : ''}.${publisher ? ` ${publisher}.` : ''}`;
    } else if (publisher) {
      entry += ` ${publisher}.`;
    }
    if (doi) {
      const doiUrl = /^https?:\/\//i.test(doi) ? doi : `https://doi.org/${doi}`;
      entry += ` ${doiUrl}`;
    } else if (url) {
      entry += ` ${url}`;
    }
    return entry;
  }

  if (style === 'IEEE') {
    if (journal) {
      const volPart = vol ? `, vol. ${vol}` : '';
      const noPart = issue ? `, no. ${issue}` : '';
      const pgPart = pages ? `, pp. ${pages}` : '';
      return `[${num}] ${author}, "${title}," ${journal}${volPart}${noPart}${pgPart}, ${year}.`;
    }
    if (conf) {
      const pgPart = pages ? `, pp. ${pages}` : '';
      return `[${num}] ${author}, "${title}," in ${conf}${pgPart}, ${year}.`;
    }
    const pubPart = publisher ? `${publisher}, ` : '';
    const pgPart = pages ? `, pp. ${pages}` : '';
    return `[${num}] ${author}, ${title}. ${city ? `${city}: ` : ''}${pubPart}${year}${pgPart}.`;
  }

  if (style === 'MLA') {
    if (journal) {
      const volPart = vol ? `, vol. ${vol}` : '';
      const noPart = issue ? `, no. ${issue}` : '';
      const pgPart = pages ? `, pp. ${pages}` : '';
      return `${author}. "${title}." ${journal}${volPart}${noPart}, ${year}${pgPart}.`;
    }
    if (conf) {
      const pubPart = publisher ? `${publisher}, ` : '';
      const pgPart = pages ? `, pp. ${pages}` : '';
      return `${author}. "${title}." ${conf}, ${pubPart}${year}${pgPart}.`;
    }
    const pubPart = publisher ? `${publisher}, ` : '';
    const pgPart = pages ? `, pp. ${pages}` : '';
    return `${author}. ${title}. ${pubPart}${year}${pgPart}.`;
  }

  if (style === 'Chicago') {
    if (journal) {
      const volIssue = vol ? ` ${vol}${issue ? `, no. ${issue}` : ''}` : issue ? ` no. ${issue}` : '';
      const pgPart = pages ? `: ${pages}` : '';
      return `${author}. ${year || 'n.d.'}. "${title}." ${journal}${volIssue}${pgPart}.`;
    }
    const locPub = city && publisher ? `${city}: ${publisher}` : publisher || city || '';
    return `${author}. ${year || 'n.d.'}. ${title}.${locPub ? ` ${locPub}.` : ''}`;
  }

  if (style === 'Turabian') {
    if (journal) {
      const volIssue = vol ? ` ${vol}${issue ? `, no. ${issue}` : ''}` : issue ? ` no. ${issue}` : '';
      const yrPart = year ? ` (${year})` : '';
      const pgPart = pages ? `: ${pages}` : '';
      return `${author}. "${title}." ${journal}${volIssue}${yrPart}${pgPart}.`;
    }
    const locPub = city && publisher ? `${city}: ${publisher}, ${year || 'n.d.'}` : `${publisher || city || ''}${year ? `, ${year}` : ''}`.replace(/^,\s*/, '');
    return `${author}. ${title}.${locPub ? ` ${locPub}.` : ''}`;
  }

  if (style === 'Harvard') {
    if (journal) {
      const volIssue = vol ? `, ${vol}${issue ? `(${issue})` : ''}` : issue ? `(${issue})` : '';
      const pgPart = pages ? `, pp. ${pages}` : '';
      return `${author} (${year || 'n.d.'}) '${title}', ${journal}${volIssue}${pgPart}.`;
    }
    const locPub = city && publisher ? `${city}: ${publisher}` : publisher || city || '';
    return `${author} (${year || 'n.d.'}) ${title}.${locPub ? ` ${locPub}.` : ''}`;
  }

  if (style === 'Vancouver') {
    if (journal) {
      const volIssue = vol ? `;${vol}${issue ? `(${issue})` : ''}` : '';
      const pgPart = pages ? `:${pages}` : '';
      return `${num}. ${author}. ${title}. ${journal}. ${year || 'n.d.'}${volIssue}${pgPart}.`;
    }
    const locPub = city && publisher ? `${city}: ${publisher}; ` : publisher ? `${publisher}; ` : '';
    return `${num}. ${author}. ${title}. ${locPub}${year || 'n.d.'}.`;
  }

  if (style === 'AMA') {
    const doiSuffix = doi ? ` doi:${doi.replace(/^https?:\/\/doi\.org\//i, '')}` : '';
    if (journal) {
      const volIssue = vol ? `;${vol}${issue ? `(${issue})` : ''}` : '';
      const pgPart = pages ? `:${pages}` : '';
      return `${num}. ${author}. ${title}. ${journal}. ${year || 'n.d.'}${volIssue}${pgPart}.${doiSuffix}`;
    }
    const pubPart = publisher ? `${publisher}; ` : '';
    return `${num}. ${author}. ${title}. ${city ? `${city}: ` : ''}${pubPart}${year || 'n.d.'}.${doiSuffix}`;
  }

  if (style === 'Bluebook') {
    const isCaseOrStatute =
      source.type === 'case' ||
      source.type === 'statute' ||
      source.sourceType === 'case' ||
      source.sourceType === 'statute';
    const reporter = journal || publisher || '';
    const volReporter = vol && reporter ? `${vol} ${reporter}` : reporter || vol || '';
    const pgPart = pages ? ` ${pages}` : '';
    const yrPart = year ? ` (${year})` : '';
    if (isCaseOrStatute || !author) {
      return `${title}${volReporter ? `, ${volReporter}` : ''}${pgPart}${yrPart}.`;
    }
    return `${author}, ${title}${volReporter ? `, ${volReporter}` : ''}${pgPart}${yrPart}.`;
  }

  if (style === 'OSCOLA') {
    const authorPrefix = author ? `${author}, ` : '';
    if (journal) {
      const yrBracket = year ? `(${year})` : '(n.d.)';
      const volPart = vol ? ` ${vol}` : '';
      const pgPart = pages ? ` ${pages}` : '';
      return `${authorPrefix}'${title}' ${yrBracket}${volPart} ${journal}${pgPart}.`;
    }
    const pubYear = [publisher, year].filter(Boolean).join(' ');
    return `${authorPrefix}${title}${pubYear ? ` (${pubYear})` : ''}${pages ? ` ${pages}` : ''}.`;
  }

  if (style === 'ACS') {
    if (journal) {
      const yrPart = year ? ` ${year}` : '';
      const volPart = vol ? `, ${vol}` : '';
      const issPart = issue ? ` (${issue})` : '';
      const pgPart = pages ? `, ${pages}` : '';
      return `(${num}) ${author}. ${title}. ${journal}${yrPart}${volPart}${issPart}${pgPart}.`;
    }
    const pubCity = [publisher, city, year].filter(Boolean).join(', ');
    return `(${num}) ${author}. ${title};${pubCity ? ` ${pubCity}` : ''}${pages ? `; pp ${pages}` : ''}.`;
  }

  // Default: `GBT7714` (GB/T 7714-2015)
  const code = resolveGbt7714TypeCode(source);
  if (code === 'J') {
    const jName = journal || publisher || '';
    const volIssue = vol ? `, ${vol}${issue ? `(${issue})` : ''}` : issue ? `(${issue})` : '';
    const pgPart = pages ? `: ${pages}` : '';
    const venuePart = jName ? `${jName}, ${year}` : year;
    return `[${num}] ${author}. ${title}[J]. ${venuePart}${volIssue}${pgPart}.`;
  }
  if (code === 'C') {
    const confName = conf || publisher || '论文集';
    const cityPub =
      city && publisher && conf
        ? `${city}: ${publisher}, `
        : city
          ? `${city}: `
          : publisher && conf
            ? `${publisher}, `
            : '';
    const pgPart = pages ? `: ${pages}` : '';
    return `[${num}] ${author}. ${title}[C]//${confName}. ${cityPub}${year}${pgPart}.`;
  }
  if (code === 'EB/OL') {
    const pubPart = publisher ? `${publisher}, ` : '';
    const accPart = source.accessDate ? `[${source.accessDate}]` : '';
    const urlPart = url ? ` ${url}.` : '';
    return `[${num}] ${author}. ${title}[EB/OL]. ${pubPart}${year}${accPart}.${urlPart}`;
  }
  if (code === 'S') {
    const stdNo = source.standardNumber ? `${source.standardNumber} ` : '';
    const authorPart = author ? `${author}. ` : '';
    const cityPart = city ? `${city}: ` : '';
    const pubPart = publisher ? `${publisher}, ` : '';
    return `[${num}] ${authorPart}${stdNo}${title}[S]. ${cityPart}${pubPart}${year}.`;
  }
  const cityPart = city ? `${city}: ` : '';
  const pubPart = publisher ? `${publisher}, ` : '';
  const pgPart = pages ? `: ${pages}` : '';
  return `[${num}] ${author}. ${title}[${code}]. ${cityPart}${pubPart}${year}${pgPart}.`;
}

export function getDocCitationStyleFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): CitationStyle {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return meta.citationStyle ?? 'GBT7714';
}

export function insertCitationIntoSnapshot(
  sourceSnapshot: IDocumentData,
  source: IDocCitationSource | IDocCitationSource[],
  offset?: number,
  options?: { style?: CitationStyle; page?: string | number }
): { snapshot: IDocumentData; citationIndex: number; endOffset: number } | null {
  const body = sourceSnapshot.body;
  const inputSources = Array.isArray(source) ? source : [source];
  if (!body || inputSources.length === 0 || !inputSources[0]?.id) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const existingSources = [...(meta.citationSources ?? [])];
  const citationIds: string[] = [];
  let firstIdx = 0;

  inputSources.forEach((src, i) => {
    if (!src?.id) return;
    citationIds.push(src.id);
    let idx = existingSources.findIndex((s) => s.id === src.id);
    if (idx >= 0) {
      existingSources[idx] = Tools.deepClone(src);
    } else {
      existingSources.push(Tools.deepClone(src));
      idx = existingSources.length - 1;
    }
    if (i === 0) firstIdx = idx;
  });

  const effectiveStyle: CitationStyle = options?.style ?? meta.citationStyle ?? 'GBT7714';
  const citationNumber = firstIdx + 1;
  const badgeText = formatCitationMarker(existingSources, citationIds, effectiveStyle, {
    page: options?.page,
  });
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
      sourceId: citationIds[0],
      citationIds,
      citationNumber,
      style: effectiveStyle,
      ...(options?.page !== undefined ? { page: options.page } : {}),
    },
  });
  spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = spliced;

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    ...(options?.style ? { citationStyle: options.style } : {}),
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
  title?: string,
  style?: CitationStyle
): { snapshot: IDocumentData; lineCount: number; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const sources = listDocCitations(nextSnapshot);
  const effectiveStyle: CitationStyle | undefined = style ?? meta.citationStyle;

  if (style && meta.citationStyle !== style) {
    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...meta,
      citationStyle: style,
    });
  }

  const lines: string[] = [title?.trim() || '参考文献'];
  if (sources.length === 0) {
    lines.push('（暂无引文条目）');
  } else {
    const useStandardFormatter =
      effectiveStyle !== undefined || sources.some((src) => hasExtendedCitationFields(src));
    sources.forEach((src, idx) => {
      if (useStandardFormatter) {
        lines.push(formatBibliographyEntry(src, idx + 1, effectiveStyle ?? 'GBT7714'));
      } else {
        const pub = src.publisher ? `${src.publisher}, ` : '';
        lines.push(`[${idx + 1}] ${src.author}. ${src.title}. ${pub}${src.year}.`);
      }
    });
  }
  const bibStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);

  const existingRange = (nextBody.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'bibliography'
  );
  if (existingRange && offset === undefined) {
    const prevTitle = (existingRange.properties as any)?.title;
    const resolvedTitle = title?.trim() || prevTitle || '参考文献';
    lines[0] = resolvedTitle;
    const updatedStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);
    const updatedBody = spliceMultiParagraphBodySpan(
      nextBody,
      existingRange.startIndex,
      existingRange.endIndex,
      updatedStream,
      {
        targetRangeId: existingRange.rangeId,
        updatedRangeProperties: {
          yudaoBlockKind: 'bibliography',
          title: resolvedTitle,
          ...(effectiveStyle ? { style: effectiveStyle } : {}),
        },
        textStyle: { fs: 10, cl: { rgb: '#31363F' } },
      }
    );
    const tEnd = existingRange.startIndex + lines[0].length;
    updatedBody.textRuns = [
      ...(updatedBody.textRuns ?? []).filter(
        (r) => r.ed <= existingRange.startIndex || r.st >= tEnd
      ),
      { st: existingRange.startIndex, ed: tEnd, ts: { bl: 1, fs: 12.5, cl: { rgb: '#1B1C1F' } } },
    ].sort((a, b) => a.st - b.st || a.ed - b.ed);
    nextSnapshot.body = updatedBody;
    return {
      snapshot: nextSnapshot,
      lineCount: lines.length,
      endOffset: existingRange.startIndex + updatedStream.length,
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
    properties: {
      yudaoBlockKind: 'bibliography',
      title: lines[0],
      ...(effectiveStyle ? { style: effectiveStyle } : {}),
    },
  });
  updatedBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  nextSnapshot.body = updatedBody;
  return {
    snapshot: nextSnapshot,
    lineCount: lines.length,
    endOffset: Math.min(Math.max(0, updatedBody.dataStream.length - 2), bibEndInclusive + 2),
  };
}

export function refreshCitationsAndBibliographyInSnapshot(
  sourceSnapshot: IDocumentData,
  style?: CitationStyle
): IDocumentData {
  if (!sourceSnapshot.body) return Tools.deepClone(sourceSnapshot);
  let workingSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(workingSnapshot);
  const effectiveStyle: CitationStyle = style ?? meta.citationStyle ?? 'GBT7714';
  writeDocTemplateMetadataToSnapshot(workingSnapshot, {
    ...meta,
    citationStyle: effectiveStyle,
  });

  const sources = listDocCitations(workingSnapshot);
  const citRangeIds = (workingSnapshot.body!.customRanges ?? [])
    .filter((r) => (r.properties as any)?.yudaoBlockKind === 'citation')
    .sort((a, b) => a.startIndex - b.startIndex)
    .map((r) => r.rangeId);

  for (const citRangeId of citRangeIds) {
    const liveBody = workingSnapshot.body!;
    const range = (liveBody.customRanges ?? []).find(
      (r) => r.rangeId === citRangeId && (r.properties as any)?.yudaoBlockKind === 'citation'
    );
    if (!range) continue;
    const props = (range.properties ?? {}) as Record<string, any>;
    const citationIds: string[] = Array.isArray(props.citationIds)
      ? props.citationIds
      : props.sourceId
        ? [String(props.sourceId)]
        : [];
    if (citationIds.length === 0) continue;

    const nextMarker = formatCitationMarker(sources, citationIds, effectiveStyle, {
      page: props.page,
    });
    const curMarker = liveBody.dataStream
      .slice(range.startIndex, range.endIndex + 1)
      .replace(/[\r\n\u0000-\u001F]/g, '');

    const nextProps = {
      ...props,
      yudaoBlockKind: 'citation',
      sourceId: citationIds[0],
      citationIds,
      style: effectiveStyle,
    };

    if (curMarker !== nextMarker) {
      workingSnapshot.body = spliceDocumentBodySpan(
        liveBody,
        range.startIndex,
        range.endIndex,
        nextMarker,
        {
          targetRangeId: citRangeId,
          updatedRangeProperties: nextProps,
          textStyle: {
            cl: { rgb: '#2C53F1' },
            fs: 9.5,
            bl: 1,
          },
        }
      );
    } else {
      range.properties = nextProps;
    }
  }

  const hasBibBlock = (workingSnapshot.body!.customRanges ?? []).some(
    (r) => (r.properties as any)?.yudaoBlockKind === 'bibliography'
  );
  if (hasBibBlock) {
    const bibRefreshed = insertBibliographyIntoSnapshot(
      workingSnapshot,
      undefined,
      undefined,
      effectiveStyle
    );
    if (bibRefreshed) {
      workingSnapshot = bibRefreshed.snapshot;
    }
  }

  return workingSnapshot;
}

export function normalizeCitationStyle(style: string | undefined): CitationStyle {
  const key = String(style || 'GBT7714').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  if (key === 'gb7714' || key === 'gbt7714') return 'GBT7714';
  if (key === 'apa') return 'APA';
  if (key === 'ieee') return 'IEEE';
  if (key === 'mla') return 'MLA';
  if (key === 'chicago') return 'Chicago';
  if (key === 'harvard') return 'Harvard';
  if (key === 'vancouver') return 'Vancouver';
  if (key === 'ama') return 'AMA';
  if (key === 'turabian') return 'Turabian';
  if (key === 'bluebook') return 'Bluebook';
  if (key === 'oscola') return 'OSCOLA';
  if (key === 'acs') return 'ACS';
  return 'GBT7714';
}

export function setDocCitationStyleInSnapshot(
  sourceSnapshot: IDocumentData,
  style: CitationStyle | string
): IDocumentData {
  return refreshCitationsAndBibliographyInSnapshot(
    sourceSnapshot,
    normalizeCitationStyle(style)
  );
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

// ============================================================================
// 6. Table of Authorities (`TA` / `TOA`, `generateDocTableOfAuthorities`)
// ============================================================================

export type CanonicalAuthorityCategory = IDocAuthorityCitation['category'];

const AUTHORITY_CATEGORY_ORDER: readonly DocAuthorityCategory[] = [
  'cases',
  'statutes',
  'otherAuthorities',
  'rules',
  'treatises',
  'regulations',
  'constitutionalProvisions',
  'other',
];

const AUTHORITY_CATEGORY_LABELS_ZH: Record<DocAuthorityCategory, string> = {
  cases: '判例与裁判文书',
  statutes: '法律与法规',
  otherAuthorities: '其他权威引证',
  rules: '规则与司法解释',
  treatises: '专著与学术文献',
  regulations: '规章与标准规范',
  constitutionalProvisions: '宪法性条款',
  other: '其他权威引证',
};

const AUTHORITY_CATEGORY_LABELS_EN: Record<DocAuthorityCategory, string> = {
  cases: 'Cases',
  statutes: 'Statutes',
  otherAuthorities: 'Other Authorities',
  rules: 'Rules',
  treatises: 'Treatises & Articles',
  regulations: 'Regulations & Standards',
  constitutionalProvisions: 'Constitutional Provisions',
  other: 'Other Authorities',
};

export function authorityCategoryToWordCode(category?: string): number {
  const normalized = normalizeAuthorityCategory(category);
  switch (normalized) {
    case 'cases':
      return 1;
    case 'statutes':
      return 2;
    case 'otherAuthorities':
      return 3;
    case 'rules':
      return 4;
    case 'treatises':
      return 5;
    case 'regulations':
      return 6;
    case 'constitutionalProvisions':
      return 7;
    default:
      return 3;
  }
}

export function wordCodeToAuthorityCategory(code?: number): CanonicalAuthorityCategory {
  switch (code) {
    case 1:
      return 'cases';
    case 2:
      return 'statutes';
    case 3:
      return 'otherAuthorities';
    case 4:
      return 'rules';
    case 5:
      return 'treatises';
    case 6:
      return 'regulations';
    case 7:
      return 'constitutionalProvisions';
    default:
      return 'otherAuthorities';
  }
}

export function normalizeAuthorityCategory(
  rawCategory?: string,
  fallbackTitle?: string,
  rawCode?: number
): CanonicalAuthorityCategory {
  const cleaned = String(rawCategory || '').trim().toLowerCase();
  if (cleaned === 'cases' || cleaned === 'case' || cleaned === '1') return 'cases';
  if (cleaned === 'statutes' || cleaned === 'statute' || cleaned === '2') return 'statutes';
  if (
    cleaned === 'otherauthorities' ||
    cleaned === 'other' ||
    cleaned === 'other_authorities' ||
    cleaned === '3'
  ) {
    return 'otherAuthorities';
  }
  if (cleaned === 'rules' || cleaned === 'rule' || cleaned === '4') return 'rules';
  if (cleaned === 'treatises' || cleaned === 'treatise' || cleaned === '5') return 'treatises';
  if (cleaned === 'regulations' || cleaned === 'regulation' || cleaned === '6') {
    return 'regulations';
  }
  if (
    cleaned === 'constitutionalprovisions' ||
    cleaned === 'constitutional' ||
    cleaned === 'constitution' ||
    cleaned === '7'
  ) {
    return 'constitutionalProvisions';
  }
  if (typeof rawCode === 'number' && rawCode >= 1 && rawCode <= 7) {
    return wordCodeToAuthorityCategory(rawCode);
  }
  if (fallbackTitle) {
    const inferred = inferAuthorityCategoryFromSource({ title: fallbackTitle }, rawCode);
    return inferred === 'other' ? 'otherAuthorities' : (inferred as CanonicalAuthorityCategory);
  }
  return 'cases';
}

function inferAuthorityCategoryFromSource(
  source: Partial<IDocCitationSource>,
  rawCode?: number
): DocAuthorityCategory {
  if (source.authorityCategory && AUTHORITY_CATEGORY_ORDER.includes(source.authorityCategory)) {
    return source.authorityCategory === 'other' ? 'otherAuthorities' : source.authorityCategory;
  }
  if (typeof rawCode === 'number' && rawCode >= 1 && rawCode <= 7) {
    return wordCodeToAuthorityCategory(rawCode);
  }

  const t = String(source.type || source.sourceType || '').toLowerCase();
  if (t === 'case') return 'cases';
  if (t === 'statute') return 'statutes';
  if (t === 'regulation' || t === 'standard' || t === 's') return 'regulations';
  if (t === 'treatise' || t === 'book' || t === 'journal' || t === 'm' || t === 'j') {
    return 'treatises';
  }

  const titleText = `${source.title || ''} ${source.journal || ''}`;
  if (/宪法|\bU\.S\.\s*Const\b|\bAmend\.\b/i.test(titleText)) return 'constitutionalProvisions';
  if (/司法解释|诉讼规则|Fed\.\s*R\.|Rule\s+\d+/i.test(titleText)) return 'rules';
  if (/\bv\.\s|\bvs\.\s|判决书|裁定书|指导案例|公报案例/i.test(titleText)) return 'cases';
  if (/法》|民法典|刑法|公司法|U\.S\.C\.|Stat\.|Act\b/i.test(titleText)) return 'statutes';
  if (/条例|规定|办法|标准|GB\/T|C\.F\.R\./i.test(titleText)) return 'regulations';
  if (source.author || source.journal || source.publisher) return 'treatises';
  return 'otherAuthorities';
}

export function buildTaFieldInstrText(spec: {
  shortCitation: string;
  longCitation?: string;
  category?: string;
  passim?: boolean;
}): string {
  const shortCit = (spec.shortCitation || spec.longCitation || '').trim();
  const longCit = (spec.longCitation || shortCit).trim();
  const code = authorityCategoryToWordCode(
    normalizeAuthorityCategory(spec.category, longCit)
  );
  const esc = (s: string) => s.replace(/\\/g, '\\\\').replace(/"/g, '\\"');
  return `TA \\l "${esc(longCit)}" \\s "${esc(shortCit)}" \\c ${code}${spec.passim ? ' \\p' : ''}`;
}

export function parseTaFieldInstrText(instr: string): {
  longCitation?: string;
  shortCitation?: string;
  categoryCode?: number;
  category?: CanonicalAuthorityCategory;
  passim?: boolean;
} | null {
  const trimmed = String(instr || '').trim();
  if (!/^TA\b/i.test(trimmed)) return null;
  const unesc = (s: string | undefined) =>
    s ? s.replace(/\\"/g, '"').replace(/\\\\/g, '\\').trim() : undefined;
  const lMatch =
    trimmed.match(/\\l\s+"((?:\\"|[^"])*)"/i) ?? trimmed.match(/\\l\s+(\S+)/i);
  const sMatch =
    trimmed.match(/\\s\s+"((?:\\"|[^"])*)"/i) ?? trimmed.match(/\\s\s+(\S+)/i);
  const cMatch = trimmed.match(/\\c\s+"?(\d+)"?/i);
  const hasPassim = /(?:^|\s)\\p(?:\s|$)/i.test(trimmed);
  const longCitation = unesc(lMatch?.[1]);
  const shortCitation = unesc(sMatch?.[1]) ?? longCitation;
  const categoryCode = cMatch ? Number(cMatch[1]) : undefined;
  if (!longCitation && !shortCitation) return null;
  return {
    longCitation: longCitation ?? shortCitation,
    shortCitation: shortCitation ?? longCitation,
    categoryCode,
    category: normalizeAuthorityCategory(undefined, longCitation ?? shortCitation, categoryCode),
    ...(hasPassim ? { passim: true } : {}),
  };
}

function parseTaFieldInstruction(instr: string): {
  longCitation?: string;
  shortCitation?: string;
  categoryCode?: number;
  passim?: boolean;
} {
  const full = parseTaFieldInstrText(instr.trim().toUpperCase().startsWith('TA') ? instr : `TA ${instr}`);
  return {
    longCitation: full?.longCitation,
    shortCitation: full?.shortCitation,
    categoryCode: full?.categoryCode,
    passim: full?.passim,
  };
}

export function buildToaFieldInstrText(options?: {
  category?: string | 'all';
  includePassim?: boolean;
  leader?: DocTableOfAuthoritiesLeader;
}): string {
  const cat = options?.category && options.category !== 'all'
    ? String(authorityCategoryToWordCode(options.category))
    : '0';
  const passimSwitch = options?.includePassim !== false ? ' \\p' : '';
  const leaderSwitch =
    options?.leader === 'hyphen'
      ? ' \\e "----"'
      : options?.leader === 'none'
        ? ' \\e " "'
        : '';
  return `TOA \\h \\c "${cat}"${passimSwitch}${leaderSwitch}`;
}

export function parseToaFieldInstrText(instr: string): {
  category: CanonicalAuthorityCategory | 'all';
  categoryCode: number;
  includePassim: boolean;
  leader: DocTableOfAuthoritiesLeader;
} {
  const trimmed = String(instr || '').trim();
  const cMatch = trimmed.match(/\\c\s+(?:&quot;|")?(\d+)(?:&quot;|")?/i);
  const code = cMatch ? Number(cMatch[1]) : 0;
  const category: CanonicalAuthorityCategory | 'all' =
    code >= 1 && code <= 7 ? wordCodeToAuthorityCategory(code) : 'all';
  const includePassim = /(?:^|\s)\\p(?:\s|$)/i.test(trimmed);
  const eMatch = trimmed.match(/\\e\s+(?:&quot;|")([^"&]*)(?:&quot;|")/i);
  const leaderRaw = eMatch?.[1] ?? '';
  const leader: DocTableOfAuthoritiesLeader = leaderRaw.includes('-')
    ? 'hyphen'
    : eMatch && !leaderRaw.trim()
      ? 'none'
      : 'dot';
  return {
    category,
    categoryCode: code,
    includePassim,
    leader,
  };
}

export function generateDocTableOfAuthorities(
  sourceSnapshot: IDocumentData,
  options?: IDocTableOfAuthoritiesOptions & { leader?: DocTableOfAuthoritiesLeader }
): IDocTableOfAuthoritiesResult {
  const workingSnap = Tools.deepClone(sourceSnapshot);
  const locale = options?.locale ?? (/^[A-Za-z\s]+$/.test(options?.title ?? '') && options?.title ? 'en-US' : 'zh-CN');
  const title =
    options?.title?.trim() || (locale === 'en-US' ? 'Table of Authorities' : '引证目录');
  const usePassim = options?.usePassim !== false;
  const passimThreshold = Math.max(2, options?.passimThreshold ?? 5);
  const leaderStyle: DocTableOfAuthoritiesLeader = options?.leader ?? 'dot';
  const leaderSeparator =
    leaderStyle === 'hyphen' ? ' ---- ' : leaderStyle === 'none' ? ' ' : ' .... ';
  const labels = locale === 'en-US' ? AUTHORITY_CATEGORY_LABELS_EN : AUTHORITY_CATEGORY_LABELS_ZH;

  const groupedByKey = new Map<
    string,
    {
      id: string;
      shortCitation: string;
      longCitation: string;
      category: DocAuthorityCategory;
      pages: Set<number>;
      occurrences: number;
      forcePassim: boolean;
    }
  >();

  const recordOccurrence = (
    key: string,
    info: {
      id?: string;
      shortCitation: string;
      longCitation: string;
      category: DocAuthorityCategory;
      pages: number[];
      forcePassim?: boolean;
    }
  ) => {
    const existing = groupedByKey.get(key);
    if (existing) {
      info.pages.forEach((p) => existing.pages.add(Math.max(1, Math.floor(p))));
      existing.occurrences += Math.max(1, info.pages.length);
      if (info.forcePassim) existing.forcePassim = true;
      return;
    }
    groupedByKey.set(key, {
      id: info.id || `toa_${generateRandomId(6)}`,
      shortCitation: info.shortCitation,
      longCitation: info.longCitation,
      category: info.category,
      pages: new Set(info.pages.map((p) => Math.max(1, Math.floor(p)))),
      occurrences: Math.max(1, info.pages.length),
      forcePassim: Boolean(info.forcePassim),
    });
  };

  // 1. Explicit `options.entries` if supplied
  for (const item of options?.entries ?? []) {
    if (!item?.longCitation?.trim()) continue;
    const longCit = item.longCitation.trim();
    const shortCit = item.shortCitation?.trim() || longCit;
    const cat = item.category ?? inferAuthorityCategoryFromSource({ title: longCit });
    const pages =
      Array.isArray(item.pages) && item.pages.length > 0
        ? item.pages
        : [typeof item.page === 'number' ? item.page : 1];
    recordOccurrence(`${cat}::${shortCit.toLowerCase()}`, {
      id: item.id,
      shortCitation: shortCit,
      longCitation: longCit,
      category: cat,
      pages,
    });
  }

  // 2. Scan `TA` fields and `citation` custom ranges in `workingSnap.body`
  const sources = listDocCitations(workingSnap);
  const effStyle = getDocCitationStyleFromSnapshot(workingSnap);
  const body = workingSnap.body;

  if (body) {
    for (const cr of body.customRanges ?? []) {
      const props = (cr.properties ?? {}) as Record<string, any>;
      const instr = String(props.instruction ?? props.fieldInstr ?? '').trim();
      if (/^TA\b/i.test(instr) || props.fieldType === 'TA' || props.yudaoBlockKind === 'taEntry') {
        const parsed = parseTaFieldInstruction(instr);
        const savedCit = (props.authorityCitation ?? {}) as Partial<IDocAuthorityCitation>;
        const longCit =
          parsed.longCitation ||
          savedCit.longCitation ||
          String(props.longCitation ?? '') ||
          body.dataStream
            .slice(cr.startIndex, cr.endIndex + 1)
            .replace(/[\r\n\u200B\u0000-\u001F]/g, '')
            .trim();
        if (!longCit) continue;
        const shortCit =
          parsed.shortCitation ||
          savedCit.shortCitation ||
          String(props.shortCitation ?? longCit);
        const rawPropCat = (props.category ?? savedCit.category) as string | undefined;
        const cat: DocAuthorityCategory = rawPropCat
          ? normalizeAuthorityCategory(rawPropCat, longCit, parsed.categoryCode)
          : inferAuthorityCategoryFromSource({ title: longCit }, parsed.categoryCode);
        const pg = estimateDocOffsetPageNumber(workingSnap, cr.startIndex);
        const forcePassim = Boolean(
          props.passim === true || savedCit.passim === true || parsed.passim === true
        );
        recordOccurrence(`${cat}::${shortCit.toLowerCase()}`, {
          id: cr.rangeId,
          shortCitation: shortCit,
          longCitation: longCit,
          category: cat,
          pages: [pg],
          forcePassim,
        });
        continue;
      }

      if (props.yudaoBlockKind === 'citation') {
        const cids: string[] = Array.isArray(props.citationIds)
          ? props.citationIds
          : props.sourceId
            ? [String(props.sourceId)]
            : [];
        const pg = estimateDocOffsetPageNumber(workingSnap, cr.startIndex);
        for (const cid of cids) {
          const srcIdx = sources.findIndex((s) => s.id === cid || s.tag === cid);
          if (srcIdx < 0) continue;
          const src = sources[srcIdx]!;
          const cat = inferAuthorityCategoryFromSource(src);
          const formatted = formatBibliographyEntry(src, srcIdx + 1, effStyle === 'GBT7714' ? 'Bluebook' : effStyle);
          const shortCit = src.shortCitation?.trim() || src.id || src.title;
          recordOccurrence(`${cat}::${src.id}`, {
            id: src.id,
            shortCitation: shortCit,
            longCitation: formatted,
            category: cat,
            pages: [pg],
          });
        }
      }
    }
  }

  // 3. Also include any registered `citationSources` that were not yet matched inline
  sources.forEach((src, idx) => {
    const cat = inferAuthorityCategoryFromSource(src);
    const key = `${cat}::${src.id}`;
    if (!groupedByKey.has(key)) {
      const formatted = formatBibliographyEntry(src, idx + 1, effStyle === 'GBT7714' ? 'Bluebook' : effStyle);
      recordOccurrence(key, {
        id: src.id,
        shortCitation: src.shortCitation?.trim() || src.id || src.title,
        longCitation: formatted,
        category: cat,
        pages: [1],
      });
    }
  });

  const allowedCategories = options?.categories?.length
    ? AUTHORITY_CATEGORY_ORDER.filter((c) => options.categories!.includes(c))
    : AUTHORITY_CATEGORY_ORDER;

  const sections: IDocTableOfAuthoritiesSection[] = [];
  const allEntries: IDocAuthorityEntry[] = [];
  const lines: string[] = [title];

  for (const cat of allowedCategories) {
    const catItems = Array.from(groupedByKey.values())
      .filter((item) => item.category === cat)
      .sort((a, b) => a.longCitation.localeCompare(b.longCitation));
    if (catItems.length === 0) continue;

    const sectionEntries: IDocAuthorityEntry[] = catItems.map((item) => {
      const sortedPages = Array.from(item.pages).sort((a, b) => a - b);
      const pageLabel =
        usePassim && (item.forcePassim || sortedPages.length >= passimThreshold)
          ? 'passim'
          : sortedPages.join(', ');
      const entry: IDocAuthorityEntry = {
        id: item.id,
        shortCitation: item.shortCitation,
        longCitation: item.longCitation,
        category: item.category,
        pages: sortedPages,
        pageLabel,
        occurrences: item.occurrences,
      };
      allEntries.push(entry);
      return entry;
    });

    const heading = labels[cat];
    sections.push({
      category: cat,
      heading,
      entries: sectionEntries,
    });
    lines.push(heading);
    for (const entry of sectionEntries) {
      lines.push(`${entry.longCitation}${leaderSeparator}${entry.pageLabel}`);
    }
  }

  if (sections.length === 0) {
    lines.push(locale === 'en-US' ? '(No authorities cited)' : '（暂无引证条目）');
  }

  if ((options?.insertIntoSnapshot || options?.offset !== undefined) && workingSnap.body) {
    const nextBody = workingSnap.body;
    const toaStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);
    const insertAt = clampSafeInsertOffset(nextBody, options?.offset);
    const sortedParas = [...(nextBody.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
    const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
    const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;
    const needsLeadingBreak = insertAt > hostStart;
    const fullChunk =
      (needsLeadingBreak ? DataStreamTreeTokenType.PARAGRAPH : '') +
      toaStream +
      DataStreamTreeTokenType.PARAGRAPH;
    const updatedBody = spliceMultiParagraphBodySpan(nextBody, insertAt, insertAt - 1, fullChunk, {
      textStyle: { fs: 10, cl: { rgb: '#31363F' } },
    });
    const toaStart = needsLeadingBreak ? insertAt + 1 : insertAt;
    const toaEndInclusive = toaStart + toaStream.length - 1;
    if (!updatedBody.customRanges) updatedBody.customRanges = [];
    updatedBody.customRanges.push({
      rangeId: `toa_${generateRandomId(6)}`,
      rangeType: CustomRangeType.FIELD,
      startIndex: toaStart,
      endIndex: toaEndInclusive,
      properties: {
        fieldType: 'TOA',
        instruction: 'TOA \\h',
        yudaoBlockKind: 'tableOfAuthorities',
        title,
      },
    });
    updatedBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
    workingSnap.body = updatedBody;
  }

  return {
    title,
    sections,
    entries: allEntries,
    lines,
    text: lines.join('\n'),
    snapshot: workingSnap,
  };
}

function applyToaTitleRun(body: IDocumentBody, blockStart: number, titleLen: number): void {
  const titleEnd = blockStart + titleLen;
  if (titleEnd <= blockStart) return;
  body.textRuns = [
    ...(body.textRuns ?? []).filter((r) => r.ed <= blockStart || r.st >= titleEnd),
    { st: blockStart, ed: titleEnd, ts: { bl: BooleanNumber.TRUE, fs: 13, cl: { rgb: '#1B1C1F' } } },
  ].sort((a, b) => a.st - b.st || a.ed - b.ed);
}

export function listDocAuthorityCitations(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocAuthorityCitation[] {
  const body = snapshot?.body;
  const out: IDocAuthorityCitation[] = [];

  for (const cr of body?.customRanges ?? []) {
    const props = (cr.properties ?? {}) as Record<string, any>;
    const instr = String(
      props.fieldInstr ?? props.instruction ?? props.field?.instrText ?? ''
    ).trim();
    const isTa =
      props.yudaoBlockKind === 'taEntry' ||
      props.fieldType === 'TA' ||
      props.field?.fieldType === 'TA' ||
      /^TA\b/i.test(instr);
    if (!isTa) continue;

    const saved = (props.authorityCitation ?? {}) as Partial<IDocAuthorityCitation>;
    const parsed = parseTaFieldInstrText(
      /^TA\b/i.test(instr) ? instr : `TA ${instr}`
    );
    const shortCitation =
      (saved.shortCitation || parsed?.shortCitation || props.shortCitation || '').trim();
    const longCitation =
      (saved.longCitation || parsed?.longCitation || props.longCitation || shortCitation).trim();
    if (!shortCitation && !longCitation) continue;

    const effectiveShort = shortCitation || longCitation;
    const effectiveLong = longCitation || effectiveShort;
    const category = normalizeAuthorityCategory(
      (saved.category ?? props.category) as string | undefined,
      effectiveLong,
      parsed?.categoryCode
    );
    const passim = Boolean(
      saved.passim === true || props.passim === true || parsed?.passim === true
    );
    const fullInstr = /^TA\b/i.test(instr)
      ? instr
      : buildTaFieldInstrText({
          shortCitation: effectiveShort,
          longCitation: effectiveLong,
          category,
          passim,
        });

    out.push({
      id: cr.rangeId,
      shortCitation: effectiveShort,
      longCitation: effectiveLong,
      category,
      ...(passim ? { passim: true } : {}),
      offset: cr.startIndex,
      instrText: fullInstr,
      pageNumber: snapshot ? estimateDocOffsetPageNumber(snapshot, cr.startIndex) : 1,
      startIndex: cr.startIndex,
      endIndex: cr.endIndex,
    });
  }

  if (out.length > 0) {
    return out.sort((a, b) => (a.startIndex ?? 0) - (b.startIndex ?? 0));
  }

  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (body?.customRanges) return [];
  return Tools.deepClone(meta.authorityCitations ?? []);
}

export function markAuthorityCitationInSnapshot(
  sourceSnapshot: IDocumentData,
  options: IDocMarkAuthorityCitationOptions
): { snapshot: IDocumentData; entry: IDocAuthorityCitation; endOffset: number } | null {
  if (!sourceSnapshot.body || !options?.shortCitation?.trim()) {
    return null;
  }

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const id = options.id || `ta_${generateRandomId(6)}`;
  const shortCitation = options.shortCitation.trim();
  const longCitation = (options.longCitation?.trim() || shortCitation).trim();
  const category = normalizeAuthorityCategory(options.category, longCitation);
  const passim = Boolean(options.passim);
  const instrText = buildTaFieldInstrText({
    shortCitation,
    longCitation,
    category,
    passim,
  });

  const maxOffset = Math.max(0, body.dataStream.length - 2);
  const insertAt =
    typeof options.offset === 'number'
      ? Math.min(Math.max(0, options.offset), maxOffset)
      : clampSafeInsertOffset(body, undefined);

  const markerChar = '\u200B';
  const spliced = spliceDocumentBodySpan(body, insertAt, insertAt - 1, markerChar);
  const pageNumber = estimateDocOffsetPageNumber(nextSnapshot, insertAt);

  const entry: IDocAuthorityCitation = {
    id,
    shortCitation,
    longCitation,
    category,
    ...(passim ? { passim: true } : {}),
    offset: insertAt,
    instrText,
    pageNumber,
    startIndex: insertAt,
    endIndex: insertAt,
  };

  if (!spliced.customRanges) spliced.customRanges = [];
  spliced.customRanges.push({
    rangeId: id,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: insertAt,
    endIndex: insertAt,
    properties: {
      yudaoBlockKind: 'taEntry',
      fieldType: 'TA',
      fieldInstr: instrText,
      instruction: instrText,
      shortCitation,
      longCitation,
      category,
      ...(passim ? { passim: true } : {}),
      authorityCitation: Tools.deepClone(entry),
    },
  });
  spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = spliced;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    authorityCitations: listDocAuthorityCitations(nextSnapshot),
  });

  return {
    snapshot: nextSnapshot,
    entry: listDocAuthorityCitations(nextSnapshot).find((e) => e.id === id) ?? entry,
    endOffset: insertAt + 1,
  };
}

export function removeAuthorityCitationFromSnapshot(
  sourceSnapshot: IDocumentData,
  id: string
): { snapshot: IDocumentData; removed: boolean } {
  if (!sourceSnapshot.body || !id) {
    return { snapshot: sourceSnapshot, removed: false };
  }

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  let body = nextSnapshot.body!;
  const targetIdx = (body.customRanges ?? []).findIndex((cr) => {
    if (cr.rangeId !== id) return false;
    const props = (cr.properties ?? {}) as Record<string, any>;
    const instr = String(
      props.fieldInstr ?? props.instruction ?? props.field?.instrText ?? ''
    ).trim();
    return (
      props.yudaoBlockKind === 'taEntry' ||
      props.fieldType === 'TA' ||
      props.field?.fieldType === 'TA' ||
      /^TA\b/i.test(instr)
    );
  });
  if (targetIdx < 0) {
    return { snapshot: sourceSnapshot, removed: false };
  }

  const target = body.customRanges![targetIdx]!;
  body.customRanges!.splice(targetIdx, 1);

  if (
    target.startIndex === target.endIndex &&
    body.dataStream[target.startIndex] === '\u200B'
  ) {
    body = spliceDocumentBodySpan(body, target.startIndex, target.endIndex, '');
  }
  nextSnapshot.body = body;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    authorityCitations: listDocAuthorityCitations(nextSnapshot),
  });

  return { snapshot: nextSnapshot, removed: true };
}

export function insertTableOfAuthoritiesIntoSnapshot(
  sourceSnapshot: IDocumentData,
  options?: IDocInsertTableOfAuthoritiesOptions
): {
  snapshot: IDocumentData;
  toaConfig: IDocTableOfAuthoritiesBlockConfig;
  endOffset: number;
} | null {
  if (!sourceSnapshot.body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const categoryOption =
    options?.category && options.category !== 'all'
      ? normalizeAuthorityCategory(options.category)
      : 'all';
  const includePassim = options?.includePassim !== false;
  const leader: DocTableOfAuthoritiesLeader = options?.leader ?? 'dot';
  const instrText = buildToaFieldInstrText({
    category: categoryOption,
    includePassim,
    leader,
  });

  const generated = generateDocTableOfAuthorities(nextSnapshot, {
    title: options?.title,
    locale: options?.locale,
    categories: categoryOption === 'all' ? undefined : [categoryOption],
    usePassim: includePassim,
    leader,
    insertIntoSnapshot: false,
  });

  const lines = generated.lines;
  const toaStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);
  const body = nextSnapshot.body!;
  const existingRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'tableOfAuthorities'
  );

  if (existingRange && options?.offset === undefined) {
    const id = existingRange.rangeId;
    const blockStart = existingRange.startIndex;
    const blockEndInclusive = blockStart + Math.max(0, toaStream.length - 1);
    const toaConfig: IDocTableOfAuthoritiesBlockConfig = {
      id,
      category: categoryOption,
      includePassim,
      leader,
      title: generated.title,
      instrText,
      startIndex: blockStart,
      endIndex: blockEndInclusive,
    };

    const updatedBody = spliceMultiParagraphBodySpan(
      body,
      existingRange.startIndex,
      existingRange.endIndex,
      toaStream,
      {
        targetRangeId: id,
        updatedRangeProperties: {
          fieldType: 'TOA',
          instruction: instrText,
          fieldInstr: instrText,
          yudaoBlockKind: 'tableOfAuthorities',
          title: generated.title,
          toaConfig: Tools.deepClone(toaConfig),
        },
        textStyle: { fs: 10, cl: { rgb: '#31363F' } },
      }
    );
    applyToaTitleRun(updatedBody, blockStart, lines[0]!.length);
    nextSnapshot.body = updatedBody;

    const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...meta,
      authorityCitations: listDocAuthorityCitations(nextSnapshot),
      toaConfig,
    });

    return {
      snapshot: nextSnapshot,
      toaConfig,
      endOffset: blockStart + toaStream.length,
    };
  }

  const insertAt = clampSafeInsertOffset(body, options?.offset);
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1]!.startIndex + 1 : 0;
  const needsLeadingBreak = insertAt > hostStart;

  const fullChunk =
    (needsLeadingBreak ? DataStreamTreeTokenType.PARAGRAPH : '') +
    toaStream +
    DataStreamTreeTokenType.PARAGRAPH;

  const updatedBody = spliceMultiParagraphBodySpan(body, insertAt, insertAt - 1, fullChunk, {
    textStyle: { fs: 10, cl: { rgb: '#31363F' } },
  });

  const blockStart = needsLeadingBreak ? insertAt + 1 : insertAt;
  const blockEndInclusive = blockStart + Math.max(0, toaStream.length - 1);
  applyToaTitleRun(updatedBody, blockStart, lines[0]!.length);

  const id = existingRange?.rangeId || `toa_${generateRandomId(6)}`;
  if (existingRange) {
    updatedBody.customRanges = (updatedBody.customRanges ?? []).filter(
      (r) => r.rangeId !== existingRange.rangeId
    );
  }
  const toaConfig: IDocTableOfAuthoritiesBlockConfig = {
    id,
    category: categoryOption,
    includePassim,
    leader,
    title: generated.title,
    instrText,
    startIndex: blockStart,
    endIndex: blockEndInclusive,
  };

  if (!updatedBody.customRanges) updatedBody.customRanges = [];
  updatedBody.customRanges.push({
    rangeId: id,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: blockStart,
    endIndex: blockEndInclusive,
    properties: {
      fieldType: 'TOA',
      instruction: instrText,
      fieldInstr: instrText,
      yudaoBlockKind: 'tableOfAuthorities',
      title: generated.title,
      toaConfig: Tools.deepClone(toaConfig),
    },
  });
  updatedBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = updatedBody;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    authorityCitations: listDocAuthorityCitations(nextSnapshot),
    toaConfig,
  });

  return {
    snapshot: nextSnapshot,
    toaConfig,
    endOffset: Math.min(Math.max(0, updatedBody.dataStream.length - 2), blockEndInclusive + 2),
  };
}

export function updateTableOfAuthoritiesInSnapshot(
  sourceSnapshot: IDocumentData
): { snapshot: IDocumentData; toaConfig: IDocTableOfAuthoritiesBlockConfig } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const existingRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'tableOfAuthorities'
  );
  if (!existingRange) return null;

  const props = (existingRange.properties ?? {}) as Record<string, any>;
  const savedCfg = (props.toaConfig ?? {}) as Partial<IDocTableOfAuthoritiesBlockConfig>;
  const parsedInstr = parseToaFieldInstrText(
    String(props.fieldInstr ?? props.instruction ?? savedCfg.instrText ?? '')
  );

  const refreshed = insertTableOfAuthoritiesIntoSnapshot(sourceSnapshot, {
    category: savedCfg.category ?? parsedInstr.category,
    includePassim:
      savedCfg.includePassim !== undefined
        ? savedCfg.includePassim
        : parsedInstr.includePassim,
    leader: savedCfg.leader ?? parsedInstr.leader,
    title: savedCfg.title ?? props.title,
  });
  if (!refreshed) return null;

  return {
    snapshot: refreshed.snapshot,
    toaConfig: refreshed.toaConfig,
  };
}
