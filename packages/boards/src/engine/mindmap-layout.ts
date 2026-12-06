import { Tools } from '@univerjs/core';
import {
  type IBoardElement,
  type IBoardMindmapElement,
  MINDMAP_BRANCH_PALETTE,
} from '../types/board-data';

export interface IMindmapLayoutOptions {
  horizontalGap?: number;
  verticalGap?: number;
}

const DEFAULT_H_GAP = 68;
const DEFAULT_V_GAP = 20;

export function getMindmapDescendantIds(
  elements: Record<string, IBoardElement> | IBoardElement[],
  nodeId: string
): string[] {
  const list = Array.isArray(elements) ? elements : Object.values(elements);
  const childrenByParent = new Map<string, string[]>();
  for (const el of list) {
    if (el.type === 'mindmap' && el.parentId) {
      const arr = childrenByParent.get(el.parentId) ?? [];
      arr.push(el.id);
      childrenByParent.set(el.parentId, arr);
    }
  }

  const descendants: string[] = [];
  const queue = [...(childrenByParent.get(nodeId) ?? [])];
  const visited = new Set<string>([nodeId]);
  while (queue.length > 0) {
    const curr = queue.shift()!;
    if (visited.has(curr)) continue;
    visited.add(curr);
    descendants.push(curr);
    const kids = childrenByParent.get(curr);
    if (kids) queue.push(...kids);
  }
  return descendants;
}

export function isMindmapNodeCollapsedHidden(
  node: IBoardMindmapElement,
  map: Record<string, IBoardElement>
): boolean {
  let currParentId = node.parentId;
  const visited = new Set<string>([node.id]);
  while (currParentId && !visited.has(currParentId)) {
    visited.add(currParentId);
    const parent = map[currParentId];
    if (!parent || parent.type !== 'mindmap') break;
    if (parent.collapsed) return true;
    currParentId = parent.parentId;
  }
  return false;
}

function computeSubtreeHeight(
  nodeId: string,
  map: Record<string, IBoardMindmapElement>,
  childrenMap: Map<string, string[]>,
  vGap: number,
  visited: Set<string>
): number {
  const node = map[nodeId];
  if (!node) return 44;
  if (visited.has(nodeId) || node.collapsed) {
    return node.height;
  }
  const nextVisited = new Set(visited);
  nextVisited.add(nodeId);

  const children = childrenMap.get(nodeId) ?? [];
  if (children.length === 0) {
    return node.height;
  }

  let childrenSpan = 0;
  for (let i = 0; i < children.length; i += 1) {
    if (i > 0) childrenSpan += vGap;
    childrenSpan += computeSubtreeHeight(children[i], map, childrenMap, vGap, nextVisited);
  }

  return Math.max(node.height, childrenSpan);
}

function assignSubtreePositions(
  nodeId: string,
  centerY: number,
  edgeX: number,
  side: 'right' | 'left',
  branchColor: string,
  map: Record<string, IBoardMindmapElement>,
  childrenMap: Map<string, string[]>,
  hGap: number,
  vGap: number,
  visited: Set<string>
): void {
  const node = map[nodeId];
  if (!node || visited.has(nodeId)) return;
  const nextVisited = new Set(visited);
  nextVisited.add(nodeId);

  node.x = side === 'right' ? edgeX : edgeX - node.width;
  node.y = Math.round(centerY - node.height / 2);
  node.direction = side;
  if (!node.branchColor) {
    node.branchColor = branchColor;
  }

  const children = childrenMap.get(nodeId) ?? [];
  if (children.length === 0) return;

  if (node.collapsed) {
    // Keep collapsed descendants neatly parked at parent center so no stray coordinates linger
    const descendants = getMindmapDescendantIds(map as unknown as Record<string, IBoardElement>, nodeId);
    for (const dId of descendants) {
      const desc = map[dId];
      if (desc) {
        desc.x = node.x;
        desc.y = node.y;
        desc.direction = side;
      }
    }
    return;
  }

  const childHeights = children.map((cid) =>
    computeSubtreeHeight(cid, map, childrenMap, vGap, nextVisited)
  );
  const totalHeight =
    childHeights.reduce((acc, h) => acc + h, 0) + Math.max(0, children.length - 1) * vGap;

  let cursorY = centerY - totalHeight / 2;
  const nextEdgeX = side === 'right' ? node.x + node.width + hGap : node.x - hGap;

  for (let i = 0; i < children.length; i += 1) {
    const cid = children[i];
    const ch = childHeights[i];
    const childCenterY = cursorY + ch / 2;
    const childNode = map[cid];
    const color = childNode?.branchColor || branchColor;
    assignSubtreePositions(
      cid,
      childCenterY,
      nextEdgeX,
      side,
      color,
      map,
      childrenMap,
      hGap,
      vGap,
      nextVisited
    );
    cursorY += ch + vGap;
  }
}

function layoutSingleRoot(
  rootId: string,
  mindmapNodes: Record<string, IBoardMindmapElement>,
  childrenMap: Map<string, string[]>,
  hGap: number,
  vGap: number
): void {
  const root = mindmapNodes[rootId];
  if (!root) return;

  const rootCenterY = root.y + root.height / 2;
  const topChildren = childrenMap.get(rootId) ?? [];
  if (topChildren.length === 0) return;

  if (root.collapsed) {
    const descendants = getMindmapDescendantIds(
      mindmapNodes as unknown as Record<string, IBoardElement>,
      rootId
    );
    for (const dId of descendants) {
      const desc = mindmapNodes[dId];
      if (desc) {
        desc.x = root.x;
        desc.y = root.y;
      }
    }
    return;
  }

  const rootDir = root.direction ?? 'both';
  const rightChildren: string[] = [];
  const leftChildren: string[] = [];

  topChildren.forEach((cid, idx) => {
    const child = mindmapNodes[cid];
    if (!child) return;
    if (rootDir === 'right') {
      rightChildren.push(cid);
    } else if (rootDir === 'left') {
      leftChildren.push(cid);
    } else if (child.direction === 'left') {
      leftChildren.push(cid);
    } else if (child.direction === 'right') {
      rightChildren.push(cid);
    } else if (topChildren.length <= 2) {
      rightChildren.push(cid);
    } else if (idx % 2 === 0) {
      rightChildren.push(cid);
    } else {
      leftChildren.push(cid);
    }
  });

  const visitedBase = new Set<string>([rootId]);

  if (rightChildren.length > 0) {
    const heights = rightChildren.map((cid) =>
      computeSubtreeHeight(cid, mindmapNodes, childrenMap, vGap, visitedBase)
    );
    const totalRight =
      heights.reduce((a, b) => a + b, 0) + Math.max(0, rightChildren.length - 1) * vGap;
    let cursorY = rootCenterY - totalRight / 2;
    const rightEdgeX = root.x + root.width + hGap;

    rightChildren.forEach((cid, idx) => {
      const ch = heights[idx];
      const child = mindmapNodes[cid];
      const color =
        child?.branchColor || MINDMAP_BRANCH_PALETTE[idx % MINDMAP_BRANCH_PALETTE.length];
      if (child) child.branchColor = color;
      assignSubtreePositions(
        cid,
        cursorY + ch / 2,
        rightEdgeX,
        'right',
        color,
        mindmapNodes,
        childrenMap,
        hGap,
        vGap,
        visitedBase
      );
      cursorY += ch + vGap;
    });
  }

  if (leftChildren.length > 0) {
    const heights = leftChildren.map((cid) =>
      computeSubtreeHeight(cid, mindmapNodes, childrenMap, vGap, visitedBase)
    );
    const totalLeft =
      heights.reduce((a, b) => a + b, 0) + Math.max(0, leftChildren.length - 1) * vGap;
    let cursorY = rootCenterY - totalLeft / 2;
    const leftEdgeX = root.x - hGap;

    leftChildren.forEach((cid, idx) => {
      const ch = heights[idx];
      const child = mindmapNodes[cid];
      const color =
        child?.branchColor ||
        MINDMAP_BRANCH_PALETTE[(rightChildren.length + idx) % MINDMAP_BRANCH_PALETTE.length];
      if (child) child.branchColor = color;
      assignSubtreePositions(
        cid,
        cursorY + ch / 2,
        leftEdgeX,
        'left',
        color,
        mindmapNodes,
        childrenMap,
        hGap,
        vGap,
        visitedBase
      );
      cursorY += ch + vGap;
    });
  }
}

export function layoutBoardMindmap(
  elements: IBoardElement[],
  rootId?: string,
  options?: IMindmapLayoutOptions
): IBoardElement[];
export function layoutBoardMindmap(
  elements: Record<string, IBoardElement>,
  rootId?: string,
  options?: IMindmapLayoutOptions
): Record<string, IBoardElement>;
export function layoutBoardMindmap(
  elements: Record<string, IBoardElement> | IBoardElement[],
  rootId?: string,
  options?: IMindmapLayoutOptions
): Record<string, IBoardElement> | IBoardElement[] {
  const hGap = options?.horizontalGap ?? DEFAULT_H_GAP;
  const vGap = options?.verticalGap ?? DEFAULT_V_GAP;

  const isArrayInput = Array.isArray(elements);
  const clonedList: IBoardElement[] = isArrayInput
    ? Tools.deepClone(elements)
    : Object.values(Tools.deepClone(elements));

  const fullMap: Record<string, IBoardElement> = {};
  const mindmapNodes: Record<string, IBoardMindmapElement> = {};
  const childrenMap = new Map<string, string[]>();

  for (const el of clonedList) {
    fullMap[el.id] = el;
    if (el.type === 'mindmap') {
      mindmapNodes[el.id] = el;
    }
  }

  for (const el of clonedList) {
    if (el.type === 'mindmap' && el.parentId && mindmapNodes[el.parentId]) {
      const arr = childrenMap.get(el.parentId) ?? [];
      arr.push(el.id);
      childrenMap.set(el.parentId, arr);
    }
  }

  if (rootId && mindmapNodes[rootId]) {
    layoutSingleRoot(rootId, mindmapNodes, childrenMap, hGap, vGap);
  } else {
    const roots = Object.values(mindmapNodes).filter(
      (n) => !n.parentId || !mindmapNodes[n.parentId]
    );
    let nextTreeTopY: number | null = null;
    for (const root of roots) {
      if (nextTreeTopY !== null && root.y < nextTreeTopY) {
        root.y = nextTreeTopY;
      }
      layoutSingleRoot(root.id, mindmapNodes, childrenMap, hGap, vGap);
      // Ensure multiple independent mindmap trees don't collide vertically
      const treeIds = [root.id, ...getMindmapDescendantIds(fullMap, root.id)];
      let maxTreeY = root.y + root.height;
      for (const tid of treeIds) {
        const m = mindmapNodes[tid];
        if (m && !isMindmapNodeCollapsedHidden(m, fullMap)) {
          maxTreeY = Math.max(maxTreeY, m.y + m.height);
        }
      }
      nextTreeTopY = maxTreeY + 60;
    }
  }

  for (const node of Object.values(mindmapNodes)) {
    node.transform = {
      ...(node.transform ?? {}),
      left: node.x,
      top: node.y,
      width: node.width,
      height: node.height,
      rotation: node.rotation ?? node.transform?.rotation ?? 0,
    };
  }

  if (isArrayInput) {
    return clonedList;
  }
  return fullMap;
}
