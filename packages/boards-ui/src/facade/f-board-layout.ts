import type {
  IBoardLayoutAnalysis,
  IBoardLayoutIssue,
  IBoardPoint,
  IBoardRenderedLayoutInspectionOptions,
} from '@yudaocode/univer-boards';
import { isContainerLikeElement } from '@yudaocode/univer-boards';
import { FBoard } from '@yudaocode/univer-boards/facade';
import {
  IBoardUIRuntimeRegistry,
  measureBoardConnectorsWithRuntime,
  peekBoardUIRuntime,
} from '@yudaocode/univer-boards-ui';

export interface IFBoardLayoutUIMixin {
  analyzeRenderedLayout(
    focusPadding?: number | readonly string[],
    inspection?: IBoardRenderedLayoutInspectionOptions
  ): IBoardLayoutAnalysis | false;
}

function segmentsProperlyIntersect(
  p1: IBoardPoint,
  p2: IBoardPoint,
  q1: IBoardPoint,
  q2: IBoardPoint
): boolean {
  const orient = (a: IBoardPoint, b: IBoardPoint, c: IBoardPoint) =>
    (b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x);
  const d1 = orient(p1, p2, q1);
  const d2 = orient(p1, p2, q2);
  const d3 = orient(q1, q2, p1);
  const d4 = orient(q1, q2, p2);
  return (
    ((d1 > 1e-3 && d2 < -1e-3) || (d1 < -1e-3 && d2 > 1e-3)) &&
    ((d3 > 1e-3 && d4 < -1e-3) || (d3 < -1e-3 && d4 > 1e-3))
  );
}

export class FBoardLayoutUIMixin extends FBoard implements IFBoardLayoutUIMixin {
  override analyzeRenderedLayout(
    focusPaddingOrElementIds?: number | readonly string[],
    inspection?: IBoardRenderedLayoutInspectionOptions
  ): IBoardLayoutAnalysis | false {
    const snap = this.getModel().getSnapshot();
    const activePageId = this.getActivePageId();
    if (!snap.pages || !snap.pages[activePageId]) {
      return false;
    }

    const elementIds = Array.isArray(focusPaddingOrElementIds)
      ? focusPaddingOrElementIds
      : inspection?.elementIds;
    const focusPadding =
      typeof focusPaddingOrElementIds === 'number' ? focusPaddingOrElementIds : 0;

    const base = this.analyzeModelLayout(elementIds);
    const unitId = this.getId();
    const runtime = this._injector.has(IBoardUIRuntimeRegistry)
      ? this._injector.get(IBoardUIRuntimeRegistry).get(unitId)
      : peekBoardUIRuntime(unitId);
    const isMounted = Boolean(runtime?.isMounted());

    const measuredConnectors =
      inspection?.includeConnectors === false
        ? []
        : this._injector.has(IBoardUIRuntimeRegistry)
          ? this._injector
              .get(IBoardUIRuntimeRegistry)
              .measureRenderedConnectors(unitId, snap, elementIds)
          : measureBoardConnectorsWithRuntime(unitId, snap, elementIds);

    const issues: IBoardLayoutIssue[] = [...base.issues];
    const overlaps = [...base.overlaps];

    // 1. Detect crossing rendered connector paths
    for (let i = 0; i < measuredConnectors.length; i += 1) {
      const ca = measuredConnectors[i];
      for (let j = i + 1; j < measuredConnectors.length; j += 1) {
        const cb = measuredConnectors[j];
        let crossed = false;
        for (let si = 0; si < ca.points.length - 1 && !crossed; si += 1) {
          for (let sj = 0; sj < cb.points.length - 1 && !crossed; sj += 1) {
            if (
              segmentsProperlyIntersect(
                ca.points[si],
                ca.points[si + 1],
                cb.points[sj],
                cb.points[sj + 1]
              )
            ) {
              crossed = true;
            }
          }
        }
        if (crossed) {
          issues.push({
            kind: 'crossingConnector',
            elementIds: [ca.id, cb.id],
            severity: 'info',
            message: `Connectors ${ca.id} and ${cb.id} cross paths.`,
          });
        }
      }
    }

    // 2. Detect measured connector label bounding boxes overlapping leaf shapes
    if (inspection?.includeLabels !== false && measuredConnectors.length > 0) {
      const leafShapes = this.getModel()
        .getElementsOrdered()
        .filter(
          (el) =>
            !el.hidden &&
            el.type !== 'connector' &&
            el.type !== 'ink' &&
            !isContainerLikeElement(el)
        );
      for (const conn of measuredConnectors) {
        for (const lb of conn.labelBounds) {
          for (const shape of leafShapes) {
            const sb = this.getElementBounds(shape.id);
            if (!sb) continue;
            const ix = Math.max(0, Math.min(lb.right, sb.right) - Math.max(lb.left, sb.left));
            const iy = Math.max(0, Math.min(lb.bottom, sb.bottom) - Math.max(lb.top, sb.top));
            const area = ix * iy;
            if (area > 4) {
              overlaps.push({ firstId: conn.id, secondId: shape.id, area });
              issues.push({
                kind: 'overlap',
                elementIds: [conn.id, shape.id],
                severity: 'warning',
                message: `Connector label on ${conn.id} overlaps element ${shape.id} by ${Math.round(area)} sq px.`,
              });
            }
          }
        }
      }
    }

    let minLeft = base.boundingRect ? base.boundingRect.left : Infinity;
    let minTop = base.boundingRect ? base.boundingRect.top : Infinity;
    let maxRight = base.boundingRect
      ? (base.boundingRect.right ?? base.boundingRect.left + base.boundingRect.width)
      : -Infinity;
    let maxBottom = base.boundingRect
      ? (base.boundingRect.bottom ?? base.boundingRect.top + base.boundingRect.height)
      : -Infinity;

    for (const conn of measuredConnectors) {
      minLeft = Math.min(minLeft, conn.bounds.left);
      minTop = Math.min(minTop, conn.bounds.top);
      maxRight = Math.max(maxRight, conn.bounds.right);
      maxBottom = Math.max(maxBottom, conn.bounds.bottom);
    }

    const boundingRect =
      Number.isFinite(minLeft) && Number.isFinite(minTop)
        ? {
            left: minLeft - focusPadding,
            top: minTop - focusPadding,
            width: Math.max(1, maxRight - minLeft + focusPadding * 2),
            height: Math.max(1, maxBottom - minTop + focusPadding * 2),
            right: maxRight + focusPadding,
            bottom: maxBottom + focusPadding,
          }
        : null;

    return {
      elementCount: base.elementCount,
      boundingRect,
      overlaps,
      outOfContainerIds: base.outOfContainerIds,
      issues,
      rendered: isMounted,
      connectorPaths: measuredConnectors,
    };
  }
}

FBoard.extend(FBoardLayoutUIMixin);

declare module '@yudaocode/univer-boards/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FBoard extends IFBoardLayoutUIMixin {}
}
