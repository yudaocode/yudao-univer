import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { describe, expect, it } from 'vitest';
import {
  buildInkCustomShapePayload,
  buildPenSvgPath,
  ChartTypeString,
  convertBrushModelToPenModel,
  cycleInkPenAnchorPointType,
  deleteInkPenAnchor,
  findClosestInkPenHandle,
  findClosestInkPenSegment,
  FormulaShapeResultStatus,
  getInkModelBounds,
  getInkPenPreviewModel,
  type IInkBrushModel,
  IInkHostAdapterService,
  type IInkPenModel,
  type IInkPoint,
  IInkUIStateService,
  InkUIService,
  insertInkPenAnchorAt,
  isInkPenHandleVisible,
  moveInkPenAnchorPoint,
  setInkPenAnchorPointType,
  ShapeTypeEnum,
  UniverBoardsPlugin,
  UniverInkPlugin,
  UniverInkUIPlugin,
} from '../index';
import '../facade';

function evalCubic(p0: IInkPoint, p1: IInkPoint, p2: IInkPoint, p3: IInkPoint, t: number): IInkPoint {
  const mt = 1 - t;
  return {
    x: mt ** 3 * p0.x + 3 * mt ** 2 * t * p1.x + 3 * mt * t ** 2 * p2.x + t ** 3 * p3.x,
    y: mt ** 3 * p0.y + 3 * mt ** 2 * t * p1.y + 3 * mt * t ** 2 * p2.y + t ** 3 * p3.y,
  };
}

describe('v1.6.304 Vector Ink Pen/Brush Cubic Bezier Engine, Services & Chart/Shape Parity', () => {
  it('computes exact analytical cubic Bezier derivative extrema bounds via getInkModelBounds', () => {
    // Arch curve M 0 0 C 0 100 100 100 100 0 -> exact apex at t=0.5 is y=75 (not control-hull y=100, not anchor-only y=0)
    const archModel: IInkPenModel = {
      kind: 'pen',
      closed: false,
      anchors: [
        {
          id: 'a0',
          x: 0,
          y: 0,
          out: { x: 0, y: 100 },
          pointType: 'corner',
        },
        {
          id: 'a1',
          x: 100,
          y: 0,
          in: { x: 100, y: 100 },
          pointType: 'corner',
        },
      ],
    };

    const bounds = getInkModelBounds(archModel);
    expect(bounds.left).toBeCloseTo(0, 6);
    expect(bounds.top).toBeCloseTo(0, 6);
    expect(bounds.width).toBeCloseTo(100, 6);
    expect(bounds.height).toBeCloseTo(75, 6);

    const brushBounds = getInkModelBounds({
      kind: 'brush',
      color: '#2563EB',
      width: 4,
      opacity: 1,
      points: [
        { x: 15, y: 40, t: 0 },
        { x: 85, y: 10, t: 1 },
        { x: 55, y: 95, t: 2 },
      ],
    });
    expect(brushBounds).toEqual({ left: 15, top: 10, width: 70, height: 85 });
  });

  it('converts open and closed freehand brush strokes into smooth cubic Bezier pen models and normalized custom shape payloads', () => {
    const samplePoints = Array.from({ length: 25 }, (_, i) => {
      const t = i / 24;
      return {
        x: 20 + t * 200,
        y: 100 + Math.sin(t * Math.PI * 2) * 50,
        pressure: 0.6,
        t: i * 16,
      };
    });

    const brush: IInkBrushModel = {
      kind: 'brush',
      points: samplePoints,
      color: '#7C3AED',
      width: 4,
      opacity: 0.9,
    };

    const pen = convertBrushModelToPenModel(brush, 3);
    expect(pen.kind).toBe('pen');
    expect(pen.closed).toBe(false);
    expect(pen.color).toBe('#7C3AED');
    expect(pen.width).toBe(4);
    expect(pen.opacity).toBe(0.9);
    expect(pen.anchors.length).toBeGreaterThanOrEqual(3);
    expect(pen.anchors.length).toBeLessThan(samplePoints.length);

    // Interior smooth anchors must have colinear opposite in/out tangent handles
    const mid = pen.anchors[1];
    expect(mid.pointType).toBe('smooth');
    expect(mid.in).toBeDefined();
    expect(mid.out).toBeDefined();
    expect(mid.inHandle).toEqual(mid.in);
    expect(mid.outHandle).toEqual(mid.out);

    const vIn = { x: mid.in!.x - mid.x, y: mid.in!.y - mid.y };
    const vOut = { x: mid.out!.x - mid.x, y: mid.out!.y - mid.y };
    const cross = vIn.x * vOut.y - vIn.y * vOut.x;
    const dot = vIn.x * vOut.x + vIn.y * vOut.y;
    expect(Math.abs(cross)).toBeLessThan(1e-5);
    expect(dot).toBeLessThan(0);

    // Closed loop brush stroke preserves closed=true and Z command
    const circleSamples = Array.from({ length: 33 }, (_, i) => {
      const theta = (i / 32) * Math.PI * 2;
      return {
        x: 150 + Math.cos(theta) * 60,
        y: 150 + Math.sin(theta) * 60,
        t: i,
      };
    });
    const closedPen = convertBrushModelToPenModel(
      {
        kind: 'brush',
        points: circleSamples,
        color: '#059669',
        width: 3,
        opacity: 1,
      },
      2.5
    );
    expect(closedPen.closed).toBe(true);

    const payload = buildInkCustomShapePayload(closedPen);
    expect(payload.path).toContain('M ');
    expect(payload.path).toContain(' C ');
    expect(payload.path.endsWith('Z')).toBe(true);
    expect(payload.bounds.width).toBeGreaterThan(100);
    expect(payload.bounds.height).toBeGreaterThan(100);
    expect(payload.style.color).toBe('#059669');
    expect(payload.inkModel.kind).toBe('pen');
    expect(payload.shapeData.shapeType).toBe(ShapeTypeEnum.None);
    expect(payload.shapeData.isCustom).toBe(true);
  });

  it('preserves 100% identical curve geometry when subdividing a cubic Bezier via de Casteljau insertInkPenAnchorAt', () => {
    const p0 = { x: 10, y: 120 };
    const p1 = { x: 60, y: 10 };
    const p2 = { x: 190, y: 230 };
    const p3 = { x: 250, y: 80 };

    const original: IInkPenModel = {
      kind: 'pen',
      closed: false,
      anchors: [
        { id: 'a0', x: p0.x, y: p0.y, out: p1, pointType: 'smooth' },
        { id: 'a1', x: p3.x, y: p3.y, in: p2, pointType: 'smooth' },
      ],
    };

    // Hit-test point near t = 0.37 on the curve
    const targetT = 0.37;
    const ptOnCurve = evalCubic(p0, p1, p2, p3, targetT);
    const segHit = findClosestInkPenSegment(original, { x: ptOnCurve.x + 1.5, y: ptOnCurve.y - 1.5 }, 12);
    expect(segHit).not.toBeNull();
    expect(segHit!.segmentIndex).toBe(0);
    expect(segHit!.t).toBeGreaterThan(0.3);
    expect(segHit!.t).toBeLessThan(0.45);

    // Exact de Casteljau subdivision at t = 0.37
    const subdivided = insertInkPenAnchorAt(original, { segmentIndex: 0, t: targetT }, () => 'a_mid');
    expect(subdivided.anchors).toHaveLength(3);
    expect(subdivided.anchors[1].id).toBe('a_mid');
    expect(subdivided.anchors[1].x).toBeCloseTo(ptOnCurve.x, 9);
    expect(subdivided.anchors[1].y).toBeCloseTo(ptOnCurve.y, 9);

    // Bounds before & after subdivision must be identical
    const origBounds = getInkModelBounds(original);
    const subBounds = getInkModelBounds(subdivided);
    expect(subBounds.left).toBeCloseTo(origBounds.left, 8);
    expect(subBounds.top).toBeCloseTo(origBounds.top, 8);
    expect(subBounds.width).toBeCloseTo(origBounds.width, 8);
    expect(subBounds.height).toBeCloseTo(origBounds.height, 8);

    // Sample 40 points across the entire curve and verify 0 geometric deviation (< 1e-9)
    const [leftA, midA, rightA] = subdivided.anchors;
    for (let k = 0; k <= 40; k++) {
      const u = k / 40;
      const expected = evalCubic(p0, p1, p2, p3, u);
      const actual =
        u <= targetT
          ? evalCubic(leftA, leftA.out!, midA.in!, midA, targetT > 0 ? u / targetT : 0)
          : evalCubic(midA, midA.out!, rightA.in!, rightA, (u - targetT) / (1 - targetT));
      expect(actual.x).toBeCloseTo(expected.x, 8);
      expect(actual.y).toBeCloseTo(expected.y, 8);
    }
  });

  it('enforces anchor delta, smooth colinear angle, symmetric equal-length, corner independence, cycling, deletion, and visibility', () => {
    let model: IInkPenModel = {
      kind: 'pen',
      closed: false,
      anchors: [
        { id: 'a0', x: 0, y: 100, out: { x: 30, y: 100 }, pointType: 'corner' },
        {
          id: 'a1',
          x: 100,
          y: 100,
          in: { x: 80, y: 100 }, // length 20
          out: { x: 140, y: 100 }, // length 40
          pointType: 'smooth',
        },
        { id: 'a2', x: 200, y: 100, in: { x: 170, y: 100 }, pointType: 'corner' },
      ],
    };

    // 1. findClosestInkPenHandle & moveInkPenAnchorPoint on 'anchor' shifts both handles by delta
    const anchorHit = findClosestInkPenHandle(model, { x: 102, y: 99 }, 8);
    expect(anchorHit).not.toBeNull();
    expect(anchorHit!.kind).toBe('anchor');
    expect(anchorHit!.anchorId).toBe('a1');

    model = moveInkPenAnchorPoint(model, anchorHit!, { x: 110, y: 120 }); // dx=+10, dy=+20
    expect(model.anchors[1].x).toBe(110);
    expect(model.anchors[1].y).toBe(120);
    expect(model.anchors[1].in).toEqual({ x: 90, y: 120 });
    expect(model.anchors[1].out).toEqual({ x: 150, y: 120 });

    // 2. Moving 'out' on 'smooth' rotates 'in' to colinear opposite angle while keeping 'in' length = 20
    model = moveInkPenAnchorPoint(
      model,
      { kind: 'out', anchorId: 'a1' },
      { x: 110, y: 170 } // straight down (+0, +50) from (110, 120)
    );
    expect(model.anchors[1].out).toEqual({ x: 110, y: 170 });
    expect(model.anchors[1].in!.x).toBeCloseTo(110, 8);
    expect(model.anchors[1].in!.y).toBeCloseTo(100, 8); // length 20 straight up!

    // 3. Cycle pointType: smooth -> symmetric -> corner -> smooth
    model = cycleInkPenAnchorPointType(model, 1);
    expect(model.anchors[1].pointType).toBe('symmetric');
    model = moveInkPenAnchorPoint(
      model,
      { kind: 'out', anchorIndex: 1, anchorId: 'a1' },
      { x: 140, y: 160 } // (+30, +40) => length 50
    );
    expect(model.anchors[1].in!.x).toBeCloseTo(80, 8); // (110 - 30)
    expect(model.anchors[1].in!.y).toBeCloseTo(80, 8); // (120 - 40), equal length 50!

    model = cycleInkPenAnchorPointType(model, 1);
    expect(model.anchors[1].pointType).toBe('corner');
    const prevIn = { ...model.anchors[1].in! };
    model = moveInkPenAnchorPoint(
      model,
      { kind: 'out', anchorId: 'a1' },
      { x: 155, y: 90 }
    );
    // Corner mode keeps opposite handle independent
    expect(model.anchors[1].in).toEqual(prevIn);

    model = setInkPenAnchorPointType(model, 1, 'smooth');
    expect(model.anchors[1].pointType).toBe('smooth');

    // 4. Visibility & Preview & Delete
    expect(isInkPenHandleVisible(model, 0, 'in')).toBe(false);
    expect(isInkPenHandleVisible(model, 0, 'out')).toBe(true);
    expect(isInkPenHandleVisible(model, { kind: 'in', anchorId: 'a1' }, 1)).toBe(true);
    expect(isInkPenHandleVisible(model, { kind: 'in', anchorId: 'a1' }, 0)).toBe(false);

    const preview = getInkPenPreviewModel(model, { x: 260, y: 140 });
    expect(preview.anchors).toHaveLength(4);
    expect(buildPenSvgPath(preview)).toContain('260 140');

    const afterDelete = deleteInkPenAnchor(model, 1);
    expect(afterDelete.anchors.map((a) => a.id)).toEqual(['a0', 'a2']);
  });

  it('registers UniverInkPlugin & UniverInkUIPlugin services, zero-arg board.newChart(), and FormulaShapeResultChanged shapeRef/previousResult', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBoardsPlugin);
    univer.registerPlugin(UniverInkPlugin);
    univer.registerPlugin(UniverInkUIPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const injector = univer.__getInjector();

    // 1. Ink Host Adapter & UI State Services
    const hostService = injector.get(IInkHostAdapterService);
    const stateService = injector.get(IInkUIStateService);
    const uiService = injector.get(InkUIService);

    let hostStarted = false;
    const adapterDisp = hostService.registerAdapter({
      beginInkMode: (params) => {
        hostStarted = params.unitId === 'board-ink-test';
        return true;
      },
    });

    expect(
      uiService.beginInkMode({
        unitId: 'board-ink-test',
        subUnitId: 'page-1',
        tool: 'pen',
      })
    ).toBe(true);
    expect(hostStarted).toBe(true);
    expect(stateService.getState()).toMatchObject({
      active: true,
      toolbarVisible: true,
      tool: 'pen',
      session: { unitId: 'board-ink-test', subUnitId: 'page-1' },
    });

    stateService.setColor('#DC2626');
    stateService.setWidth(6);
    stateService.selectTool('highlighter');
    expect(stateService.getState().color).toBe('#DC2626');
    expect(stateService.getState().width).toBe(6);
    expect(stateService.getState().opacity).toBeCloseTo(0.38, 2);

    uiService.cancelInkMode();
    expect(stateService.getState().active).toBe(false);
    adapterDisp.dispose();

    // 2. Zero-arg and string-arg board.newChart(type?)
    const board = univerAPI.createBoard({ id: 'board-ink-test', name: 'Ink & Chart Board' });
    const defaultChart = board.newChart().insert()!;
    expect(defaultChart.getChart()?.chartType).toBe(ChartTypeString.Column);
    expect(defaultChart.chart?.chartType).toBe('column');
    expect(defaultChart.dataSource.categories.length).toBeGreaterThan(0);

    const lineChart = board.newChart(ChartTypeString.Line).setTitle('Trend').insert()!;
    expect(lineChart.chart?.chartType).toBe(ChartTypeString.Line);
    expect(lineChart.getType()).toBe(ChartTypeString.Line);
    lineChart
      .setTheme('univer-gradient-1')
      .setPalette(['#1677FF', '#52C41A'])
      .setLegend({ position: 'bottom' })
      .setAutoGradientFill(true)
      .setZOrder(0);
    expect(
      lineChart.setDataSource([
        ['Quarter', 'Revenue'],
        ['Q1', 120],
        ['Q2', 180],
      ])
    ).toBe(true);
    expect(lineChart.getCategories()).toEqual(['Q1', 'Q2']);
    expect(lineChart.getInfo().config.theme).toBe('univer-gradient-1');
    expect(await lineChart.exportImage({ format: 'svg' })).toContain('data:image/svg+xml');

    // 3. FormulaShapeResultChanged with shape, shapeRef, result, previousResult
    const fmlShape = board.insertShape({
      id: 'formula-shape-1',
      shapeType: ShapeTypeEnum.RoundRect,
      left: 100,
      top: 100,
      width: 200,
      height: 80,
    })!;

    const events: Array<{
      shapeId: string;
      refShapeId: string;
      prevText: string;
      nextText: string;
      status: string;
    }> = [];

    const evtDisp = univerAPI.addEvent(
      univerAPI.Event.FormulaShapeResultChanged,
      ({ shape, shapeRef, result, previousResult }) => {
        events.push({
          shapeId: shape?.getId() ?? '',
          refShapeId: shapeRef.shapeId,
          prevText: previousResult.displayText,
          nextText: result.displayText,
          status: result.status,
        });
      }
    );

    fmlShape.setFormula({ formula: '=1200+345.5', externalReferences: [] });
    expect(fmlShape.isFormulaShape()).toBe(true);
    fmlShape.setFormulaNumberFormat('$#,##0.00');

    expect(events).toHaveLength(2);
    expect(events[0]).toEqual({
      shapeId: 'formula-shape-1',
      refShapeId: 'formula-shape-1',
      prevText: '',
      nextText: '1545.5',
      status: FormulaShapeResultStatus.SUCCESS,
    });
    expect(events[1]).toEqual({
      shapeId: 'formula-shape-1',
      refShapeId: 'formula-shape-1',
      prevText: '1545.5',
      nextText: '$1,545.50',
      status: FormulaShapeResultStatus.SUCCESS,
    });

    evtDisp.dispose();
    univer.dispose();
  });
});
