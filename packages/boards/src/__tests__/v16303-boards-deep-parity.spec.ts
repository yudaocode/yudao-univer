import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  BoardTableDiagramPreset,
  ChartLinePointShape,
  ChartThemeName,
  ChartTypeString,
  createBoardContainerElement,
  createBoardStickyElement,
  createBoardSwimlaneElement,
  createBoardTextBoxShapeElement,
  createDefaultBoardUnitData,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  FormulaShapeResultStatus,
  importPdfBytesToBoardElements,
  importPptxBytesToBoardElements,
  resolveContainerAtPoint,
  resolveDropTargetAtPoint,
  resolveElementWorldPosition,
  UniverBoardsLatexUIPlugin,
  UniverBoardsPlugin,
} from '../index';
import '../facade';

const REQUIRED_39_ENUM_KEYS = [
  'ChartAggregationTarget',
  'ChartAllSeriesStyleTarget',
  'ChartAppearanceTarget',
  'ChartAreaLineStyle',
  'ChartAxisName',
  'ChartAxisPointerTarget',
  'ChartAxisTarget',
  'ChartAxisTickPosition',
  'ChartChordFocusMode',
  'ChartChordLabelPosition',
  'ChartChordRibbonColorMode',
  'ChartGaugeMode',
  'ChartGaugePointerShape',
  'ChartInvalidValueType',
  'ChartLabelAlignEnum',
  'ChartLegendPositionEnum',
  'ChartLinePointShape',
  'ChartMarkLineLabelPosition',
  'ChartPieLabelPosition',
  'ChartPieSecondaryPlotType',
  'ChartRadarShape',
  'ChartRelationChartLayoutEnum',
  'ChartSelectModeEnum',
  'ChartSemanticAxis',
  'ChartSeriesAxis',
  'ChartSeriesClearTarget',
  'ChartSeriesLabelPosition',
  'ChartSeriesTypeString',
  'ChartSunburstLabelPosition',
  'ChartThemeName',
  'ChartTitlePositionEnum',
  'ChartTreemapParentLabelLayout',
  'ChartTrendlineType',
  'ChartVisualMapType',
  'ChartWaterfallPointRole',
  'ChartWaterfallStackTypeEnum',
  'ChartWaterfallStyleTarget',
  'ChartWordCloudShapeEnum',
  'FormulaShapeResultStatus',
] as const;

describe('@yudaocode/univer-boards v1.6.303 deep enum/event parity, container hierarchy & PDF/PPTX export', () => {
  it('registers all 39 Chart* + FormulaShapeResultStatus enums and FormulaShapeResultChanged event on univerAPI', () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBoardsPlugin);
    univer.registerPlugin(UniverBoardsLatexUIPlugin);
    const univerAPI = FUniver.newAPI(univer);

    expect(REQUIRED_39_ENUM_KEYS).toHaveLength(39);
    const enumBag = univerAPI.Enum as unknown as Record<string, Record<string, unknown>>;
    for (const key of REQUIRED_39_ENUM_KEYS) {
      expect(enumBag[key], `Expected univerAPI.Enum.${key} to be defined`).toBeDefined();
      expect(Object.keys(enumBag[key]).length).toBeGreaterThan(0);
    }

    // Spot-check critical extended members flagged in deep-diff-v2
    expect(univerAPI.Enum.ChartLinePointShape).toBe(ChartLinePointShape);
    expect(univerAPI.Enum.ChartLinePointShape.EmptyArrow).toBe('emptyArrow');
    expect(univerAPI.Enum.ChartLinePointShape.EmptyCircle).toBe('emptyCircle');
    expect(univerAPI.Enum.ChartLinePointShape.EmptyDiamond).toBe('emptyDiamond');
    expect(univerAPI.Enum.ChartLinePointShape.EmptyPin).toBe('emptyPin');
    expect(univerAPI.Enum.ChartLinePointShape.EmptyRect).toBe('emptyRect');
    expect(univerAPI.Enum.ChartLinePointShape.EmptyRoundRect).toBe('emptyRoundRect');
    expect(univerAPI.Enum.ChartLinePointShape.EmptySquare).toBe('emptySquare');
    expect(univerAPI.Enum.ChartLinePointShape.EmptyTriangle).toBe('emptyTriangle');

    expect(univerAPI.Enum.ChartThemeName).toBe(ChartThemeName);
    expect(univerAPI.Enum.ChartThemeName.UniverGradient1).toBe('univerGradient1');
    expect(univerAPI.Enum.ChartThemeName.UniverGradient2).toBe('univerGradient2');
    expect(univerAPI.Enum.ChartThemeName.UniverGradient3).toBe('univerGradient3');
    expect(univerAPI.Enum.ChartThemeName.UniverGradient4).toBe('univerGradient4');
    expect(univerAPI.Enum.ChartThemeName.UniverGradient5).toBe('univerGradient5');
    expect(univerAPI.Enum.ChartThemeName.UniverGradient6).toBe('univerGradient6');

    expect(univerAPI.Enum.FormulaShapeResultStatus).toBe(FormulaShapeResultStatus);
    expect(univerAPI.Enum.FormulaShapeResultStatus.EMPTY).toBe('EMPTY');
    expect(univerAPI.Enum.FormulaShapeResultStatus.PENDING).toBe('PENDING');
    expect(univerAPI.Enum.FormulaShapeResultStatus.SUCCESS).toBe('SUCCESS');
    expect(univerAPI.Enum.FormulaShapeResultStatus.ERROR).toBe('ERROR');

    expect(univerAPI.Event.FormulaShapeResultChanged).toBe('FormulaShapeResultChanged');

    univer.dispose();
  });

  it('resolves recursive world coordinates and hit-tests multi-lane container drop targets cleanly', () => {
    const outer = createBoardContainerElement({
      id: 'outer-sys',
      left: 50,
      top: 60,
      width: 960,
      height: 540,
      title: 'SYSTEM BOUNDARY',
    });
    const swimlane = createBoardSwimlaneElement({
      id: 'delivery-lanes',
      parentId: outer.id,
      left: 40,
      top: 70,
      width: 750,
      height: 320,
      title: 'RELEASE PIPELINE',
      orientation: 'vertical',
      headerSize: 40,
      lanes: [
        { id: 'lane-build', title: 'BUILD', size: 250 },
        { id: 'lane-verify', title: 'VERIFY', size: 250 },
        { id: 'lane-deploy', title: 'DEPLOY', size: 250 },
      ],
    });
    const task = createBoardTextBoxShapeElement({
      id: 'task-canary',
      parentId: swimlane.id,
      laneId: 'lane-verify',
      left: 280,
      top: 90,
      width: 180,
      height: 60,
      text: 'Canary Smoke Gate',
    });

    const rawElements = {
      [outer.id]: outer,
      [swimlane.id]: swimlane,
      [task.id]: task,
    };

    // Even before syncBoardSnapshotHierarchy runs, resolveElementWorldPosition computes exact world coords
    expect(resolveElementWorldPosition(outer, rawElements)).toEqual({ x: 50, y: 60 });
    expect(resolveElementWorldPosition(swimlane, rawElements)).toEqual({ x: 90, y: 130 });
    expect(resolveElementWorldPosition(task, rawElements)).toEqual({ x: 370, y: 220 });

    const rawSnapshot = {
      elements: rawElements,
      elementOrder: [outer.id, swimlane.id, task.id],
    };

    // Hit-test inside 2nd vertical lane (world x: 90 + 250..500 = 340..590)
    expect(resolveContainerAtPoint(rawSnapshot, { x: 420, y: 250 })?.id).toBe('delivery-lanes');
    expect(
      resolveDropTargetAtPoint(rawSnapshot, { x: 420, y: 250 }, { draggedElementIds: [task.id] })
    ).toEqual({
      containerId: 'delivery-lanes',
      laneId: 'lane-verify',
    });

    // Hit-test inside 3rd vertical lane (world x: 590..840)
    expect(
      resolveDropTargetAtPoint(rawSnapshot, { x: 650, y: 250 }, { draggedElementIds: [task.id] })
    ).toEqual({
      containerId: 'delivery-lanes',
      laneId: 'lane-deploy',
    });

    // Dragging swimlane itself ignores swimlane & its descendants and resolves outer container
    expect(
      resolveDropTargetAtPoint(
        rawSnapshot,
        { x: 420, y: 250 },
        { draggedElementIds: [swimlane.id], onlySpatialContainers: true }
      )
    ).toEqual({
      containerId: 'outer-sys',
    });
  });

  it('exports multi-lane container swimlanes, nested child elements, board tables & charts to %PDF- and .pptx preserving titles and child content', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBoardsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const board = univerAPI.createBoard({
      id: 'export-deep-board',
      name: 'Enterprise Delivery Board',
    });

    const outer = createBoardContainerElement({
      id: 'outer-arch',
      left: 40,
      top: 40,
      width: 1100,
      height: 620,
      title: 'PLATFORM ARCHITECTURE DOMAIN',
      fillColor: '#F8FAFC',
      strokeColor: '#94A3B8',
    });
    const swimlane = createBoardSwimlaneElement({
      id: 'swimlane-stages',
      parentId: outer.id,
      left: 30,
      top: 60,
      width: 660,
      height: 300,
      title: 'WORKFLOW STAGES',
      orientation: 'vertical',
      headerSize: 40,
      lanes: [
        { id: 'lane-intake', title: 'INTAKE LANE', size: 220, color: '#EFF6FF' },
        { id: 'lane-review', title: 'REVIEW LANE', size: 220, color: '#FFFFFF' },
        { id: 'lane-ship', title: 'RELEASE LANE', size: 220, color: '#ECFDF5' },
      ],
    });
    const nestedCard = createBoardTextBoxShapeElement({
      id: 'card-nested',
      parentId: swimlane.id,
      laneId: 'lane-review',
      left: 240,
      top: 90,
      width: 180,
      height: 68,
      text: 'Security Audit Gate',
      fillColor: '#DBEAFE',
      strokeColor: '#2563EB',
    });
    const nestedSticky = createBoardStickyElement({
      id: 'sticky-nested',
      parentId: swimlane.id,
      laneId: 'lane-intake',
      left: 20,
      top: 90,
      width: 180,
      height: 80,
      text: 'RFC Spec Approved',
      fillColor: '#FEF3C7',
    });

    expect(board.addElements([outer, swimlane, nestedCard, nestedSticky])).toBe(true);

    const table = board.insertTable({
      id: 'sla-table',
      parentId: outer.id,
      left: 30,
      top: 390,
      width: 500,
      height: 160,
      title: 'SERVICE SLA MATRIX',
      headers: ['ServiceName', 'LatencyTarget', 'Availability'],
      rows: [
        ['OrderCore', 'P99 < 35ms', '99.99%'],
        ['BillingEngine', 'P99 < 60ms', '99.95%'],
      ],
      preset: BoardTableDiagramPreset.ERDEntity,
    });
    expect(table).not.toBeNull();

    const chart = board.insertChart(
      board
        .newChart()
        .setChartType(ChartTypeString.Column)
        .setTitle('THROUGHPUT BY STAGE')
        .setCategories(['Q1', 'Q2', 'Q3'])
        .setSeries([{ name: 'Deploys', values: [42, 68, 95], color: '#2563EB' }])
        .setPosition(740, 120)
        .setSize(340, 240)
    );
    expect(chart).not.toBeNull();

    const snapshot = board.save();

    // 1. Vector PDF Export verification (%PDF- header, valid PDFDocument, extracted text snippets)
    const pdfBytes = await exportBoardToPdfBytes(snapshot, { mode: 'full' });
    const pdfHeader = new TextDecoder('ascii').decode(pdfBytes.subarray(0, 5));
    expect(pdfHeader).toBe('%PDF-');
    const pdfDoc = await PDFDocument.load(pdfBytes);
    expect(pdfDoc.getPageCount()).toBe(1);
    const { width: pdfW, height: pdfH } = pdfDoc.getPages()[0].getSize();
    expect(pdfW).toBeGreaterThan(1000);
    expect(pdfH).toBeGreaterThan(600);

    // Also verify raw unsynced snapshot exports cleanly with resolved world coordinates
    const rawUnsynced = createDefaultBoardUnitData({
      id: 'raw-unsynced',
      name: 'Raw Unsynced Container Board',
      elements: {
        [outer.id]: outer,
        [swimlane.id]: swimlane,
        [nestedCard.id]: nestedCard,
      },
      elementOrder: [outer.id, swimlane.id, nestedCard.id],
    });
    const rawPdfBytes = await exportBoardToPdfBytes(rawUnsynced);
    expect(new TextDecoder('ascii').decode(rawPdfBytes.subarray(0, 5))).toBe('%PDF-');
    const tiledFromPdf = await importPdfBytesToBoardElements(pdfBytes);
    const pdfExtractedText = JSON.stringify(tiledFromPdf);
    expect(pdfExtractedText).toContain('PLATFORM ARCHITECTURE DOMAIN');
    expect(pdfExtractedText).toContain('WORKFLOW STAGES');
    expect(pdfExtractedText).toContain('INTAKE LANE');

    // 2. OpenXML .pptx Export verification (PK header, container/lane shapes, <a:tbl> cells, chart bars & round-trip)
    const pptxBytes = exportBoardToPptxBytes(snapshot, { mode: 'single' });
    expect(pptxBytes[0]).toBe(0x50);
    expect(pptxBytes[1]).toBe(0x4b);
    const pptxXmlText = new TextDecoder('utf-8', { fatal: false }).decode(pptxBytes);
    expect(pptxXmlText).toContain('PLATFORM ARCHITECTURE DOMAIN');
    expect(pptxXmlText).toContain('WORKFLOW STAGES');
    expect(pptxXmlText).toContain('INTAKE LANE');
    expect(pptxXmlText).toContain('REVIEW LANE');
    expect(pptxXmlText).toContain('RELEASE LANE');
    expect(pptxXmlText).toContain('Security Audit Gate');
    expect(pptxXmlText).toContain('RFC Spec Approved');
    expect(pptxXmlText).toContain('SERVICE SLA MATRIX');
    expect(pptxXmlText).toContain('<a:tbl>');
    expect(pptxXmlText).toContain('ServiceName');
    expect(pptxXmlText).toContain('OrderCore');
    expect(pptxXmlText).toContain('BillingEngine');
    expect(pptxXmlText).toContain('THROUGHPUT BY STAGE');

    const importedFromPptx = await importPptxBytesToBoardElements(pptxBytes);
    const importedTables = importedFromPptx.filter((el) => el.type === 'table');
    expect(importedTables.length).toBe(1);
    if (importedTables[0]?.type === 'table') {
      expect(importedTables[0].headers).toEqual([
        'ServiceName',
        'LatencyTarget',
        'Availability',
      ]);
      expect(importedTables[0].rows[0]).toEqual(['OrderCore', 'P99 < 35ms', '99.99%']);
    }

    univer.dispose();
  });
});
