import {
  BooleanNumber,
  HorizontalAlign,
  ICommandService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FBase, FUniver } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  buildFrozenSlideTableTheme,
  ChartTypeBits,
  ChartTypeString,
  freezeSlideTableTheme,
  getSlideElementPermissionObjectId,
  getSlidePagePermissionObjectId,
  hasSlideTableStyleChanged,
  type IChartResourceSnapshot,
  type ISlideData,
  MergeSlideShapesCommand,
  PageElementTypeEnum,
  PageTypeEnum,
  PlaceholderTypeEnum,
  replaceSmartArtTextContent,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  ShapeLineCapEnum,
  ShapeLineDashEnum,
  ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  ShapeTextAutoFitType,
  ShapeTextDirection,
  ShapeTextWrapType,
  ShapeTypeEnum,
  SLIDE_MASTER_VIEW_PERMISSION_OBJECT_ID,
  SlideBackgroundTypeEnum,
  SlidePageSizePresetEnum,
  SlidePresentationBackgroundGraphicFitEnum,
  SlidePresentationBackgroundGraphicsTargetEnum,
  SlidePrintHandoutOrder,
  SlidePrintLayoutType,
  SlideTableBorderDashEnum,
  SlideTableBorderPresetEnum,
  SlideTableFillTypeEnum,
  SlideTableTextDirectionEnum,
  SlideTableVerticalAlignEnum,
  SlideTransitionTypeEnum,
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  UniverSlidesChartPlugin,
  UniverSlidesPlugin,
  UniverSlidesPrintPlugin,
  UniverSlidesTablePlugin,
  UniverSlidesThreadCommentPlugin,
} from '../index';
import {
  FConnectorShape,
  FGroup,
  FImage,
  FImageBuilder,
  FPageElement,
  FPresentation,
  FPresentationPermission,
  FShape,
  FShapeText,
  FSlide,
  FSlideChart,
  FSlideChartBuilder,
  FSlideObjectPermission,
  FSlideTable,
  FSlideTableBuilder,
  FSlideTableCell,
} from '../facade';
import SlidesEnUS from '../locale/en-US';
import SlidesZhCN from '../locale/zh-CN';

const SLIDE_WIDTH = 840;
const SLIDE_HEIGHT = 472.5;
const CARD_PADDING = { left: 18, top: 14, right: 18, bottom: 14 };

function createTourTextShape(options: {
  bold?: boolean;
  color: string;
  fontSize: number;
  height: number;
  id: string;
  left: number;
  text: string;
  top: number;
  width: number;
}) {
  return {
    id: options.id,
    type: PageElementTypeEnum.Shape,
    transform: {
      left: options.left,
      top: options.top,
      width: options.width,
      height: options.height,
      rotation: 0,
    },
    shapeData: {
      shapeType: ShapeTypeEnum.Rect,
      isTextBox: true,
      fill: { fillType: ShapeFillEnum.NoFill },
      stroke: { lineStrokeType: ShapeLineTypeEnum.NoLine },
      textRectPadding: { left: 0, top: 0, right: 0, bottom: 0 },
      shapeText: {
        isHorizontal: true,
        isRichText: false,
        text: options.text,
        color: options.color,
        fontFamily: 'Arial',
        fontSize: options.fontSize,
        bold: options.bold,
        autoFitType: ShapeTextAutoFitType.NormAutoFit,
        textWrap: ShapeTextWrapType.Square,
      },
    },
  };
}

function createTourCardShape(options: {
  bold?: boolean;
  color: string;
  fill: string;
  fontSize: number;
  height: number;
  id: string;
  left: number;
  shapeType?: ShapeTypeEnum;
  stroke: string;
  text: string;
  top: number;
  width: number;
}) {
  return {
    id: options.id,
    type: PageElementTypeEnum.Shape,
    transform: {
      left: options.left,
      top: options.top,
      width: options.width,
      height: options.height,
      rotation: 0,
    },
    shapeData: {
      shapeType: options.shapeType ?? ShapeTypeEnum.RoundRect,
      fill: { fillType: ShapeFillEnum.SolidFill, color: options.fill },
      stroke: { lineStrokeType: ShapeLineTypeEnum.SolidLine, color: options.stroke, width: 1 },
      textRectPadding: CARD_PADDING,
      shapeText: {
        isHorizontal: true,
        isRichText: false,
        text: options.text,
        color: options.color,
        fontFamily: 'Arial',
        fontSize: options.fontSize,
        bold: options.bold,
        autoFitType: ShapeTextAutoFitType.NormAutoFit,
        textWrap: ShapeTextWrapType.Square,
      },
    },
  };
}

function createTourContentSlide(
  id: string,
  chapter: string,
  title: string,
  subtitle: string,
  instruction: string
): Record<string, unknown> {
  const elements = [
    createTourTextShape({
      id: 'chapter',
      left: 54,
      top: 26,
      width: 700,
      height: 18,
      text: chapter,
      color: '#0F766E',
      fontSize: 10,
      bold: true,
    }),
    createTourTextShape({
      id: 'title',
      left: 54,
      top: 52,
      width: 732,
      height: 44,
      text: title,
      color: '#102A43',
      fontSize: 29,
      bold: true,
    }),
    createTourTextShape({
      id: 'subtitle',
      left: 56,
      top: 100,
      width: 730,
      height: 28,
      text: subtitle,
      color: '#627D98',
      fontSize: 13,
    }),
    createTourTextShape({
      id: 'instruction',
      left: 54,
      top: 435,
      width: 734,
      height: 22,
      text: instruction,
      color: '#0F766E',
      fontSize: 11,
      bold: true,
    }),
  ];
  return {
    id,
    pageType: PageTypeEnum.Slide,
    name: title,
    background: { type: SlideBackgroundTypeEnum.Solid, color: '#FFFFFF' },
    elementOrder: elements.map((el) => el.id),
    elements: Object.fromEntries(elements.map((el) => [el.id, el])),
  };
}

function buildOfficialHomeSlideData(): ISlideData {
  const chartSlide = createTourContentSlide(
    'visuals',
    '02  /  NATIVE CHARTS',
    'Every chart starts with real data',
    'Sample object counts in three presentation templates.',
    'TRY IT  ·  Select the chart to explore its data, styles, and chart types.'
  );
  (chartSlide.elementOrder as string[]).push('template-chart');
  (chartSlide.elements as Record<string, unknown>)['template-chart'] = {
    id: 'template-chart',
    type: PageElementTypeEnum.Chart,
    chartId: 'template-composition',
    transform: { left: 54, top: 142, width: 732, height: 276, rotation: 0 },
  };

  const templateChart: IChartResourceSnapshot = {
    id: 'template-composition',
    dataSourceId: 'template-data',
    chartType: ChartTypeBits.Column,
    context: {
      header: { band: { startOffset: 0, endOffset: 0 } },
      chartContext: { categoryIndexes: [0], seriesIndexes: [1, 2, 3] },
    },
    style: {
      palette: ['#0F766E', '#3B82F6', '#F59E0B'],
      fontFamily: 'Arial',
      fontSize: 12,
      backgroundColor: '#FFFFFF',
      borderWidth: 0,
    },
  };

  const processSlide = createTourContentSlide(
    'sequence',
    '04  /  SMARTART & STRUCTURE',
    'From an outline to a visual story',
    'This process is one SmartArt object.',
    'TRY IT  ·  Select the diagram and open its text pane to reshape the story.'
  );

  return {
    id: 'univer-slides-product-tour',
    name: 'Univer Slides · Tell your story',
    appVersion: '1.0.3',
    rev: 2,
    locale: LocaleType.EN_US,
    defaultPageSize: { width: SLIDE_WIDTH, height: SLIDE_HEIGHT },
    slideOrder: ['cover', 'vocabulary', 'visuals', 'comparison', 'sequence'],
    resources: [
      {
        name: 'SLIDE_CHART_PLUGIN',
        data: JSON.stringify({
          charts: { 'template-composition': templateChart },
          dataSources: {
            'template-data': {
              id: 'template-data',
              name: 'Presentation composition',
              values: [
                ['Template', 'Text boxes', 'Shapes', 'Charts & tables'],
                ['Product tour', 12, 8, 3],
                ['Quarterly report', 8, 4, 7],
                ['Workshop', 6, 14, 2],
              ],
            },
          },
        }),
      },
    ],
    activeSlideId: 'cover',
    zoomRatio: 1,
    slides: {
      cover: {
        id: 'cover',
        pageType: PageTypeEnum.Slide,
        name: 'Meet Univer Slides',
        background: { type: SlideBackgroundTypeEnum.Solid, color: '#0B1F33' },
        elementOrder: ['title', 'visuals-card'],
        elements: {
          title: createTourTextShape({
            id: 'title',
            left: 58,
            top: 108,
            width: 565,
            height: 122,
            text: 'Your story.\nOn every slide.',
            color: '#F8FAFC',
            fontSize: 43,
            bold: true,
          }),
          'visuals-card': createTourCardShape({
            id: 'visuals-card',
            left: 600,
            top: 252,
            width: 178,
            height: 112,
            text: 'EDIT\nME',
            fill: '#F8FAFC',
            stroke: '#D9E2EC',
            color: '#102A43',
            fontSize: 25,
            bold: true,
          }),
        },
      },
      vocabulary: createTourContentSlide(
        'vocabulary',
        '01  /  VISUAL VOCABULARY',
        'A slide is a canvas for ideas',
        'These cards are made from editable shapes and text.',
        'TRY IT'
      ),
      visuals: chartSlide,
      comparison: createTourContentSlide(
        'comparison',
        '03  /  EDITABLE TABLES',
        'Choose the right visual language',
        'A native table with a merged heading, styled cells, and an editable feature comparison.',
        'TRY IT  ·  Double-click a cell.'
      ),
      sequence: processSlide,
    },
  };
}

describe('@yudaocode/univer-slides Pro 1.6.3 Clean-Room Parity Suite', () => {
  it('executes official slides.tsx + slides-data.ts tour scenario seamlessly and exports .pptx & .pdf', async () => {
    expect(SlidesEnUS.slides.plugin.name).toBe('Univer Slides');
    expect(SlidesZhCN.slides.plugin.name).toContain('Univer');

    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    univer.registerPlugin(UniverSlidesChartPlugin);
    univer.registerPlugin(UniverSlidesTablePlugin);
    univer.registerPlugin(UniverSlidesPrintPlugin);
    univer.registerPlugin(UniverSlidesThreadCommentPlugin);

    const homeSlideData = buildOfficialHomeSlideData();
    univer.createUnit(UniverInstanceType.UNIVER_SLIDE, homeSlideData);

    const univerAPI = FUniver.newAPI(univer);
    const presentation = univerAPI.getActivePresentation()!;
    expect(presentation).toBeInstanceOf(FPresentation);
    expect(presentation).toBeInstanceOf(FBase);
    expect(presentation.getSlideCount()).toBe(5);
    expect(presentation.getPageSize().width).toBe(840);
    expect(presentation.getPageSize().height).toBe(472.5);

    // Exact seedSlides(univerAPI) sequence from official slides.tsx
    const chartSlide = presentation.getSlideById('visuals')!;
    expect(chartSlide).toBeInstanceOf(FSlide);
    chartSlide.setSpeakerNotes(
      'These are illustrative template counts, not product benchmarks. Select the chart and edit its embedded data to change the visualization.'
    );
    expect(chartSlide.getSpeakerNotes()).toContain('illustrative template counts');

    // Verify SLIDE_CHART_PLUGIN resource normalization on visuals slide
    const normalizedChart = chartSlide.getChart('template-chart')!;
    expect(normalizedChart).toBeInstanceOf(FSlideChart);
    expect(normalizedChart.getCategories()).toEqual(['Product tour', 'Quarterly report', 'Workshop']);
    expect(normalizedChart.getSeries()).toHaveLength(3);
    expect(normalizedChart.getSeries()[0].values).toEqual([12, 8, 6]);

    const tableSlide = presentation.getSlideById('comparison')!;
    const table = tableSlide.insertTable(
      tableSlide
        .newTable()
        .setValues([
          ['UNIVER SLIDES · A toolkit for your story', '', ''],
          ['Element', 'Use it for', 'Try it here'],
          ['Rich text', 'Headlines, labels, speaker notes', 'Change a font or emphasis'],
          ['Shapes', 'Cards, callouts, visual hierarchy', 'Resize, rotate, recolor'],
          ['Charts', 'Compare values and show trends', 'Edit the source data'],
          ['Tables', 'Keep a comparison structured', 'Merge, style, insert rows'],
          ['SmartArt', 'Explain relationships and steps', 'Edit nodes and layouts'],
        ])
        .setAbsolutePosition(54, 146)
        .setSize(732, 266)
        .build()
    )!;
    expect(table).toBeInstanceOf(FSlideTable);

    table.mergeCells({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 });
    table.setColumnWidth(0, 136);
    table.setColumnWidth(1, 298);
    table.setColumnWidth(2, 298);
    table.setCellTextStyle(table.getTableRange(), { fs: 12, ff: 'Arial' });
    table.setCellBackground(table.getRowsRange(0, 2), '#102A43');
    table.setCellTextColor(table.getRowsRange(0, 2), '#FFFFFF');
    table.setCellTextStyle(table.getRowsRange(0, 2), { bl: BooleanNumber.TRUE });
    for (const row of [2, 4, 6]) {
      table.setCellBackground(table.getRowsRange(row), '#EAF5F2');
    }

    expect(table.getRowCount()).toBe(7);
    expect(table.getColumnCount()).toBe(3);
    expect(table.getCellData(0, 0)?.colSpan).toBe(3);
    expect(table.getCellData(0, 1)?.merged).toBe(true);
    expect(table.getCellStyle(0, 0).fill?.color).toBe('#102A43');
    expect(table.getCellStyle(2, 1).fill?.color).toBe('#EAF5F2');

    const diagramSlide = presentation.getSlideById('sequence')!;
    const diagram = diagramSlide.insertSmartArt(
      'urn:microsoft.com/office/officeart/2005/8/layout/process1',
      {
        left: 68,
        top: 178,
        width: 704,
        height: 111,
      }
    )!;
    expect(diagram).toBeInstanceOf(FShape);
    expect(diagram.isSmartArt()).toBe(true);

    const data = diagram.getSmartArtData()!;
    expect(Object.keys(data.nodes)).toHaveLength(3);
    const nodeLabels = ['Create', 'Visualize', 'Present'];
    Object.keys(data.nodes).forEach((nodeId, index) => {
      diagram.updateSmartArtNode(nodeId, {
        text: replaceSmartArtTextContent(data.nodes[nodeId].text, nodeLabels[index]),
      });
    });
    diagramSlide.setSpeakerNotes(
      'Use the SmartArt text pane to extend this outline. The layout follows the content tree; each node remains editable.'
    );

    const updatedSa = diagram.getSmartArtData()!;
    expect(Object.values(updatedSa.nodes).map((n) => n.text.text)).toEqual([
      'Create',
      'Visualize',
      'Present',
    ]);

    // Export .pptx & .pdf and verify round-trip integrity
    const pptxBytes = await presentation.exportPptx();
    expect(pptxBytes.byteLength).toBeGreaterThan(2000);
    const reimportedSnap = await univerAPI.importSlideToSnapshotAsync(pptxBytes);
    expect(reimportedSnap.slideOrder).toHaveLength(5);

    const pdfBytes = await presentation.exportPdf();
    const pdfDoc = await PDFDocument.load(pdfBytes);
    expect(pdfDoc.getPageCount()).toBe(5);

    univer.dispose();
  });

  it('registers all Slides, Table, Shape, SmartArt, Chart, and Print enums onto univerAPI.Enum and extends FBase', () => {
    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const presentation = univerAPI.createPresentation({ name: 'Enum Deck' });

    expect(univerAPI.Enum.PageTypeEnum).toEqual(PageTypeEnum);
    expect(univerAPI.Enum.SlidePageTypeEnum).toEqual(PageTypeEnum);
    expect(univerAPI.Enum.PageElementTypeEnum).toEqual(PageElementTypeEnum);
    expect(univerAPI.Enum.SlidePageElementTypeEnum).toEqual(PageElementTypeEnum);
    expect(univerAPI.Enum.PlaceholderTypeEnum).toEqual(PlaceholderTypeEnum);
    expect(univerAPI.Enum.SlideBackgroundTypeEnum).toEqual(SlideBackgroundTypeEnum);
    expect(univerAPI.Enum.SlidePageSizePresetEnum).toEqual(SlidePageSizePresetEnum);
    expect(univerAPI.Enum.SlidePresentationBackgroundGraphicFitEnum).toEqual(
      SlidePresentationBackgroundGraphicFitEnum
    );
    expect(univerAPI.Enum.SlidePresentationBackgroundGraphicsTargetEnum).toEqual(
      SlidePresentationBackgroundGraphicsTargetEnum
    );
    expect(univerAPI.Enum.SlideTransitionTypeEnum).toEqual(SlideTransitionTypeEnum);
    expect(univerAPI.Enum.SlideTableBorderDashEnum).toEqual(SlideTableBorderDashEnum);
    expect(univerAPI.Enum.SlideTableBorderPresetEnum).toEqual(SlideTableBorderPresetEnum);
    expect(univerAPI.Enum.SlideTableFillTypeEnum).toEqual(SlideTableFillTypeEnum);
    expect(univerAPI.Enum.SlideTableTextDirectionEnum).toEqual(SlideTableTextDirectionEnum);
    expect(univerAPI.Enum.SlideTableVerticalAlignEnum).toEqual(SlideTableVerticalAlignEnum);
    expect(univerAPI.Enum.ShapeTypeEnum).toEqual(ShapeTypeEnum);
    expect(univerAPI.Enum.ShapeFillEnum).toEqual(ShapeFillEnum);
    expect(univerAPI.Enum.ShapeLineTypeEnum).toEqual(ShapeLineTypeEnum);
    expect(univerAPI.Enum.ShapeLineDashEnum).toEqual(ShapeLineDashEnum);
    expect(univerAPI.Enum.ShapeLineCapEnum).toEqual(ShapeLineCapEnum);
    expect(univerAPI.Enum.ShapeLineJoinEnum).toEqual(ShapeLineJoinEnum);
    expect(univerAPI.Enum.ShapeArrowTypeEnum).toEqual(ShapeArrowTypeEnum);
    expect(univerAPI.Enum.ShapeArrowSizeEnum).toEqual(ShapeArrowSizeEnum);
    expect(univerAPI.Enum.ShapeTextDirection).toEqual(ShapeTextDirection);
    expect(univerAPI.Enum.SmartArtCategoryEnum).toEqual(SmartArtCategoryEnum);
    expect(univerAPI.Enum.SmartArtDirectionEnum).toEqual(SmartArtDirectionEnum);
    expect(univerAPI.Enum.SmartArtInsertPositionEnum).toEqual(SmartArtInsertPositionEnum);
    expect(univerAPI.Enum.ChartTypeString).toEqual(ChartTypeString);
    expect(univerAPI.Enum.ChartTypeBits).toEqual(ChartTypeBits);
    expect(univerAPI.Enum.SlidePrintLayoutType).toEqual(SlidePrintLayoutType);

    const slide = presentation.getActiveSlide()!;
    const tableBuilder = slide.newTable();
    const imgBuilder = slide.newImage();
    const chartBuilder = slide.newChart();
    expect(typeof presentation.dispose).toBe('function');
    expect(typeof presentation.disposeWithMe).toBe('function');
    expect(typeof presentation.ensureNotDisposed).toBe('function');
    expect(slide).toBeInstanceOf(FBase);
    expect(tableBuilder).toBeInstanceOf(FBase);
    expect(imgBuilder).toBeInstanceOf(FBase);
    expect(chartBuilder).toBeInstanceOf(FBase);

    univer.dispose();
  });

  it('implements all 48 FSlideTable methods, FSlideTableBuilder, 15 FSlideTableCell methods, and frozen theme helpers', () => {
    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const presentation = univerAPI.createPresentation({ name: 'Table Parity Deck' });
    const slide = presentation.getActiveSlide()!;

    const tbl = slide.insertTableFromData(
      [
        ['Metric', 'Q1', 'Q2'],
        ['ARR', '120', '150'],
        ['NRR', '112%', '118%'],
      ],
      {
        name: 'KPI Table',
        description: 'Quarterly SaaS metrics',
        left: 60,
        top: 120,
        width: 540,
        height: 180,
        styleId: 'univerGreenHeaderBandedRows',
        options: { firstRow: true, bandRow: true },
      }
    )!;

    expect(slide.getTables()).toHaveLength(1);
    expect(slide.getTableAt(0)?.getId()).toBe(tbl.getId());
    expect(slide.getTableAt(99)).toBeNull();
    expect(slide.getTableById(tbl.getTableId())?.getId()).toBe(tbl.getId());

    // Out-of-bounds getCell returns null while in-bounds returns FSlideTableCell
    expect(tbl.getCell(-1, 0)).toBeNull();
    expect(tbl.getCell(99, 0)).toBeNull();
    const cell11 = tbl.getCell(1, 1);
    expect(cell11).toBeInstanceOf(FSlideTableCell);
    expect(cell11.getRowIndex()).toBe(1);
    expect(cell11.getColumnIndex()).toBe(1);
    expect(cell11.getTable().getId()).toBe(tbl.getId());
    expect(cell11.getText()).toBe('120');

    cell11
      .setBackgroundColor('#FEF3C7')
      .setBorder({ color: '#D97706', width: 2, dash: SlideTableBorderDashEnum.Dash }, SlideTableBorderPresetEnum.All);
    expect(cell11.getStyle().fill?.color).toBe('#FEF3C7');
    cell11.clearBackground();
    expect(cell11.getStyle().fill?.type).toBe(SlideTableFillTypeEnum.None);

    const docData = cell11.getTextData()!;
    expect(docData.body?.dataStream).toContain('120');
    cell11.setRichText({ dataStream: '135\r\n' });
    expect(tbl.getCellText(1, 1)).toBe('135');
    expect(cell11.getRichText()?.dataStream).toContain('135');

    // Structural & styling operations across all 48 methods
    tbl
      .appendRows(1, 42)
      .appendColumns(1, 120)
      .insertRowsBefore(1, 1, 36)
      .insertRowsAfter(2, 1, 36)
      .insertColumnsBefore(1, 1, 100)
      .insertColumnsAfter(2, 1, 100);
    expect(tbl.getRowCount()).toBe(6);
    expect(tbl.getColumnCount()).toBe(6);

    tbl.deleteRows(1, 2).deleteColumns(1, 2);
    expect(tbl.getRowCount()).toBe(4);
    expect(tbl.getColumnCount()).toBe(4);

    tbl
      .setRowHeight(0, 48)
      .distributeRows()
      .distributeColumns()
      .resize(640, 220)
      .setCellHorizontalAlign(tbl.getColumnsRange(1, 2), HorizontalAlign.CENTER)
      .setCellVerticalAlign(tbl.getTableRange(), SlideTableVerticalAlignEnum.Middle)
      .setCellTextDirection(tbl.getCellRange(0, 0), SlideTableTextDirectionEnum.Horizontal)
      .setCellFill(tbl.getRowsRange(3, 1), { type: SlideTableFillTypeEnum.Solid, color: '#E0F2FE' })
      .setCellTextFill(tbl.getRowsRange(3, 1), { type: SlideTableFillTypeEnum.Solid, color: '#0369A1' })
      .setTableBorder({ color: '#94A3B8', width: 1 }, SlideTableBorderPresetEnum.Outer)
      .setTableBackground('#FFFFFF')
      .setTableStyle({ margins: { top: 4, bottom: 4, left: 6, right: 6 } })
      .setStyleId('univerPurpleHeaderBandedRows')
      .setOptions({ firstRow: true, lastRow: true, bandRow: false })
      .setTableName('Updated Revenue Table')
      .setTableDescription('Updated table alt text')
      .setCustom({ source: 'bi' });

    const c00 = tbl.getCell(0, 0);
    c00.mergeTo(1, 2);
    expect(tbl.getCellData(0, 0)?.colSpan).toBe(2);
    c00.unmerge();
    expect(tbl.getCellData(0, 0)?.colSpan).toBe(1);

    const desc = tbl.describe(2);
    expect(desc.rows).toBe(4);
    expect(desc.columns).toBe(4);
    expect(desc.name).toBe('Updated Revenue Table');

    const rebuilt = tbl.toBuilder().setName('Rebuilt Table').build();
    expect(slide.updateTable(rebuilt)?.name).toBe('Rebuilt Table');

    const frozen = buildFrozenSlideTableTheme('univerGreenHeaderBandedRows');
    expect(frozen.headerBg).toBe('#059669');
    const frozenSnap = freezeSlideTableTheme({ styleId: 'univerBlueHeaderBandedRows' });
    expect(frozenSnap.frozenTheme?.styleId).toBe('univerBlueHeaderBandedRows');
    expect(
      hasSlideTableStyleChanged(
        { styleId: 'a', options: { firstRow: true } },
        { styleId: 'b', options: { firstRow: true } }
      )
    ).toBe(true);
    expect(
      hasSlideTableStyleChanged(
        { styleId: 'a', options: { firstRow: true } },
        { styleId: 'a', options: { firstRow: true } }
      )
    ).toBe(false);

    expect(slide.removeTable(tbl)).toBe(true);
    expect(slide.getTables()).toHaveLength(0);

    univer.dispose();
  });

  it('implements FShape, FShapeText (19 methods), FConnectorShape (11 methods), SmartArt tree operations, and boolean combine', () => {
    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const presentation = univerAPI.createPresentation({ name: 'Shapes & SmartArt Deck' });
    const slide = presentation.addSlide({ layoutId: 'blank', title: 'Canvas' })!;

    const boxA = slide.insertShape({
      id: 'shape-box-a',
      shapeType: ShapeTypeEnum.RoundRect,
      transform: { left: 80, top: 100, width: 200, height: 100 },
      text: 'Initial',
    })!;
    const boxB = slide.insertShape(ShapeTypeEnum.Ellipse, {
      left: 380,
      top: 100,
      width: 180,
      height: 100,
    })!;

    expect(boxA).toBeInstanceOf(FShape);
    expect(boxA.getHostType()).toBe('slide');
    boxA
      .setName('Hero Card')
      .setDescription('Primary shape')
      .setSolidFill('#1D4ED8', 0.95)
      .setStrokeColor('#1E3A8A')
      .setStrokeWidth(2)
      .setStrokeOpacity(0.9)
      .setStrokeLineType(ShapeLineTypeEnum.SolidLine)
      .setStrokeLineDashType(ShapeLineDashEnum.Dash)
      .setStrokeLineCapType(ShapeLineCapEnum.Round)
      .setStrokeLineJoinType(ShapeLineJoinEnum.Round)
      .setAdjustValues({ adj: 20000 })
      .bringToFront()
      .sendToBack()
      .bringForward()
      .sendBackward()
      .setZOrder(0);

    expect(boxA.getName()).toBe('Hero Card');
    expect(boxA.getDescription()).toBe('Primary shape');
    expect(boxA.getAdjustHandles()[0]?.value).toBe(20000);
    expect(boxA.getConnectionSites()).toHaveLength(4);

    // FShapeText 19 methods
    const shapeText = boxA.getText();
    expect(shapeText).toBeInstanceOf(FShapeText);
    shapeText
      .setText('Updated Headline')
      .setBold(true)
      .setItalic(true)
      .setUnderline(true)
      .setStrikethrough(false)
      .setFontSize(22)
      .setFontFamily('Inter')
      .setColor('#FFFFFF')
      .setHorizontalAlign(HorizontalAlign.CENTER)
      .setVerticalAlign('middle')
      .setTextBoxOptions({
        textDirection: ShapeTextDirection.Horz,
        autoFitType: ShapeTextAutoFitType.NormAutoFit,
        textWrap: ShapeTextWrapType.Square,
      });
    expect(shapeText.getPlainText()).toBe('Updated Headline');
    expect(shapeText.getRichText()?.body?.dataStream).toContain('Updated Headline');
    expect(shapeText.getTextBoxOptions().textDirection).toBe(ShapeTextDirection.Horz);

    // Formula shape binding
    boxB
      .setFormula('= 12 * 5 + 8')
      .setFormulaNumberFormat('#,##0.00')
      .setFormulaAnimationEnabled(true);
    expect(boxB.isFormulaShape()).toBe(true);
    expect(boxB.getFormulaResult()).toBe(68);
    expect(boxB.getFormulaNumberFormat()).toBe('#,##0.00');
    expect(boxB.isFormulaAnimationEnabled()).toBe(true);
    boxB.removeFormula();
    expect(boxB.isFormulaShape()).toBe(false);

    // Custom SVG geometry
    boxB.setCustomGeometryFromSvgPath('M 0 0 L 180 0 L 90 100 Z', 180, 100);
    expect(boxB.isCustomShape()).toBe(true);

    // FConnectorShape
    const conn = slide.insertShape(ShapeTypeEnum.BentConnector3, {
      left: 280,
      top: 150,
      width: 100,
      height: 20,
    }) as FConnectorShape;
    expect(conn).toBeInstanceOf(FConnectorShape);
    expect(conn.isConnectorShape()).toBe(true);
    conn
      .bindStart(boxA, 3)
      .bindEnd(boxB, 1)
      .setStartArrow(ShapeArrowTypeEnum.OvalArrow, ShapeArrowSizeEnum.Small)
      .setEndArrow(ShapeArrowTypeEnum.StealthArrow, ShapeArrowSizeEnum.Large)
      .setRoutePoints([
        { x: 280, y: 150 },
        { x: 330, y: 150 },
        { x: 380, y: 150 },
      ]);
    expect(conn.getStartConnectInfo()?.targetShapeId).toBe(boxA.getId());
    expect(conn.getEndConnectInfo()?.targetShapeId).toBe(boxB.getId());
    expect(conn.getRoutePoints()).toHaveLength(3);
    conn.unbindStart().unbindEnd().setStartPoint(260, 140).setEndPoint(390, 160);
    expect(conn.getStartConnectInfo()).toBeUndefined();

    // SmartArt hierarchical promote / demote / insert / move / delete / convertToShapes
    const sa = slide.insertSmartArt('urn:microsoft.com/office/officeart/2005/8/layout/orgChart1', {
      left: 80,
      top: 250,
      width: 600,
      height: 180,
    })!;
    const initialRoots = sa.getSmartArtData()!.rootNodeIds;
    expect(initialRoots).toHaveLength(3);

    // Demote second root under first root, then promote it back
    sa.demoteSmartArtNode(initialRoots[1]);
    expect(sa.getSmartArtData()!.nodes[initialRoots[0]].childIds).toContain(initialRoots[1]);
    sa.promoteSmartArtNode(initialRoots[1]);
    expect(sa.getSmartArtData()!.rootNodeIds).toContain(initialRoots[1]);

    const addedId = sa.insertSmartArtNode({
      text: 'Verify',
      targetNodeId: initialRoots[2],
      position: SmartArtInsertPositionEnum.After,
    })!;
    expect(sa.getSmartArtData()!.nodes[addedId].text.text).toBe('Verify');
    sa.moveSmartArtNode(addedId, initialRoots[0], SmartArtInsertPositionEnum.Before);
    expect(sa.getSmartArtData()!.rootNodeIds[0]).toBe(addedId);
    sa.deleteSmartArtNode(addedId);
    sa.setSmartArtDirection(SmartArtDirectionEnum.RightToLeft);
    expect(sa.getSmartArtData()!.direction).toBe(SmartArtDirectionEnum.RightToLeft);

    const converted = sa.convertSmartArtToShapes();
    expect(converted.length).toBe(3);
    expect(slide.getElementById(sa.getId())).toBeNull();

    // MergeSlideShapesCommand with operation: 'combine' (XOR boolean hole)
    const outerRect = slide.insertShape(ShapeTypeEnum.Rect, {
      left: 500,
      top: 260,
      width: 160,
      height: 120,
    })!;
    const innerRect = slide.insertShape(ShapeTypeEnum.Rect, {
      left: 540,
      top: 290,
      width: 80,
      height: 60,
    })!;
    const cmdService = univer.__getInjector().get(ICommandService);
    const okCombine = cmdService.syncExecuteCommand(MergeSlideShapesCommand.id, {
      unitId: presentation.getId(),
      slideId: slide.getId(),
      elementIds: [outerRect.getId(), innerRect.getId()],
      operation: 'combine',
    });
    expect(okCombine).toBe(true);
    const combinedShape = slide
      .getShapes()
      .find((s) => s.getName() === '组合形状');
    expect(combinedShape).toBeDefined();
    expect(((combinedShape?.getData() as { customPolygons?: unknown[] })?.customPolygons?.length ?? 0)).toBeGreaterThanOrEqual(2);

    univer.dispose();
  });

  it('supports FImage, FSlideChartBuilder, FGroup, Permissions, and FUniver handout/notes print & snapshot transforms', async () => {
    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const presentation = univerAPI.createPresentation({ name: 'Enterprise Deck' });

    // Slide management
    const summarySlide = presentation.appendSlide({ name: 'Executive Summary' })!;
    expect(summarySlide.getName()).toBe('Executive Summary');
    const insertedSlide = presentation.insertSlide(1, { name: 'Inserted Agenda' })!;
    expect(presentation.getSlideByIndex(1)?.getId()).toBe(insertedSlide.getId());
    presentation.moveSlide(insertedSlide, 0).setActiveSlide(summarySlide);
    expect(presentation.getSlideByIndex(0)?.getId()).toBe(insertedSlide.getId());
    expect(presentation.getActiveSlide()?.getId()).toBe(summarySlide.getId());

    presentation
      .setPageSize({ width: 960, height: 540, preset: SlidePageSizePresetEnum.WideScreen16By9 })
      .applyTransitionToAll({ type: SlideTransitionTypeEnum.Fade, duration: 500 })
      .setPresentationBackgroundGraphics({
        source: 'data:image/svg+xml;utf8,<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>',
        fit: SlidePresentationBackgroundGraphicFitEnum.Cover,
      });
    expect(presentation.getPresentationBackgroundGraphics()).toHaveLength(1);
    presentation.clearPresentationBackgroundGraphics();
    expect(presentation.getPresentationBackgroundGraphics()).toHaveLength(0);

    // FImage & FImageBuilder
    const svgDataUrl =
      'data:image/svg+xml;charset=utf-8,' +
      encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="80" height="40"><rect width="80" height="40" fill="#10b981"/></svg>');
    const img = summarySlide.insertImage(
      summarySlide
        .newImage()
        .setSource(svgDataUrl)
        .setAbsolutePosition(60, 80)
        .setSize(200, 100)
        .setCrop({ left: 0.05, right: 0.05 })
        .setBorderColor('#059669')
        .setBorderWidth(2)
        .build()
    )!;
    expect(img).toBeInstanceOf(FImage);
    expect(summarySlide.getImages()).toHaveLength(1);
    const asyncImg = await summarySlide.insertImageAsync(new Uint8Array([137, 80, 78, 71]), {
      left: 300,
      top: 80,
      width: 120,
      height: 80,
    });
    expect(asyncImg).toBeInstanceOf(FImage);
    expect(summarySlide.removeImage(asyncImg!)).toBe(true);

    // FSlideChartBuilder & FSlideChart
    const chart = summarySlide.insertChart(
      summarySlide
        .newChart(ChartTypeString.Line)
        .setDataSource([
          ['Month', 'Users', 'Paid'],
          ['Jan', 120, 30],
          ['Feb', 180, 48],
          ['Mar', 250, 75],
        ])
        .setTitle('Growth Curve')
        .setSubtitle('Q1 Cohort')
        .setLegend({ visible: true, position: 'top' })
        .setPalette(['#0EA5E9', '#8B5CF6'])
        .setAbsolutePosition(60, 210)
        .setSize(480, 260)
        .build()
    )!;
    expect(chart).toBeInstanceOf(FSlideChart);
    expect(chart.getType()).toBe('line');
    expect(chart.getCategories()).toEqual(['Jan', 'Feb', 'Mar']);
    expect((await chart.exportImage()).startsWith('data:image/svg+xml')).toBe(true);

    // Group & Ungroup with FPageElement instances
    const sh1 = summarySlide.insertShape(ShapeTypeEnum.Rect, { left: 580, top: 210, width: 100, height: 60 })!;
    const sh2 = summarySlide.insertShape(ShapeTypeEnum.Ellipse, { left: 700, top: 210, width: 100, height: 60 })!;
    const grp = summarySlide.group([sh1, sh2], 'Pair Group')!;
    expect(grp).toBeInstanceOf(FGroup);
    expect(grp).toBeInstanceOf(FPageElement);
    expect(grp.getChildren()).toHaveLength(2);
    expect(grp.getChildren()[0]).toBeInstanceOf(FPageElement);
    const ungrouped = summarySlide.ungroup(grp);
    expect(ungrouped).toHaveLength(2);
    expect(ungrouped[0]).toBeInstanceOf(FPageElement);

    // Comments async API
    const elComment = await sh1.createCommentAsync('Check alignment', 'Reviewer');
    expect(elComment?.text).toBe('Check alignment');
    expect(await summarySlide.listElementCommentsAsync(sh1.getId())).toHaveLength(1);
    await summarySlide.createPositionCommentAsync(200, 150, 'Page-level note');
    expect((await summarySlide.listCommentsAsync()).length).toBeGreaterThanOrEqual(2);

    // Permissions (including 0-arg setReadOnly(), setEditable(), object policies, master permission)
    const deckPerm = presentation.getPermission();
    expect(deckPerm).toBeInstanceOf(FPresentationPermission);
    await deckPerm.setReadOnly();
    expect(deckPerm.isReadOnly()).toBe(true);
    await deckPerm.setEditable(true);
    expect(deckPerm.isReadOnly()).toBe(false);

    const pageObjId = getSlidePagePermissionObjectId(summarySlide.getId());
    const elObjId = getSlideElementPermissionObjectId(summarySlide.getId(), sh1.getId());
    const batchRes = await deckPerm.setObjectPermissions([
      { objectId: pageObjId, policy: { edit: 'owner' } },
      { objectId: elObjId, policy: { edit: 'owner' } },
      { objectId: SLIDE_MASTER_VIEW_PERMISSION_OBJECT_ID, policy: { edit: 'all' } },
    ]);
    expect(batchRes.succeeded).toHaveLength(3);
    expect(summarySlide.getPermission().isReadOnly()).toBe(true);
    await summarySlide.getPermission().setEditable(true);
    await summarySlide.getElementPermission(sh1.getId()).setEditable(true);

    // FUniver command target, JSON snapshot transform, File/Blob export & multi-up handout print
    const cmdTarget = univerAPI.getSlideCommandTarget();
    expect(cmdTarget?.unitId).toBe(presentation.getId());
    expect(cmdTarget?.subUnitId).toBe(summarySlide.getId());

    const jsonStr = await univerAPI.transformSlideDataToSnapshotJsonAsync(presentation.getPresentation());
    const roundTripData = await univerAPI.transformSnapshotJsonToSlideDataAsync(jsonStr);
    expect(roundTripData.slideOrder.length).toBe(3);

    const exportedFile = await univerAPI.exportSlideByUnitIdAsync(presentation.getId(), {
      fileName: 'enterprise-deck.pptx',
    });
    expect(exportedFile.size).toBeGreaterThan(1000);

    // Print 6-up handout & notes pages
    const handout6 = await univerAPI.printSlidesAsync({
      layout: SlidePrintLayoutType.Handout,
      slidesPerPage: 6,
      handoutOrder: SlidePrintHandoutOrder.Horizontal,
      frameSlides: true,
    });
    expect(handout6.pageCount).toBe(1);
    const handoutPdf = await PDFDocument.load(handout6.pdfBytes);
    expect(handoutPdf.getPageCount()).toBe(1);

    const notesPrint = await univerAPI.printSlidesAsync({
      layout: SlidePrintLayoutType.NotesPages,
      range: [{ from: 1, to: 2 }],
    });
    const notesPdf = await PDFDocument.load(notesPrint.pdfBytes);
    expect(notesPdf.getPageCount()).toBe(2);

    univer.dispose();
  });
});
