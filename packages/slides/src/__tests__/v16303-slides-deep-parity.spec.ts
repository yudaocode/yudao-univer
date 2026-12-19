import { ICommandService, Injector, LocaleService, LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { describe, expect, it } from 'vitest';
import {
  ChartTypeString,
  decodePptx,
  encodePptx,
  exportSlidesToPdfBytes,
  FormulaShapeResultStatus,
  renderSlidePageToSvg,
  ShapeImageFillModeEnum,
  ShapeTypeEnum,
  SlideUnitModel,
  SMARTART_OFFICEART_LAYOUT_CATALOG,
  SmartArtInsertPositionEnum,
  UniverSlidesPlugin,
  unpackZipSync,
} from '../index';
import {
  FImageBuilder,
  FSlideImageBuilder,
  FSlideTableRange,
} from '../facade';

const SAMPLE_DATA_PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAD0lEQVR4nGP4z8DAwMDAxAAH/gH/6p5f8QAAAABJRU5ErkJggg==';

describe('@yudaocode/univer-slides v1.6.303 Deep Parity & Audit Suite', () => {
  it('exposes deck.id === deck.getId() on FPresentation / FSlideDeck', () => {
    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const deck = univerAPI.createPresentation({
      id: 'deck-v16303-id',
      name: 'Executive Presentation',
    });

    expect(deck.getId()).toBe('deck-v16303-id');
    expect(deck.id).toBe(deck.getId());
    expect(univerAPI.getActivePresentation()?.id).toBe('deck-v16303-id');

    const activeSlide = deck.getActiveSlide()!;
    expect(activeSlide.id).toBe(activeSlide.getId());

    univer.dispose();
  });

  it('implements all 13 FPageElement members on FSlideTable and resolves merged spans in getCellRange(row, column)', () => {
    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const deck = univerAPI.createPresentation({ id: 'deck-tbl-v16303', name: 'Table Parity Deck' });
    const slide = deck.getActiveSlide()!;
    const table = slide.insertTable(4, 4, { left: 80, top: 100, width: 560, height: 240 })!;
    expect(table).toBeTruthy();

    // 1. Verify all 13 FPageElement-compatible properties & methods exist and work
    expect(typeof table.elementId).toBe('string');
    expect(table.elementId).toBe(table.getId());
    expect(table.unitId).toBe('deck-tbl-v16303');
    expect(table.subUnitId).toBe(slide.getId());
    expect(table.slideModel).toBeInstanceOf(SlideUnitModel);
    expect(table.injector).toBeInstanceOf(Injector);

    expect(table.setName('Q4 Regional Matrix')).toBe(table);
    expect(table.getName()).toBe('Q4 Regional Matrix');

    expect(table.setDescription('Merged financial matrix')).toBe(table);
    expect(table.getDescription()).toBe('Merged financial matrix');

    expect(table.setPosition(140, 165)).toBe(table);
    expect(table.left).toBe(140);
    expect(table.top).toBe(165);

    expect(table.setSize(640, 280)).toBe(table);
    expect(table.width).toBe(640);
    expect(table.height).toBe(280);

    expect(table.setSelectable(false)).toBe(table);
    expect(table.isSelectable()).toBe(false);
    expect(table.setSelectable(true)).toBe(table);
    expect(table.isSelectable()).toBe(true);

    expect(table.setVisible(false)).toBe(table);
    expect(table.isVisible()).toBe(false);
    expect(table.setVisible(true)).toBe(table);
    expect(table.isVisible()).toBe(true);

    expect(table.setRichText('Region\tQ1\tQ2\tQ3\nEast\t120\t150\t190')).toBe(table);
    const richSummary = table.getRichText();
    expect(richSummary).toContain('Region\tQ1\tQ2\tQ3');
    expect(richSummary).toContain('East\t120\t150\t190');

    expect(table.setRichText({ text: 'North\t88\t96\t115' })).toBe(table);
    expect(table.getCell(0, 0).getText()).toBe('North');
    expect(table.getCell(0, 3).getText()).toBe('115');

    // 2. Verify getCellRange(row, column) resolves true merged span from both master and slave cells
    const unmergedRange = table.getCellRange(0, 0);
    expect(unmergedRange).toBeInstanceOf(FSlideTableRange);
    expect(unmergedRange.getRange()).toEqual({
      startRow: 0,
      endRow: 0,
      startColumn: 0,
      endColumn: 0,
      rowSpan: 1,
      colSpan: 1,
    });

    // Merge a 2x3 block: rows 1..2, columns 1..3
    table.mergeCells({ startRow: 1, endRow: 2, startColumn: 1, endColumn: 3 });

    const fromMaster = table.getCellRange(1, 1);
    expect(fromMaster.startRow).toBe(1);
    expect(fromMaster.endRow).toBe(2);
    expect(fromMaster.startColumn).toBe(1);
    expect(fromMaster.endColumn).toBe(3);
    expect(fromMaster.rowSpan).toBe(2);
    expect(fromMaster.colSpan).toBe(3);

    const fromMiddleSlave = table.getCellRange(1, 2);
    expect(fromMiddleSlave.getRange()).toEqual({
      startRow: 1,
      endRow: 2,
      startColumn: 1,
      endColumn: 3,
      rowSpan: 2,
      colSpan: 3,
    });

    const fromBottomRightSlave = table.getCellRange(2, 3);
    expect(fromBottomRightSlave.getRange()).toEqual({
      startRow: 1,
      endRow: 2,
      startColumn: 1,
      endColumn: 3,
      rowSpan: 2,
      colSpan: 3,
    });

    fromBottomRightSlave.setText('Consolidated Span KPI').setFillColor('#dbeafe');
    expect(table.getCellText(1, 1)).toBe('Consolidated Span KPI');
    expect(table.getTableData()?.cells?.[1]?.[1]?.bg).toBe('#dbeafe');

    univer.dispose();
  });

  it('implements all 10 FImageBuilder members and renders clipped FImage geometry', () => {
    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    expect(FSlideImageBuilder).toBe(FImageBuilder);

    const deck = univerAPI.createPresentation({ id: 'deck-img-v16303', name: 'Image Builder Deck' });
    const slide = deck.getActiveSlide()!;

    const builder = slide.newImage();
    builder
      .setSource(SAMPLE_DATA_PNG)
      .setAbsolutePosition(95, 115)
      .setSize(300, 210)
      .setCrop({ left: 0.05, top: 0.05, right: 0.05, bottom: 0.05 })
      .setClipShape(ShapeTypeEnum.Hexagon, { adj: 22000 })
      .setShapeData({
        stroke: { color: '#2563eb', width: 2 },
        customTag: 'hero-banner',
      });

    // Verify all 10 required FImageBuilder properties & methods
    expect(typeof builder.elementId).toBe('string');
    expect(builder.source).toBe(SAMPLE_DATA_PNG);
    expect(builder.imageSourceType).toBe('BASE64');
    expect(builder.transform).toMatchObject({ left: 95, top: 115, width: 300, height: 210 });
    expect(builder.crop).toEqual({ left: 0.05, top: 0.05, right: 0.05, bottom: 0.05 });
    expect(builder.prstGeom).toBe(ShapeTypeEnum.Hexagon);
    expect(builder.adjustValues).toEqual({ adj: 22000 });
    expect(builder.shapeData).toMatchObject({
      shapeType: ShapeTypeEnum.Hexagon,
      adjustValues: { adj: 22000 },
      customTag: 'hero-banner',
    });
    expect(typeof builder.setClipShape).toBe('function');
    expect(typeof builder.setShapeData).toBe('function');

    const fImg = slide.insertImage(builder)!;
    expect(fImg).toBeTruthy();
    expect(fImg.getClipShape()).toBe(ShapeTypeEnum.Hexagon);
    expect(fImg.getAdjustValues()).toEqual({ adj: 22000 });
    expect(fImg.getShapeData()?.stroke?.color).toBe('#2563eb');

    // Verify SVG vector renderer applies clipPath to clipped image
    const svg = renderSlidePageToSvg(slide.getData()!, fImg.slideModel.save());
    expect(svg).toContain('<clipPath');
    expect(svg).toContain('clip-path="url(#');

    // Update clip shape directly on FImage and round-trip via toBuilder()
    fImg.setClipShape(ShapeTypeEnum.RoundRect, { adj: 30000 });
    const roundTrippedBuilder = fImg.toBuilder();
    expect(roundTrippedBuilder.elementId).toBe(fImg.getId());
    expect(roundTrippedBuilder.prstGeom).toBe(ShapeTypeEnum.RoundRect);
    expect(roundTrippedBuilder.adjustValues).toEqual({ adj: 30000 });

    univer.dispose();
  });

  it('exposes FormulaShapeResultStatus, ChartLinePointShape.Empty*, ChartThemeName.UniverGradient1..6, and fires Event.FormulaShapeResultChanged & Slide events', () => {
    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    // 1. Enums
    expect(univerAPI.Enum.FormulaShapeResultStatus).toBe(FormulaShapeResultStatus);
    expect(univerAPI.Enum.FormulaShapeResultStatus.SUCCESS).toBe('SUCCESS');
    expect(univerAPI.Enum.FormulaShapeResultStatus.EMPTY).toBe('EMPTY');
    expect(univerAPI.Enum.FormulaShapeResultStatus.PENDING).toBe('PENDING');
    expect(univerAPI.Enum.FormulaShapeResultStatus.ERROR).toBe('ERROR');
    expect(univerAPI.Enum.FormulaShapeResultStatus.INVALID_REF).toBe('INVALID_REF');
    expect(univerAPI.Enum.FormulaShapeResultStatus.CYCLE).toBe('CYCLE');

    const ptShape = univerAPI.Enum.ChartLinePointShape;
    expect(ptShape.EmptyArrow).toBe('emptyArrow');
    expect(ptShape.EmptyCircle).toBe('emptyCircle');
    expect(ptShape.EmptyDiamond).toBe('emptyDiamond');
    expect(ptShape.EmptyPin).toBe('emptyPin');
    expect(ptShape.EmptyRect).toBe('emptyRect');
    expect(ptShape.EmptyRoundRect).toBe('emptyRoundRect');
    expect(ptShape.EmptySquare).toBe('emptySquare');
    expect(ptShape.EmptyTriangle).toBe('emptyTriangle');

    const themeEnum = univerAPI.Enum.ChartThemeName;
    expect(themeEnum.UniverGradient1).toBe('univerGradient1');
    expect(themeEnum.UniverGradient2).toBe('univerGradient2');
    expect(themeEnum.UniverGradient3).toBe('univerGradient3');
    expect(themeEnum.UniverGradient4).toBe('univerGradient4');
    expect(themeEnum.UniverGradient5).toBe('univerGradient5');
    expect(themeEnum.UniverGradient6).toBe('univerGradient6');

    // 2. Events on univerAPI.Event
    expect(univerAPI.Event.FormulaShapeResultChanged).toBe('FormulaShapeResultChanged');
    expect(univerAPI.Event.SlideCreated).toBe('SlideCreated');
    expect(univerAPI.Event.SlideDeleted).toBe('SlideDeleted');
    expect(univerAPI.Event.SlideMoved).toBe('SlideMoved');
    expect(univerAPI.Event.ActiveSlideChanged).toBe('ActiveSlideChanged');
    expect(univerAPI.Event.SlideElementAdded).toBe('SlideElementAdded');
    expect(univerAPI.Event.SlideElementUpdated).toBe('SlideElementUpdated');
    expect(univerAPI.Event.SlideElementRemoved).toBe('SlideElementRemoved');
    expect(univerAPI.Event.BeforeSlidePrint).toBe('BeforeSlidePrint');
    expect(univerAPI.Event.SlidePresentationStarted).toBe('SlidePresentationStarted');
    expect(univerAPI.Event.SlidePresentationEnded).toBe('SlidePresentationEnded');

    const deck = univerAPI.createPresentation({ id: 'deck-events-v16303', name: 'Event Deck' });
    const slide = deck.getActiveSlide()!;

    const formulaEvents: Array<{ formula: string; status: string; value?: unknown }> = [];
    const createdSlides: string[] = [];

    const dispFormula = univerAPI.addEvent(univerAPI.Event.FormulaShapeResultChanged, (params) => {
      formulaEvents.push({
        formula: params.formula,
        status: params.status,
        value: params.value,
      });
    });
    const dispCreated = univerAPI.addEvent(univerAPI.Event.SlideCreated, (params) => {
      createdSlides.push(params.slideId);
    });

    const shape = slide.insertShape(ShapeTypeEnum.RoundRect, {
      left: 100,
      top: 100,
      width: 220,
      height: 80,
    })!;
    shape.setFormula('=125+75');

    expect(formulaEvents.length).toBeGreaterThanOrEqual(1);
    expect(formulaEvents[formulaEvents.length - 1]).toMatchObject({
      formula: '=125+75',
      status: FormulaShapeResultStatus.SUCCESS,
      value: 200,
    });

    const slide2 = deck.appendSlide({ name: 'Second Slide' })!;
    expect(createdSlides).toContain(slide2.getId());

    dispFormula.dispose();
    dispCreated.dispose();
    univer.dispose();
  });

  it('verifies internal audit fixes: FShapeText.setImageFill mode persistence, headless openSlidesPrintDialog()===false, and non-clobbering locale auto-load', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    const localeService = univer.__getInjector().get(LocaleService);
    localeService.load({
      [LocaleType.ZH_CN]: {
        slides: {
          plugin: {
            name: '自定义幻灯片标题',
          },
        },
      },
    });

    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const deck = univerAPI.createPresentation({ name: 'Audit Deck' });

    // 1. Custom pre-existing key preserved while default zh-CN / en-US keys are auto-loaded
    expect(localeService.t('slides.plugin.name')).toBe('自定义幻灯片标题');
    expect(localeService.t('slides.plugin.table')).toBe('幻灯片表格');
    localeService.setLocale(LocaleType.EN_US);
    expect(localeService.t('slides.plugin.table')).toBe('Slides Table');

    // 2. FShapeText.setImageFill persists fillMode / imageFillMode
    const slide = deck.getActiveSlide()!;
    const shape = slide.insertShape(ShapeTypeEnum.Rect, {
      left: 60,
      top: 60,
      width: 240,
      height: 100,
    })!;
    shape
      .getText()
      .setText('Textured Heading')
      .setImageFill('https://example.com/pattern.png', ShapeImageFillModeEnum.Tile);

    const textFill = shape.getShapeData()?.shapeText?.textFill;
    expect(textFill?.fillType).toBe(univerAPI.Enum.ShapeFillEnum.PictureFill);
    expect(textFill?.fillImageSource).toBe('https://example.com/pattern.png');
    expect(textFill?.fillMode).toBe(ShapeImageFillModeEnum.Tile);
    expect(textFill?.imageFillMode).toBe(ShapeImageFillModeEnum.Tile);

    // 3. Headless openSlidesPrintDialog returns false when no UI print handler or window.print exists
    const cmdService = univer.__getInjector().get(ICommandService);
    expect(cmdService.hasCommand('slides-ui.operation.open-print-dialog')).toBe(false);
    expect(univerAPI.openSlidesPrintDialog()).toBe(false);

    univer.dispose();
  });

  it('round-trips OfficeArt URN SmartArt with recursive 3-level hierarchy across encodePptx <-> decodePptx and exports vector %PDF-', async () => {
    expect(SMARTART_OFFICEART_LAYOUT_CATALOG.length).toBeGreaterThanOrEqual(25);
    for (const entry of SMARTART_OFFICEART_LAYOUT_CATALOG) {
      expect(entry.urn.startsWith('urn:microsoft.com/office/officeart/2005/8/layout/')).toBe(true);
    }

    const univer = new Univer();
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const deck = univerAPI.createPresentation({
      id: 'deck-smartart-v16303',
      name: 'SmartArt URN & Multi-Level Fidelity',
    });
    const slide1 = deck.getActiveSlide()!;

    // Insert orgChart1 SmartArt and populate a 3-level (depth 0 -> 1 -> 2) hierarchy tree
    const orgUrn = 'urn:microsoft.com/office/officeart/2005/8/layout/orgChart1';
    const orgSmartArt = slide1.insertSmartArt(
      orgUrn,
      { left: 60, top: 80, width: 820, height: 360 },
      ['Chief Executive Officer']
    )!;
    const initialData = orgSmartArt.getSmartArtData()!;
    const ceoId = initialData.rootNodeIds[0];

    const vpEngId = orgSmartArt.insertSmartArtNode({
      text: 'VP Engineering',
      targetNodeId: ceoId,
      position: SmartArtInsertPositionEnum.Below,
    })!;
    const vpProdId = orgSmartArt.insertSmartArtNode({
      text: 'VP Product',
      targetNodeId: ceoId,
      position: SmartArtInsertPositionEnum.Below,
    })!;
    const archId = orgSmartArt.insertSmartArtNode({
      text: 'Staff Architect',
      targetNodeId: vpEngId,
      position: SmartArtInsertPositionEnum.Below,
    })!;
    const sdeId = orgSmartArt.insertSmartArtNode({
      text: 'Principal SDE',
      targetNodeId: vpEngId,
      position: SmartArtInsertPositionEnum.Below,
    })!;
    const designId = orgSmartArt.insertSmartArtNode({
      text: 'Design Lead',
      targetNodeId: vpProdId,
      position: SmartArtInsertPositionEnum.Below,
    })!;

    expect(vpEngId).toBeTruthy();
    expect(archId).toBeTruthy();
    expect(sdeId).toBeTruthy();
    expect(designId).toBeTruthy();

    // Add a second slide exercising radial1, pyramid1, matrix1, timeline1 + clipped FImage
    const slide2 = deck.appendSlide({ name: 'Multi-Category SmartArt & Clipped Media' })!;
    slide2.insertSmartArt(
      'urn:microsoft.com/office/officeart/2005/8/layout/radial1',
      { left: 40, top: 50, width: 400, height: 200 },
      ['AI Core', 'Data', 'Compute', 'Safety']
    );
    slide2.insertSmartArt(
      'urn:microsoft.com/office/officeart/2005/8/layout/invertedPyramid',
      { left: 480, top: 50, width: 400, height: 200 },
      ['Awareness', 'Activation', 'Retention']
    );
    slide2.insertSmartArt(
      'urn:microsoft.com/office/officeart/2005/8/layout/cycleMatrix',
      { left: 40, top: 280, width: 400, height: 200 },
      ['Strengths', 'Weaknesses', 'Opportunities', 'Threats']
    );
    const clipImgBuilder = slide2
      .newImage()
      .setSource(SAMPLE_DATA_PNG)
      .setAbsolutePosition(520, 290)
      .setSize(260, 180)
      .setClipShape(ShapeTypeEnum.Diamond);
    slide2.insertImage(clipImgBuilder);

    const snapshot = orgSmartArt.slideModel.save();

    // 1. Encode to OpenXML .pptx and inspect genuine DiagramML parts
    const pptxBytes = await encodePptx(snapshot);
    expect(pptxBytes.byteLength).toBeGreaterThan(2000);

    const rawZipMap = unpackZipSync(pptxBytes);
    const entryMap = new Map(
      Array.from(rawZipMap.entries()).map(([name, data]) => [name, new TextDecoder().decode(data)])
    );
    expect(entryMap.has('ppt/diagrams/data1.xml')).toBe(true);
    expect(entryMap.has('ppt/diagrams/layout1.xml')).toBe(true);

    const data1Xml = entryMap.get('ppt/diagrams/data1.xml')!;
    const layout1Xml = entryMap.get('ppt/diagrams/layout1.xml')!;
    expect(data1Xml).toContain('<dgm:ptLst>');
    expect(data1Xml).toContain('<dgm:cxnLst>');
    expect(data1Xml).toContain('Chief Executive Officer');
    expect(data1Xml).toContain('VP Engineering');
    expect(data1Xml).toContain('Staff Architect');
    expect(data1Xml).toContain('Principal SDE');
    expect(data1Xml).toContain('Design Lead');
    expect(layout1Xml).toContain(`uniqueId="${orgUrn}"`);

    // 2. Decode .pptx and assert full recursive multi-level tree & URN fidelity
    const decoded = await decodePptx(pptxBytes);
    expect(decoded.slideOrder.length).toBe(2);

    const decodedSlide1 = decoded.slides[decoded.slideOrder[0]];
    const decodedSa = Object.values(decodedSlide1.elements).find((e) => e.type === 'smartArt');
    expect(decodedSa && decodedSa.type === 'smartArt').toBe(true);
    if (decodedSa && decodedSa.type === 'smartArt') {
      expect(decodedSa.layoutId).toBe(orgUrn);
      expect(decodedSa.layout).toBe('hierarchy');
      expect(decodedSa.smartArtData?.layout.id).toBe(orgUrn);

      // Root (depth 0) -> VP Engineering (depth 1) -> Staff Architect & Principal SDE (depth 2)
      expect(decodedSa.items.length).toBe(1);
      const rootItem = decodedSa.items[0];
      expect(rootItem.title).toBe('Chief Executive Officer');
      expect(rootItem.children?.length).toBe(2);

      const vpEngItem = rootItem.children!.find((c) => c.title === 'VP Engineering')!;
      expect(vpEngItem).toBeTruthy();
      expect(vpEngItem.children?.map((c) => c.title)).toEqual([
        'Staff Architect',
        'Principal SDE',
      ]);

      const vpProdItem = rootItem.children!.find((c) => c.title === 'VP Product')!;
      expect(vpProdItem?.children?.map((c) => c.title)).toEqual(['Design Lead']);
    }

    const decodedSlide2 = decoded.slides[decoded.slideOrder[1]];
    const decodedImg = Object.values(decodedSlide2.elements).find((e) => e.type === 'image');
    expect(decodedImg && decodedImg.type === 'image' ? decodedImg.prstGeom : undefined).toBe(
      'diamond'
    );

    // 3. Export to vector PDF and verify %PDF- output
    const pdfBytes = await exportSlidesToPdfBytes(snapshot);
    const pdfHeader = new TextDecoder().decode(pdfBytes.slice(0, 8));
    expect(pdfHeader.startsWith('%PDF-')).toBe(true);
    expect(pdfBytes.byteLength).toBeGreaterThan(1500);

    univer.dispose();
  });

  it('supports zero-arg slide.newChart(), FSlideChart chart/dataSource getters, and 1.6.3 FormulaShapeResultChanged shapeRef/previousResult', () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const deck = univerAPI.createPresentation({ id: 'deck-v16304', name: 'Chart & Formula Deck' });
    const slide = deck.getActiveSlide()!;

    // Zero-arg slide.newChart() defaults to ChartTypeString.Column ('column')
    const builder = slide.newChart();
    expect(builder.build().type).toBe(ChartTypeString.Column);
    builder.setDataSource({
      categories: ['Q1', 'Q2'],
      series: [{ name: 'Revenue', values: [120, 180] }],
    });
    expect(builder.dataSource).toBeDefined();

    const chart = slide.insertChart(builder)!;
    expect(chart.getType()).toBe('column');
    expect(chart.chart.type).toBe('column');
    expect(chart.dataSource).toBeDefined();

    // FormulaShapeResultChanged 1.6.3 shapeRef + previousResult + result
    const shape = slide.insertShape(ShapeTypeEnum.RoundRect, {
      left: 80,
      top: 80,
      width: 240,
      height: 80,
    })!;

    const observed: Array<{
      shapeId: string;
      prevDisplay: string;
      nextDisplay: string;
    }> = [];
    const disp = univerAPI.addEvent(
      univerAPI.Event.FormulaShapeResultChanged,
      ({ shape: changedShape, shapeRef, previousResult, result }) => {
        observed.push({
          shapeId: changedShape?.getId() ?? shapeRef.shapeId,
          prevDisplay: previousResult.displayText,
          nextDisplay: result.displayText,
        });
      }
    );

    shape.setFormula({ formula: '=400+600', externalReferences: [] });
    shape.setFormulaNumberFormat('$#,##0.00');

    expect(observed).toHaveLength(2);
    expect(observed[0]).toEqual({
      shapeId: shape.getId(),
      prevDisplay: '',
      nextDisplay: '1000',
    });
    expect(observed[1]).toEqual({
      shapeId: shape.getId(),
      prevDisplay: '1000',
      nextDisplay: '$1,000.00',
    });

    disp.dispose();
    univer.dispose();
  });
});
