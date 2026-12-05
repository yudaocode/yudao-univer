import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  AddSlideElementCommand,
  AddSlidePageCommand,
  AddSlideSectionCommand,
  AlignSlideElementsCommand,
  compileSlidesWithDataset,
  createDefaultSlideUnitData,
  createSampleExecutiveDeckData,
  DeleteSlideElementsCommand,
  DeleteSlidePageCommand,
  DuplicateSlidePageCommand,
  EMU_PER_PT,
  exportPptxBytes,
  exportSlidesToPdfBytes,
  extractSlideDatasetCodes,
  FindAndReplaceSlideTextCommand,
  importPptxBytes,
  type ISlideChartElement,
  type ISlideConnectorElement,
  type ISlideShapeElement,
  type ISlideSmartArtElement,
  type ISlideTableElement,
  type ISlideTextElement,
  type ISlideUnitData,
  ReorderSlideElementLayerCommand,
  ReorderSlidePagesCommand,
  renderSlideChartToSvg,
  renderSlidePageToSvg,
  renderSlideSmartArtToSvg,
  SetSlideAnimationsCommand,
  SetSlideSizeCommand,
  SLIDE_SIZE_PRESETS,
  SLIDE_THEME_PRESETS,
  type SlideUnitModel,
  UniverSlidesPlugin,
  unpackZipSync,
  UpdateSlideElementsCommand,
  UpdateSlidePagePropsCommand,
  UpdateSlideThemeCommand,
} from '../index';

describe('@yudaocode/univer-slides core model, PPTX OpenXML codec, template engine, PDF exporter & Facade', () => {
  it('round-trips multi-slide .pptx OpenXML archives (text, WordArt, 16 shapes, connectors, tables, native <c:chart>, SmartArt, speaker notes, transitions, animations, hidden slides, theme & slide size)', async () => {
    const sample = createSampleExecutiveDeckData({
      id: 'deck-rt-1',
      name: '2026 年度战略演示文稿',
    });

    // Customize slidesize to 4:3 to verify EMU size serialization & restoration
    sample.slideSize = { ...SLIDE_SIZE_PRESETS['4:3'] };
    sample.theme = {
      ...SLIDE_THEME_PRESETS[2],
      name: 'Emerald Custom',
    };

    // Mark Slide 3 hidden + add pie chart & star5 shape & animations
    const s3 = sample.slides['slide-smartart'];
    s3.hidden = true;
    s3.transition = { type: 'zoom', durationMs: 850, advanceAfterMs: 4500 };
    s3.speakerNotes = '第三页备注：隐藏备用页\n仅在深度问答环节展示。';
    s3.elements['el-star'] = {
      id: 'el-star',
      type: 'shape',
      name: '重点星标',
      shapeType: 'star5',
      x: 780,
      y: 28,
      width: 64,
      height: 64,
      fillColor: '#f59e0b',
      strokeColor: '#b45309',
      strokeWidth: 2,
      text: 'TOP',
      textColor: '#ffffff',
      fontWeight: 'bold',
    };
    s3.elementOrder.push('el-star');

    const pptxBytes = await exportPptxBytes(sample);
    expect(pptxBytes.byteLength).toBeGreaterThan(2000);
    // Standard PK\x03\x04 ZIP header
    expect(pptxBytes[0]).toBe(0x50);
    expect(pptxBytes[1]).toBe(0x4b);

    // Inspect OpenXML ZIP entries directly
    const zipEntries = unpackZipSync(pptxBytes);
    expect(zipEntries.has('[Content_Types].xml')).toBe(true);
    expect(zipEntries.has('_rels/.rels')).toBe(true);
    expect(zipEntries.has('ppt/presentation.xml')).toBe(true);
    expect(zipEntries.has('ppt/_rels/presentation.xml.rels')).toBe(true);
    expect(zipEntries.has('ppt/theme/theme1.xml')).toBe(true);
    expect(zipEntries.has('ppt/slideMasters/slideMaster1.xml')).toBe(true);
    expect(zipEntries.has('ppt/slideLayouts/slideLayout1.xml')).toBe(true);
    expect(zipEntries.has('ppt/charts/chart1.xml')).toBe(true);
    expect(zipEntries.has('ppt/notesSlides/notesSlide3.xml')).toBe(true);

    const presXml = new TextDecoder().decode(zipEntries.get('ppt/presentation.xml')!);
    expect(presXml).toContain(`cx="${960 * EMU_PER_PT}"`);
    expect(presXml).toContain(`cy="${720 * EMU_PER_PT}"`);

    const chart1Xml = new TextDecoder().decode(zipEntries.get('ppt/charts/chart1.xml')!);
    expect(chart1Xml).toContain('<c:chartSpace');
    expect(chart1Xml).toContain('<c:barChart>');
    expect(chart1Xml).toContain('<c:lineChart>');

    const slide3Xml = new TextDecoder().decode(zipEntries.get('ppt/slides/slide3.xml')!);
    expect(slide3Xml).toContain('show="0"');
    expect(slide3Xml).toContain('<p:transition');

    // Import back into ISlideUnitData
    const imported = await importPptxBytes(pptxBytes);
    expect(imported.name).toBe('2026 年度战略演示文稿');
    expect(imported.slideSize.preset).toBe('4:3');
    expect(imported.slideSize.widthPt).toBe(960);
    expect(imported.slideSize.heightPt).toBe(720);
    expect(imported.theme.name).toBe('Emerald Custom');
    expect(imported.theme.colors.primary.toLowerCase()).toBe(
      SLIDE_THEME_PRESETS[2].colors.primary.toLowerCase()
    );
    expect(imported.slideOrder.length).toBe(4);
    expect(imported.sections.length).toBe(2);

    // Slide 1: WordArt title + gradient background + animations + speaker notes
    const impS1 = imported.slides[imported.slideOrder[0]];
    expect(impS1.background?.type).toBe('gradient');
    expect(impS1.speakerNotes).toContain('本季度核心增长亮点');
    expect(impS1.animations.length).toBe(2);
    const impCoverTitle = Object.values(impS1.elements).find(
      (e) => e.type === 'text' && e.text.includes('数字化经营分析')
    ) as ISlideTextElement | undefined;
    expect(impCoverTitle).toBeDefined();
    expect(impCoverTitle?.wordArt?.enabled).toBe(true);

    // Slide 2: KPI shapes + Connector + Native <c:chart>
    const impS2 = imported.slides[imported.slideOrder[1]];
    const impConn = Object.values(impS2.elements).find(
      (e) => e.type === 'connector'
    ) as ISlideConnectorElement | undefined;
    expect(impConn).toBeDefined();
    expect(impConn?.fromElementId).toBe('el-s2-kpi1');
    expect(impConn?.toElementId).toBe('el-s2-kpi2');

    const impChart = Object.values(impS2.elements).find(
      (e) => e.type === 'chart'
    ) as ISlideChartElement | undefined;
    expect(impChart).toBeDefined();
    expect(impChart?.chartType).toBe('combo');
    expect(impChart?.categories).toEqual(['Q1', 'Q2', 'Q3', 'Q4']);
    expect(impChart?.series.length).toBe(2);
    expect(impChart?.series[0].values).toEqual([128, 156, 189, 234]);
    expect(impChart?.series[1].values).toEqual([52, 68, 86, 112]);

    // Slide 3: Hidden flag, zoom transition, speaker notes, star5 shape, SmartArt
    const impS3 = imported.slides[imported.slideOrder[2]];
    expect(impS3.hidden).toBe(true);
    expect(impS3.transition?.type).toBe('zoom');
    expect(impS3.speakerNotes).toBe('第三页备注：隐藏备用页\n仅在深度问答环节展示。');
    const impStar = Object.values(impS3.elements).find(
      (e) => e.type === 'shape' && (e as ISlideShapeElement).shapeType === 'star5'
    ) as ISlideShapeElement | undefined;
    expect(impStar?.text).toBe('TOP');
    const impSmartArt = Object.values(impS3.elements).find(
      (e) => e.type === 'smartArt'
    ) as ISlideSmartArtElement | undefined;
    expect(impSmartArt?.layout).toBe('process');
    expect(impSmartArt?.items.length).toBe(4);

    // Slide 4: Table structure & cells
    const impS4 = imported.slides[imported.slideOrder[3]];
    const impTable = Object.values(impS4.elements).find(
      (e) => e.type === 'table'
    ) as ISlideTableElement | undefined;
    expect(impTable).toBeDefined();
    expect(impTable?.rows).toBe(4);
    expect(impTable?.cols).toBe(4);
    expect(impTable?.cells[1][0].text).toBe('华东大区');
  });

  it('compiles ${} scalars, chart dataset bindings, and #{} dynamic table expansion with automatic multi-slide pagination', () => {
    const tpl = createSampleExecutiveDeckData({ id: 'tpl-1', name: '${meta.quarter} 经营简报' });
    // Configure Slide 4 table with #{sales.*} loop expressions
    const tableSlide = tpl.slides['slide-table'];
    const tableEl = tableSlide.elements['el-s4-table'] as ISlideTableElement;
    tableEl.rows = 2;
    tableEl.rowHeights = [42, 48];
    tableEl.cells = [
      [
        { text: '序号', bold: true, align: 'center' },
        { text: '区域名称', bold: true, align: 'left' },
        { text: '负责人', bold: true, align: 'center' },
        { text: '营收 (万)', bold: true, align: 'right' },
      ],
      [
        { text: '#{#index}', align: 'center' },
        { text: '#{sales.region}', align: 'left' },
        { text: '#{sales.owner}', align: 'center' },
        { text: '#{sales.amount}', align: 'right', bold: true },
      ],
    ];

    const extracted = extractSlideDatasetCodes(tpl);
    expect(extracted.codes).toEqual(expect.arrayContaining(['meta', 'kpi', 'quarterlyTrend', 'sales']));
    expect(extracted.tableLoopCodes).toContain('sales');
    expect(extracted.chartDatasetCodes).toContain('quarterlyTrend');

    const datasets = {
      meta: { quarter: '2026 Q4' },
      kpi: { revenue: '6.82 亿', margin: '+4.6 pct' },
      quarterlyTrend: [
        { quarter: '26Q1', revenue: 140, profit: 58 },
        { quarter: '26Q2', revenue: 165, profit: 71 },
        { quarter: '26Q3', revenue: 192, profit: 89 },
        { quarter: '26Q4', revenue: 248, profit: 118 },
      ],
      sales: [
        { region: '华东大区', owner: '林远航', amount: '9,860' },
        { region: '华南大区', owner: '陈思源', amount: '7,420' },
        { region: '华北大区', owner: '周明哲', amount: '6,150' },
        { region: '西南大区', owner: '赵欣然', amount: '4,890' },
        { region: '西北大区', owner: '孙浩然', amount: '3,210' },
        { region: '东北大区', owner: '韩雪松', amount: '2,980' },
        { region: '华中大区', owner: '沈清秋', amount: '5,430' },
      ],
    };

    // 7 detail rows with maxRowsPerSlide = 3 -> 3 table slides: page 1 (3 rows), (续 2/3) (3 rows), (续 3/3) (1 row)
    const compiled = compileSlidesWithDataset(tpl, datasets, { maxRowsPerSlide: 3 });
    expect(compiled.name).toBe('2026 Q4 经营简报');
    // Original 4 slides + 2 continuation slides = 6 slides
    expect(compiled.slideOrder.length).toBe(6);

    // Check scalar substitution on cover & KPI slide
    const s1 = compiled.slides[compiled.slideOrder[0]];
    const badge = s1.elements['el-cover-badge'] as ISlideShapeElement;
    expect(badge.text).toBe('2026 Q4 经营复盘报告');

    const s2 = compiled.slides[compiled.slideOrder[1]];
    const kpi1 = s2.elements['el-s2-kpi1'] as ISlideShapeElement;
    expect(kpi1.text).toContain('6.82 亿');
    const chart = s2.elements['el-s2-chart'] as ISlideChartElement;
    expect(chart.categories).toEqual(['26Q1', '26Q2', '26Q3', '26Q4']);
    expect(chart.series[0].values).toEqual([140, 165, 192, 248]);
    expect(chart.series[1].values).toEqual([58, 71, 89, 118]);

    // Check paginated table slides (indices 3, 4, 5)
    const pageA = compiled.slides[compiled.slideOrder[3]];
    const pageB = compiled.slides[compiled.slideOrder[4]];
    const pageC = compiled.slides[compiled.slideOrder[5]];
    expect(pageB.title).toContain('(续 2/3)');
    expect(pageC.title).toContain('(续 3/3)');

    const tblA = Object.values(pageA.elements).find((e) => e.type === 'table') as ISlideTableElement;
    const tblB = Object.values(pageB.elements).find((e) => e.type === 'table') as ISlideTableElement;
    const tblC = Object.values(pageC.elements).find((e) => e.type === 'table') as ISlideTableElement;
    expect(tblA.rows).toBe(4); // 1 header + 3 detail rows
    expect(tblB.rows).toBe(4); // 1 header + 3 detail rows (header preserved!)
    expect(tblC.rows).toBe(2); // 1 header + 1 detail row
    expect(tblB.cells[0][1].text).toBe('区域名称');
    expect(tblB.cells[1][1].text).toBe('西南大区');
    expect(tblC.cells[1][0].text).toBe('7');
    expect(tblC.cells[1][1].text).toBe('华中大区');
  });

  it('executes commands, Find & Replace, alignment, sections, and reversible Undo/Redo cleanly', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverSlidesPlugin);
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const instanceService = injector.get(IUniverInstanceService);

    const model = instanceService.createUnit<Partial<ISlideUnitData>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      createDefaultSlideUnitData({ id: 'cmd-unit-1', name: '命令回退验证' })
    );
    expect(model.getSlideOrder().length).toBe(1);

    // Add Slide 2
    expect(
      commandService.syncExecuteCommand(AddSlidePageCommand.id, {
        unitId: 'cmd-unit-1',
        layoutId: 'twoColumn',
        title: '双栏分析页',
      })
    ).toBe(true);
    expect(model.getSlideOrder().length).toBe(2);
    const secondSlideId = model.getActiveSlideId();

    // Add two shapes & align them
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: 'cmd-unit-1',
      slideId: secondSlideId,
      elementType: 'shape',
      element: { id: 'sh-a', x: 60, y: 120, width: 100, height: 60, text: 'Alpha 旧词' } as Partial<ISlideShapeElement>,
    });
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: 'cmd-unit-1',
      slideId: secondSlideId,
      elementType: 'shape',
      element: { id: 'sh-b', x: 360, y: 240, width: 100, height: 60, text: 'Beta 旧词' } as Partial<ISlideShapeElement>,
    });

    expect(
      commandService.syncExecuteCommand(AlignSlideElementsCommand.id, {
        unitId: 'cmd-unit-1',
        slideId: secondSlideId,
        elementIds: ['sh-a', 'sh-b'],
        mode: 'top',
      })
    ).toBe(true);
    expect(model.getElement(secondSlideId, 'sh-b')?.y).toBe(120);

    // Reorder element layer, add section, update theme & slide size, set animations
    expect(
      commandService.syncExecuteCommand(ReorderSlideElementLayerCommand.id, {
        unitId: 'cmd-unit-1',
        slideId: secondSlideId,
        elementId: 'sh-a',
        action: 'front',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(AddSlideSectionCommand.id, {
        unitId: 'cmd-unit-1',
        title: '新增章节',
        slideIds: [secondSlideId],
      })
    ).toBe(true);
    expect(model.getSections().length).toBe(2);

    expect(
      commandService.syncExecuteCommand(SetSlideAnimationsCommand.id, {
        unitId: 'cmd-unit-1',
        slideId: secondSlideId,
        animations: [
          {
            id: 'anim-1',
            elementId: 'sh-a',
            category: 'entrance',
            effect: 'flyIn',
            trigger: 'onClick',
            durationMs: 500,
            delayMs: 0,
          },
        ],
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(UpdateSlideThemeCommand.id, {
        unitId: 'cmd-unit-1',
        theme: SLIDE_THEME_PRESETS[1],
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(SetSlideSizeCommand.id, {
        unitId: 'cmd-unit-1',
        preset: '4:3',
      })
    ).toBe(true);
    expect(model.getSlideSize().heightPt).toBe(720);

    // Update element & page props, duplicate & reorder & delete
    expect(
      commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: 'cmd-unit-1',
        slideId: secondSlideId,
        updates: [{ id: 'sh-a', patch: { text: 'Alpha 旧词 升级' } as Partial<ISlideShapeElement> }],
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: 'cmd-unit-1',
        slideId: secondSlideId,
        patch: { speakerNotes: '演讲词包含 旧词 标记' },
      })
    ).toBe(true);

    // Find & Replace across slides + speaker notes
    expect(
      commandService.syncExecuteCommand(FindAndReplaceSlideTextCommand.id, {
        unitId: 'cmd-unit-1',
        findText: '旧词',
        replaceText: '新引擎',
      })
    ).toBe(true);
    expect((model.getElement(secondSlideId, 'sh-a') as ISlideShapeElement).text).toBe('Alpha 新引擎 升级');
    expect(model.getSlide(secondSlideId)?.speakerNotes).toBe('演讲词包含 新引擎 标记');

    // Undo Find & Replace via Univer native UndoCommand!
    await commandService.executeCommand(UndoCommand.id);
    expect((model.getElement(secondSlideId, 'sh-a') as ISlideShapeElement).text).toBe('Alpha 旧词 升级');
    expect(model.getSlide(secondSlideId)?.speakerNotes).toBe('演讲词包含 旧词 标记');

    // Redo Find & Replace via Univer native RedoCommand!
    await commandService.executeCommand(RedoCommand.id);
    expect((model.getElement(secondSlideId, 'sh-a') as ISlideShapeElement).text).toBe('Alpha 新引擎 升级');

    // Duplicate, Reorder, Delete element & Delete page
    expect(
      commandService.syncExecuteCommand(DuplicateSlidePageCommand.id, {
        unitId: 'cmd-unit-1',
        slideId: secondSlideId,
      })
    ).toBe(true);
    expect(model.getSlideOrder().length).toBe(3);
    expect(
      commandService.syncExecuteCommand(ReorderSlidePagesCommand.id, {
        unitId: 'cmd-unit-1',
        slideId: secondSlideId,
        direction: 'up',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
        unitId: 'cmd-unit-1',
        slideId: secondSlideId,
        elementIds: ['sh-b'],
      })
    ).toBe(true);
    expect(model.getElement(secondSlideId, 'sh-b')).toBeUndefined();
    expect(
      commandService.syncExecuteCommand(DeleteSlidePageCommand.id, {
        unitId: 'cmd-unit-1',
        slideId: secondSlideId,
      })
    ).toBe(true);
    expect(model.getSlideOrder().length).toBe(2);

    univer.dispose();
  });

  it('exports crisp vector PDF bytes (standard widescreen, hidden slide filtering, and A4 Speaker Notes handout mode) and renders vector Chart/SmartArt SVGs', async () => {
    const deck = createSampleExecutiveDeckData({ id: 'pdf-deck-1' });
    deck.slides['slide-smartart'].hidden = true;

    // Verify pure-TS vector SVG renderers across chart types & SmartArt layouts
    for (const chartType of ['bar', 'column', 'line', 'pie', 'doughnut', 'area', 'radar', 'scatter', 'combo'] as const) {
      const svg = renderSlideChartToSvg({
        id: `c-${chartType}`,
        type: 'chart',
        x: 0,
        y: 0,
        width: 400,
        height: 240,
        chartType,
        title: `图表 ${chartType}`,
        categories: ['A', 'B', 'C'],
        series: [
          { name: 'S1', values: [30, 60, 45] },
          { name: 'S2', values: [20, 40, 75] },
        ],
      });
      expect(svg.startsWith('<svg')).toBe(true);
      expect(svg).toContain(`图表 ${chartType}`);
    }

    for (const layout of ['process', 'cycle', 'hierarchy', 'list', 'pyramid'] as const) {
      const svg = renderSlideSmartArtToSvg({
        id: `sa-${layout}`,
        type: 'smartArt',
        x: 0,
        y: 0,
        width: 480,
        height: 220,
        layout,
        title: `图示 ${layout}`,
        items: [
          { id: '1', title: '节点一', subtitle: '说明' },
          { id: '2', title: '节点二', subtitle: '说明' },
          { id: '3', title: '节点三', subtitle: '说明' },
        ],
      });
      expect(svg.startsWith('<svg')).toBe(true);
      expect(svg).toContain(`图示 ${layout}`);
    }

    const pageSvg = renderSlidePageToSvg(deck.slides['slide-cover'], deck, 1);
    expect(pageSvg.startsWith('<svg')).toBe(true);

    // 1. Standard PDF export (excludes hidden Slide 3 -> 3 pages of 960x540)
    const pdfStandard = await exportSlidesToPdfBytes(deck, { includeHiddenSlides: false });
    const header = new TextDecoder().decode(pdfStandard.subarray(0, 5));
    expect(header).toBe('%PDF-');
    const parsedStandard = await PDFDocument.load(pdfStandard);
    expect(parsedStandard.getPageCount()).toBe(3);
    expect(parsedStandard.getPage(0).getSize()).toEqual({ width: 960, height: 540 });

    // 2. Include hidden slides -> 4 pages
    const pdfWithHidden = await exportSlidesToPdfBytes(deck, { includeHiddenSlides: true });
    const parsedWithHidden = await PDFDocument.load(pdfWithHidden);
    expect(parsedWithHidden.getPageCount()).toBe(4);

    // 3. Handout Notes mode -> A4 portrait pages (595.28 x 841.89)
    const pdfHandout = await exportSlidesToPdfBytes(deck, {
      includeHiddenSlides: true,
      handoutNotesMode: true,
    });
    const parsedHandout = await PDFDocument.load(pdfHandout);
    expect(parsedHandout.getPageCount()).toBe(4);
    const handoutSize = parsedHandout.getPage(0).getSize();
    expect(handoutSize.width).toBeCloseTo(595.28, 1);
    expect(handoutSize.height).toBeCloseTo(841.89, 1);
  });

  it('exposes FUniver & FSlideDeck Facade API (createSlideDeck, getActiveSlideDeck, importPptx, exportPptx, exportSlidePdf) with zero Node fs/zlib imports', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverSlidesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const deck = univerAPI.createSlideDeck(
      createSampleExecutiveDeckData({ id: 'facade-deck-1', name: 'Facade 演示文稿' })
    );
    expect(deck.getId()).toBe('facade-deck-1');
    expect(univerAPI.getActiveSlideDeck()?.getId()).toBe('facade-deck-1');
    expect(deck.getSlideCount()).toBe(4);

    const addedSlide = deck.addSlide({ layoutId: 'blank', title: '新增空白页' });
    expect(addedSlide?.getTitle()).toBe('新增空白页');
    expect(deck.getSlideCount()).toBe(5);
    addedSlide?.addElement('codeBlock', { x: 80, y: 80, width: 400, height: 180 });
    addedSlide?.addElement('sheetEmbed', { x: 500, y: 80, width: 380, height: 180 });
    addedSlide?.setSpeakerNotes('Facade 代码块与表格快照演示备注');

    const replaced = deck.findAndReplace('数字化经营分析', '智能化战略复盘');
    expect(replaced).toBeGreaterThanOrEqual(1);
    expect(deck.undo()).toBe(true);
    expect(deck.redo()).toBe(true);

    const pptxBytes = await univerAPI.exportPptx();
    expect(pptxBytes.byteLength).toBeGreaterThan(1500);

    const importedDeck = await univerAPI.importPptx(pptxBytes, {
      unitId: 'facade-imported-1',
      name: '回环导入文稿',
    });
    expect(importedDeck.getId()).toBe('facade-imported-1');
    expect(importedDeck.getSlideCount()).toBe(5);
    expect(importedDeck.getSlides()[1].getTitle()).toBe('新增空白页');
    expect(importedDeck.getSlides()[1].getSpeakerNotes()).toBe('Facade 代码块与表格快照演示备注');

    const pdfBytes = await univerAPI.exportSlidePdf('facade-imported-1', { handoutNotesMode: false });
    expect(new TextDecoder().decode(pdfBytes.subarray(0, 5))).toBe('%PDF-');

    // Bundle hygiene check when built artifacts exist
    for (const rel of ['../../lib/es/index.js', '../../lib/cjs/index.js', '../../lib/cjs/facade/index.js']) {
      const target = resolve(__dirname, rel);
      if (existsSync(target)) {
        const code = readFileSync(target, 'utf8');
        expect(code).not.toContain('require("fs")');
        expect(code).not.toContain('require("zlib")');
      }
    }
    const facadeCjs = resolve(__dirname, '../../lib/cjs/facade/index.js');
    if (existsSync(facadeCjs)) {
      expect(readFileSync(facadeCjs, 'utf8')).not.toContain('createIdentifier(');
    }

    univer.dispose();
  });
});
