import { LocaleType, Univer } from '@univerjs/core';
import { FEnum, FEventName, FUniver } from '@univerjs/core/facade';
import {
  decodePDFRawStream,
  PDFArray,
  PDFDocument,
  PDFName,
  PDFRawStream,
  PDFRef,
} from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  buildPdfTableThemePatch,
  ChartLinePointShape,
  ChartThemeName,
  ChartTypeString,
  createDefaultElement,
  createDefaultPdfUnitData,
  exportPdfBytes,
  extractNativeTextSpansFromPdfBytes,
  formatPdfListItemMarker,
  formatPdfListItemRows,
  FormulaShapeResultStatus,
  fromPdfmeTemplate,
  groupPdfTableThemePresets,
  importPdfBytesToUnit,
  type IPdfListElement,
  type IPdfTableElement,
  type IPdfTableThemeOptions,
  PDF_LIST_PRESET_SPECS,
  PDF_TABLE_THEME_PRESETS,
  PdfElementType,
  PdfListPresetId,
  resolvePdfTableThemeStyle,
  ShapeFillEnum,
  ShapeLineTypeEnum,
  ShapeOperatorEnum,
  ShapeTypeEnum,
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtNodeRoleEnum,
  SmartArtTextFontSizeModeEnum,
  toPdfmeTemplate,
  UniverPdfsPlugin,
} from '../index';

function decodePageStreamLatin1(doc: PDFDocument, pageIdx: number): string {
  const page = doc.getPage(pageIdx);
  const contentsEntry = page.node.get(PDFName.of('Contents'));
  const parts: string[] = [];
  const decodeOne = (entry: unknown) => {
    const resolved = entry instanceof PDFRef ? doc.context.lookup(entry) : entry;
    if (resolved instanceof PDFRawStream) {
      const bytes = decodePDFRawStream(resolved).decode();
      parts.push(new TextDecoder('latin1').decode(bytes));
    }
  };
  const root = contentsEntry instanceof PDFRef ? doc.context.lookup(contentsEntry) : contentsEntry;
  if (root instanceof PDFArray) {
    for (let i = 0; i < root.size(); i++) {
      decodeOne(root.get(i));
    }
  } else {
    decodeOne(root);
  }
  return parts.join('\n');
}

describe('v1.6.303 Univer PDFs deep alignment parity suite', () => {
  it('1. exposes 0-diff shared Chart*, Shape*, SmartArt*, FormulaShapeResultStatus enums on FEnum and FormulaShapeResultChanged on FEventName', () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    // Event parity
    expect(univerAPI.Event.FormulaShapeResultChanged).toBe('FormulaShapeResultChanged');
    expect(FEventName.get().FormulaShapeResultChanged).toBe('FormulaShapeResultChanged');
    expect(univerAPI.Event.PdfLoaded).toBe('PdfLoaded');
    expect(univerAPI.Event.BeforePdfPrint).toBe('BeforePdfPrint');

    // FormulaShapeResultStatus parity
    expect(univerAPI.Enum.FormulaShapeResultStatus).toBe(FormulaShapeResultStatus);
    expect(univerAPI.Enum.FormulaShapeResultStatus).toEqual({
      EMPTY: 'EMPTY',
      PENDING: 'PENDING',
      SUCCESS: 'SUCCESS',
      ERROR: 'ERROR',
    });

    // All 39 Chart* enums
    const expected39ChartEnumKeys = [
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
      'ChartTypeString',
      'ChartVisualMapType',
      'ChartWaterfallPointRole',
      'ChartWaterfallStackTypeEnum',
      'ChartWaterfallStyleTarget',
      'ChartWordCloudShapeEnum',
    ] as const;
    expect(expected39ChartEnumKeys).toHaveLength(39);
    const enumBag = univerAPI.Enum as unknown as Record<string, Record<string, unknown>>;
    for (const key of expected39ChartEnumKeys) {
      expect(enumBag[key]).toBeDefined();
      expect(Object.keys(enumBag[key]).length).toBeGreaterThan(0);
    }
    expect(univerAPI.Enum.ChartTypeString).toBe(ChartTypeString);
    expect(univerAPI.Enum.ChartTypeString.Line3D).toBe('line3D');
    expect(univerAPI.Enum.ChartTypeString.PieOfPie).toBe('pieOfPie');
    expect(univerAPI.Enum.ChartTypeString.Chord).toBe('chord');
    expect(univerAPI.Enum.ChartLinePointShape).toBe(ChartLinePointShape);
    expect(univerAPI.Enum.ChartLinePointShape.EmptyCircle).toBe('emptyCircle');
    expect(univerAPI.Enum.ChartLinePointShape.EmptyDiamond).toBe('emptyDiamond');
    expect(univerAPI.Enum.ChartLinePointShape.EmptyArrow).toBe('emptyArrow');
    expect(univerAPI.Enum.ChartThemeName).toBe(ChartThemeName);
    expect(univerAPI.Enum.ChartThemeName.UniverGradient1).toBe('univerGradient1');
    expect(univerAPI.Enum.ChartThemeName.UniverGradient6).toBe('univerGradient6');

    // All 15+ Shape* enums (including 189+ ShapeTypeEnum, PatternFill/PictureFill, GradientLine)
    const expectedShapeEnumKeys = [
      'ShapeArrowSizeEnum',
      'ShapeArrowTypeEnum',
      'ShapeFillEnum',
      'ShapeGradientTypeEnum',
      'ShapeImageFillModeEnum',
      'ShapeImageSourceTypeEnum',
      'ShapeLineCapEnum',
      'ShapeLineDashEnum',
      'ShapeLineJoinEnum',
      'ShapeLineTypeEnum',
      'ShapeOperatorEnum',
      'ShapeSketchTypeEnum',
      'ShapeTextAutoFitType',
      'ShapeTextDirection',
      'ShapeTextWrapType',
      'ShapeTypeEnum',
    ] as const;
    for (const key of expectedShapeEnumKeys) {
      expect(enumBag[key]).toBeDefined();
    }
    expect(univerAPI.Enum.ImageFillModeEnum).toBeDefined();
    expect(univerAPI.Enum.ShapeTypeEnum).toBe(ShapeTypeEnum);
    expect(Object.keys(univerAPI.Enum.ShapeTypeEnum).length).toBeGreaterThanOrEqual(189);
    expect(univerAPI.Enum.ShapeFillEnum.PatternFill).toBe(ShapeFillEnum.PatternFill);
    expect(univerAPI.Enum.ShapeFillEnum.PictureFill).toBe(ShapeFillEnum.PictureFill);
    expect(univerAPI.Enum.ShapeLineTypeEnum.GradientLine).toBe(ShapeLineTypeEnum.GradientLine);
    expect(univerAPI.Enum.ShapeOperatorEnum.AddSub).toBe(ShapeOperatorEnum.AddSub);

    // All 5 SmartArt* enums
    expect(univerAPI.Enum.SmartArtCategoryEnum).toBe(SmartArtCategoryEnum);
    expect(univerAPI.Enum.SmartArtDirectionEnum).toBe(SmartArtDirectionEnum);
    expect(univerAPI.Enum.SmartArtInsertPositionEnum).toBe(SmartArtInsertPositionEnum);
    expect(univerAPI.Enum.SmartArtNodeRoleEnum).toBe(SmartArtNodeRoleEnum);
    expect(univerAPI.Enum.SmartArtTextFontSizeModeEnum).toBe(SmartArtTextFontSizeModeEnum);
    expect(FEnum.get().SmartArtCategoryEnum).toBe(SmartArtCategoryEnum);

    univer.dispose();
  });

  it('2. resolves distinct styles across all 64 univer* table themes + 6 themeOptions, exports valid %PDF-, and round-trips through pdfme & PDF bytes', async () => {
    const univerPresets = PDF_TABLE_THEME_PRESETS.filter((p) => p.id.startsWith('univer'));
    expect(univerPresets).toHaveLength(64);

    const groups = groupPdfTableThemePresets(false);
    expect(groups).toHaveLength(8);
    expect(groups.reduce((sum, g) => sum + g.presets.length, 0)).toBe(64);

    // Every one of the 64 univer* presets produces a distinct style signature
    const signatures = new Set<string>();
    for (const preset of univerPresets) {
      const resolved = resolvePdfTableThemeStyle(preset.id);
      const sig = JSON.stringify({
        borderColor: resolved.borderColor,
        borderWidth: resolved.borderWidth,
        borderWidths: resolved.borderWidths,
        headBgColor: resolved.headBgColor,
        headTextColor: resolved.headTextColor,
        stripeBgColor: resolved.stripeBgColor,
        firstColumnBgColor: resolved.firstColumnBgColor,
      });
      signatures.add(sig);
    }
    expect(signatures.size).toBe(64);

    // Each of the 6 themeOptions toggles distinct resolved style properties
    const baseOff = resolvePdfTableThemeStyle('univerBlueSoftGrid', {
      firstRow: false,
      lastRow: false,
      bandedRows: false,
      bandedColumns: false,
      firstColumn: false,
      lastColumn: false,
    });
    expect(baseOff.headBgColor).toBe('#FFFFFF');
    expect(baseOff.headFontWeight).toBe('normal');
    expect(baseOff.stripeBgColor).toBeUndefined();
    expect(baseOff.bandedColumnBgColor).toBeUndefined();
    expect(baseOff.firstColumnBgColor).toBeUndefined();
    expect(baseOff.lastColumnBgColor).toBeUndefined();
    expect(baseOff.lastRowBgColor).toBeUndefined();

    const allOn = resolvePdfTableThemeStyle('univerBlueSoftGrid', {
      firstRow: true,
      lastRow: true,
      bandedRows: true,
      bandedColumns: true,
      firstColumn: true,
      lastColumn: true,
    });
    expect(allOn.headBgColor).toBe('#EFF6FF');
    expect(allOn.headFontWeight).toBe('bold');
    expect(allOn.stripeBgColor).toBeTruthy();
    expect(allOn.bandedColumnBgColor).toBeTruthy();
    expect(allOn.firstColumnBgColor).toBeTruthy();
    expect(allOn.lastColumnBgColor).toBeTruthy();
    expect(allOn.lastRowBgColor).toBeTruthy();
    expect(allOn.lastRowTopBorderWidth).toBeGreaterThan(baseOff.lastRowTopBorderWidth);

    const horizStyle = resolvePdfTableThemeStyle('univerTealHorizontalLines');
    expect(horizStyle.horizontalLinesOnly).toBe(true);
    expect(horizStyle.borderWidths).toEqual({ top: 0.75, right: 0, bottom: 0.75, left: 0 });

    // Author a unit with themed table, export %PDF-, and round-trip through BOTH pdfme and importPdfBytesToUnit
    const unit = createDefaultPdfUnitData({ id: 'v16303-table-rt', name: 'Themed Table Doc' });
    const pageId = unit.document.pageOrder[0];
    const baseTable = createDefaultElement(PdfElementType.TABLE, {
      id: 'tbl-themed',
      transform: { left: 36, top: 60, width: 480, height: 140 },
    }) as IPdfTableElement;
    baseTable.rows = [
      ['North', '120', '340'],
      ['South', '95', '210'],
      ['Total', '215', '550'],
    ];
    const targetOpts: IPdfTableThemeOptions = {
      firstRow: true,
      lastRow: true,
      bandedRows: true,
      bandedColumns: true,
      firstColumn: true,
      lastColumn: true,
    };
    const themedTable: IPdfTableElement = {
      ...baseTable,
      ...buildPdfTableThemePatch(baseTable, 'univerTealHeaderAccent', targetOpts),
    };
    unit.editState.elementsByPage[pageId]['tbl-themed'] = themedTable;
    unit.editState.elementOrderByPage[pageId] = ['tbl-themed'];

    // 2a) pdfme round-trip
    const pdfmeTpl = toPdfmeTemplate(unit);
    expect(pdfmeTpl.schemas[0][0].themeId).toBe('univerTealHeaderAccent');
    expect(pdfmeTpl.schemas[0][0].themeOptions).toEqual(targetOpts);
    const fromPdfme = fromPdfmeTemplate(pdfmeTpl);
    const rtPdfmePageId = fromPdfme.document.pageOrder[0];
    const rtPdfmeTable = Object.values(fromPdfme.editState.elementsByPage[rtPdfmePageId])[0] as IPdfTableElement;
    expect(rtPdfmeTable.type).toBe(PdfElementType.TABLE);
    expect(rtPdfmeTable.themeId).toBe('univerTealHeaderAccent');
    expect(rtPdfmeTable.themeOptions).toEqual(targetOpts);
    expect(rtPdfmeTable.headerStyle?.backgroundColor).toBe('#0F766E');

    // 2b) %PDF- binary export & importPdfBytesToUnit round-trip
    const pdfBytes = await exportPdfBytes(unit);
    expect(new TextDecoder('ascii').decode(pdfBytes.subarray(0, 5))).toBe('%PDF-');
    const parsedDoc = await PDFDocument.load(pdfBytes);
    expect(parsedDoc.getPageCount()).toBe(1);
    const streamStr = decodePageStreamLatin1(parsedDoc, 0);
    expect(streamStr.length).toBeGreaterThan(100);

    const importedUnit = await importPdfBytesToUnit(pdfBytes);
    const impPageId = importedUnit.document.pageOrder[0];
    const impTable = importedUnit.editState.elementsByPage[impPageId]['tbl-themed'] as IPdfTableElement;
    expect(impTable).toBeDefined();
    expect(impTable.type).toBe(PdfElementType.TABLE);
    expect(impTable.themeId).toBe('univerTealHeaderAccent');
    expect(impTable.themeOptions).toEqual(targetOpts);
    expect(impTable.rows).toHaveLength(3);
  });

  it('3. formats all 12 PdfListPresetId markers + checklist task states + startNumber + itemLevels identically in helper and %PDF- export & round-trips losslessly', async () => {
    expect(PDF_LIST_PRESET_SPECS).toHaveLength(12);

    const expected12Markers: Record<string, string> = {
      bulletDisc: '\u2022',
      bulletCircle: '\u25E6',
      bulletSquare: '\u25AA',
      bulletDash: '\u2013',
      bulletArrow: '\u25B8',
      bulletCheck: '\u2713',
      numberedDecimal: '1.',
      numberedDecimalParen: '1)',
      numberedUpperAlpha: 'A.',
      numberedLowerAlpha: 'a.',
      numberedUpperRoman: 'I.',
      numberedLowerRoman: 'i.',
    };

    for (const [presetId, expectedMarker] of Object.entries(expected12Markers)) {
      expect(formatPdfListItemMarker(presetId, 1)).toBe(expectedMarker);
    }

    // Checklist checked / unchecked markers
    expect(formatPdfListItemMarker(PdfListPresetId.CHECKLIST, 1, { checked: true })).toBe('[x]');
    expect(formatPdfListItemMarker(PdfListPresetId.CHECKLIST, 1, { checked: false })).toBe('[ ]');

    // Start number + nested itemLevels
    const romanRows = formatPdfListItemRows({
      items: ['Chapter IV', 'Sub-item A', 'Sub-item B', 'Chapter V'],
      listType: 'ordered',
      listPreset: PdfListPresetId.numberedUpperRoman,
      startNumber: 4,
      itemLevels: [0, 1, 1, 0],
    });
    expect(romanRows.map((r) => r.marker)).toEqual(['IV.', 'I.', 'II.', 'V.']);
    expect(romanRows.map((r) => r.level)).toEqual([0, 1, 1, 0]);
    expect(romanRows[1].formattedLine).toBe('   I. Sub-item A');

    // Author a unit containing all 12 presets + checklist, export %PDF-, and round-trip
    const unit = createDefaultPdfUnitData({ id: 'v16303-list-rt', name: '12 List Presets Doc' });
    const pageId = unit.document.pageOrder[0];
    const order: string[] = [];

    PDF_LIST_PRESET_SPECS.forEach((spec, i) => {
      const elId = `lst-${spec.id}`;
      const listEl: IPdfListElement = {
        id: elId,
        type: PdfElementType.LIST,
        name: spec.id,
        listType: spec.category,
        listPreset: spec.id,
        presetId: spec.id,
        startNumber: spec.category === 'ordered' ? 3 : 1,
        itemLevels: [0, 1],
        items: ['Alpha item', 'Nested beta item'],
        style: { fontSize: 10, color: '#1E293B' },
        transform: {
          left: i < 6 ? 36 : 300,
          top: 40 + (i % 6) * 110,
          width: 240,
          height: 90,
        },
      };
      unit.editState.elementsByPage[pageId][elId] = listEl;
      order.push(elId);
    });
    unit.editState.elementOrderByPage[pageId] = order;

    // 3a) pdfme round-trip preserves listPreset, startNumber, itemLevels, and items
    const pdfmeTpl = toPdfmeTemplate(unit);
    const rtFromPdfme = fromPdfmeTemplate(pdfmeTpl);
    const rtPageId = rtFromPdfme.document.pageOrder[0];
    const rtEls = Object.values(rtFromPdfme.editState.elementsByPage[rtPageId]) as IPdfListElement[];
    expect(rtEls).toHaveLength(12);
    const romanRt = rtEls.find((e) => e.listPreset === PdfListPresetId.numberedUpperRoman)!;
    expect(romanRt.type).toBe(PdfElementType.LIST);
    expect(romanRt.startNumber).toBe(3);
    expect(romanRt.itemLevels).toEqual([0, 1]);
    expect(romanRt.items).toEqual(['Alpha item', 'Nested beta item']);

    // 3b) %PDF- export (CID vector mode) + importPdfBytesToUnit native recovery
    const pdfBytes = await exportPdfBytes(unit, undefined, { cjkTextMode: 'cid-vector' });
    expect(new TextDecoder('ascii').decode(pdfBytes.subarray(0, 5))).toBe('%PDF-');
    const doc = await PDFDocument.load(pdfBytes);
    expect(doc.getPageCount()).toBe(1);
    const extractedSpans = await extractNativeTextSpansFromPdfBytes(pdfBytes, ['p0']);
    const joinedPdfText = (extractedSpans.p0 ?? []).map((s) => s.text).join('\n');
    expect(joinedPdfText).toContain('\u2022 Alpha item');
    expect(joinedPdfText).toContain('\u25E6 Alpha item');
    expect(joinedPdfText).toContain('\u25AA Alpha item');
    expect(joinedPdfText).toContain('\u2013 Alpha item');
    expect(joinedPdfText).toContain('\u25B8 Alpha item');
    expect(joinedPdfText).toContain('\u2713 Alpha item');
    expect(joinedPdfText).toContain('3. Alpha item');
    expect(joinedPdfText).toContain('3) Alpha item');
    expect(joinedPdfText).toContain('C. Alpha item');
    expect(joinedPdfText).toContain('c. Alpha item');
    expect(joinedPdfText).toContain('III. Alpha item');
    expect(joinedPdfText).toContain('iii. Alpha item');

    const imported = await importPdfBytesToUnit(pdfBytes);
    const impPageId = imported.document.pageOrder[0];
    const impRoman = imported.editState.elementsByPage[impPageId][
      'lst-numberedUpperRoman'
    ] as IPdfListElement;
    expect(impRoman).toBeDefined();
    expect(impRoman.type).toBe(PdfElementType.LIST);
    expect(impRoman.listPreset).toBe(PdfListPresetId.numberedUpperRoman);
    expect(impRoman.startNumber).toBe(3);
    expect(impRoman.itemLevels).toEqual([0, 1]);
  });
});
