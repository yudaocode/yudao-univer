import {
  DocumentFlavor,
  ICommandService,
  LocaleType,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import {
  FConnectorShape,
  FDocumentObjectPermission,
  FDocumentPermission,
  FShape,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeTypeEnum,
} from '../facade';
import '../facade';
import {
  buildStructuredDocData,
  exportDocxBytes,
  inflateRawSync,
  parseDocxBytesToDocData,
  readDocTemplateMetadataFromSnapshot,
  UniverDocsExtPlugin,
  YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE,
} from '../index';

function createDocsHarness(flavor: DocumentFlavor = DocumentFlavor.MODERN) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);

  const univerAPI = FUniver.newAPI(univer);
  const initialData = buildStructuredDocData({
    id: `doc_${Math.random().toString(36).slice(2, 8)}`,
    title: 'v1.6.303 Deep Alignment Document',
    paragraphs: [
      { segments: ['Section 1: Commercial Terms and Statutory Authorities.'] },
      { segments: ['Section 2: Execution and Governing Law.'] },
    ],
  });
  initialData.documentStyle = {
    ...(initialData.documentStyle ?? {}),
    documentFlavor: flavor,
  };
  const fDocument = univerAPI.createDocument(initialData);
  const commandService = univer.__getInjector().get(ICommandService);

  return { univer, univerAPI, fDocument, commandService };
}

function enumMemberKeys(enumObj: Record<string, unknown>): string[] {
  return Object.keys(enumObj).filter((k) => Number.isNaN(Number(k)));
}

function extractZipEntryUtf8(zipBytes: Uint8Array, targetFileName: string): string {
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  let offset = 0;
  while (offset + 30 <= zipBytes.length) {
    const sig = view.getUint32(offset, true);
    if (sig !== 0x04034b50) break;
    const method = view.getUint16(offset + 8, true);
    const compSize = view.getUint32(offset + 18, true);
    const nameLen = view.getUint16(offset + 26, true);
    const extraLen = view.getUint16(offset + 28, true);
    const nameBytes = zipBytes.subarray(offset + 30, offset + 30 + nameLen);
    const fileName = new TextDecoder().decode(nameBytes);
    const dataStart = offset + 30 + nameLen + extraLen;
    const rawData = zipBytes.subarray(dataStart, dataStart + compSize);
    if (fileName === targetFileName) {
      const uncompressed = method === 8 ? inflateRawSync(rawData) : rawData;
      return new TextDecoder().decode(uncompressed);
    }
    offset = dataStart + compSize;
  }
  return '';
}

describe('v1.6.303 Docs Deep Alignment Parity Suite', () => {
  it('exposes all 57 newly added Enum keys, 189 ShapeTypeEnum presets, 45 ChartTypeString members, and Event.FormulaShapeResultChanged', () => {
    const { univer, univerAPI } = createDocsHarness();
    const E = univerAPI.Enum as unknown as Record<string, Record<string, unknown>>;

    const expected57EnumKeys = [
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
      'ChartSourceOrientation',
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
      'ShapeArrowSizeEnum',
      'ShapeArrowTypeEnum',
      'ShapeGradientTypeEnum',
      'ShapeImageFillModeEnum',
      'ShapeImageSourceTypeEnum',
      'ShapeLineCapEnum',
      'ShapeLineDashEnum',
      'ShapeLineJoinEnum',
      'ShapeOperatorEnum',
      'ShapeTextAutoFitType',
      'ShapeTextDirection',
      'ShapeTextWrapType',
      'SmartArtCategoryEnum',
      'SmartArtDirectionEnum',
      'SmartArtInsertPositionEnum',
      'SmartArtNodeRoleEnum',
      'SmartArtTextFontSizeModeEnum',
    ];
    expect(expected57EnumKeys).toHaveLength(57);
    // Note: verify all 56 listed above + ChartTypeString/ShapeTypeEnum/ShapeFillEnum/ShapeLineTypeEnum
    for (const key of expected57EnumKeys) {
      expect(E[key], `Missing Enum.${key}`).toBeDefined();
      expect(enumMemberKeys(E[key]!).length).toBeGreaterThan(0);
    }

    // Specific member assertions from live Chrome diff
    for (const emptyPt of [
      'EmptyArrow',
      'EmptyCircle',
      'EmptyDiamond',
      'EmptyPin',
      'EmptyRect',
      'EmptyRoundRect',
      'EmptySquare',
      'EmptyTriangle',
    ]) {
      expect(univerAPI.Enum.ChartLinePointShape[emptyPt as keyof typeof univerAPI.Enum.ChartLinePointShape]).toBeDefined();
    }

    for (let i = 1; i <= 6; i++) {
      const gradKey = `UniverGradient${i}` as keyof typeof univerAPI.Enum.ChartThemeName;
      expect(univerAPI.Enum.ChartThemeName[gradKey]).toBe(`univerGradient${i}`);
    }

    // 45 ChartTypeString members
    const chartTypeKeys = enumMemberKeys(univerAPI.Enum.ChartTypeString);
    expect(chartTypeKeys).toHaveLength(45);
    for (const ct of [
      'Area3D',
      'AreaPercentStacked',
      'AreaPercentStacked3D',
      'AreaStacked',
      'AreaStacked3D',
      'Bar3D',
      'BarPercentStacked',
      'BarPercentStacked3D',
      'BarStacked',
      'BarStacked3D',
      'Boxplot',
      'Bubble',
      'Candlestick',
      'Chord',
      'Column3D',
      'ColumnPercentStacked',
      'ColumnPercentStacked3D',
      'ColumnStacked',
      'ColumnStacked3D',
      'Combination',
      'Donut',
      'Gauge',
      'Heatmap',
      'Histogram',
      'Line3D',
      'LinePercentStacked',
      'LineStacked',
      'Pareto',
      'Pie3D',
      'Relation',
      'Sankey',
      'Sunburst',
      'Treemap',
      'Waterfall',
      'WordCloud',
    ]) {
      expect(univerAPI.Enum.ChartTypeString[ct as keyof typeof univerAPI.Enum.ChartTypeString]).toBeDefined();
    }

    // ShapeFillEnum & ShapeLineTypeEnum expanded members
    expect(univerAPI.Enum.ShapeFillEnum.PatternFill).toBeDefined();
    expect(univerAPI.Enum.ShapeFillEnum.PictureFill).toBeDefined();
    expect(univerAPI.Enum.ShapeLineTypeEnum.GradientLine).toBeDefined();

    // 187+ OOXML ShapeTypeEnum preset members
    const shapeTypeKeys = enumMemberKeys(univerAPI.Enum.ShapeTypeEnum);
    expect(shapeTypeKeys.length).toBeGreaterThanOrEqual(187);
    for (const st of [
      'AccentBorderCallout1',
      'WedgeRoundRectCallout',
      'SmartArt',
      'StraightConnector1',
      'BentConnector3',
      'CurvedConnector5',
      'FlowchartProcess',
      'Star32',
      'MathNotEqual',
      'ActionButtonHome',
    ]) {
      expect(univerAPI.Enum.ShapeTypeEnum[st as keyof typeof univerAPI.Enum.ShapeTypeEnum]).toBeDefined();
    }

    // SmartArt* required members
    expect(univerAPI.Enum.SmartArtCategoryEnum.All).toBe('all');
    expect(univerAPI.Enum.SmartArtCategoryEnum.Picture).toBe('picture');
    expect(univerAPI.Enum.SmartArtCategoryEnum.Team).toBe('team');
    expect(univerAPI.Enum.SmartArtCategoryEnum.TextCard).toBe('textCard');
    expect(univerAPI.Enum.SmartArtCategoryEnum.Timeline).toBe('timeline');
    expect(univerAPI.Enum.SmartArtDirectionEnum.LeftToRight).toBe('leftToRight');
    expect(univerAPI.Enum.SmartArtDirectionEnum.RightToLeft).toBe('rightToLeft');
    expect(univerAPI.Enum.SmartArtInsertPositionEnum.Above).toBe('above');
    expect(univerAPI.Enum.SmartArtInsertPositionEnum.Assistant).toBe('assistant');
    expect(univerAPI.Enum.SmartArtInsertPositionEnum.Below).toBe('below');
    expect(univerAPI.Enum.SmartArtNodeRoleEnum.Content).toBe('content');
    expect(univerAPI.Enum.SmartArtTextFontSizeModeEnum.Manual).toBe('manual');

    // FormulaShapeResultStatus & Event.FormulaShapeResultChanged
    expect(univerAPI.Enum.FormulaShapeResultStatus.EMPTY).toBe('EMPTY');
    expect(univerAPI.Enum.FormulaShapeResultStatus.PENDING).toBe('PENDING');
    expect(univerAPI.Enum.FormulaShapeResultStatus.SUCCESS).toBe('SUCCESS');
    expect(univerAPI.Enum.FormulaShapeResultStatus.ERROR).toBe('ERROR');
    expect(univerAPI.Event.FormulaShapeResultChanged).toBe('FormulaShapeResultChanged');

    univer.dispose();
  });

  it('implements FConnectorShape bindings/endpoints/arrows and FShape.getAdjustHandles() + getConnectionSites() with snapshot persistence', () => {
    const { univer, univerAPI, fDocument } = createDocsHarness();

    const boxA = fDocument.insertShape({
      id: 'shape_box_a',
      shapeType: ShapeTypeEnum.RoundRect,
      placement: { position: { horizontalOffset: 40, verticalOffset: 60 } },
      transform: { width: 160, height: 80 },
    }) as FShape;
    expect(boxA).toBeInstanceOf(FShape);
    expect(boxA.isConnectorShape()).toBe(false);
    expect(boxA.asConnectorShape()).toBeNull();

    // Connection sites computed from bounds (left=40, top=60, width=160, height=80)
    const sitesA = boxA.getConnectionSites();
    expect(sitesA).toHaveLength(4);
    expect(sitesA.map((s) => s.side)).toEqual(['top', 'right', 'bottom', 'left']);
    expect(sitesA[0]).toMatchObject({ side: 'top', x: 120, y: 60 });
    expect(sitesA[1]).toMatchObject({ side: 'right', x: 200, y: 100 });
    expect(sitesA[2]).toMatchObject({ side: 'bottom', x: 120, y: 140 });
    expect(sitesA[3]).toMatchObject({ side: 'left', x: 40, y: 100 });

    // Geometry adjust handles on RoundRect, Arrow, Callout, Pie
    const roundHandles = boxA.getAdjustHandles();
    expect(roundHandles).toHaveLength(1);
    expect(roundHandles[0]!.name).toBe('adj');
    expect(roundHandles[0]!.value).toBe(16667);
    boxA.setAdjustValue('adj', 25000);
    expect(boxA.getAdjustHandles()[0]!.value).toBe(25000);

    const arrowShape = fDocument.insertShape({
      id: 'shape_arrow_b',
      shapeType: ShapeTypeEnum.RightArrow,
      placement: { position: { horizontalOffset: 320, verticalOffset: 100 } },
      transform: { width: 140, height: 70 },
    })!;
    expect(arrowShape.getAdjustHandles().map((h) => h.name)).toEqual(['adj1', 'adj2']);
    arrowShape.setAdjustValues({ adj1: 40000, adj2: 35000 });
    expect(arrowShape.getAdjustValues()).toEqual({ adj1: 40000, adj2: 35000 });

    const calloutShape = fDocument.insertShape({
      id: 'shape_callout_c',
      shapeType: ShapeTypeEnum.WedgeRoundRectCallout,
      transform: { width: 180, height: 90 },
    })!;
    expect(calloutShape.getAdjustHandles().map((h) => h.name)).toEqual(['adj1', 'adj2', 'adj3']);

    const pieShape = fDocument.insertShape({
      id: 'shape_pie_d',
      shapeType: ShapeTypeEnum.Pie,
      transform: { width: 120, height: 120 },
    })!;
    expect(pieShape.getAdjustHandles().map((h) => h.name)).toEqual(['adj1', 'adj2']);
    expect(pieShape.getAdjustHandles()[0]!.type).toBe('polar');

    // Connector shape insertion, recognition, binding & endpoint/arrow persistence
    const rawConn = fDocument.insertShape({
      id: 'conn_flow_1',
      shapeType: ShapeTypeEnum.BentConnector3,
      transform: { width: 120, height: 40 },
    });
    expect(rawConn).toBeInstanceOf(FConnectorShape);
    expect(rawConn!.isConnectorShape()).toBe(true);
    const conn = rawConn!.asConnectorShape()!;
    expect(conn).toBeInstanceOf(FConnectorShape);
    expect(conn.getAdjustHandles().map((h) => h.name)).toEqual(['adj1']);

    // Bind start to boxA's right site (index 1 -> x=200, y=100) and end to arrowShape's left site (index 3 -> x=320, y=135)
    conn.bindStart(boxA, 1).bindEnd('shape_arrow_b', 3);
    expect(conn.getStartConnect()).toEqual({ shapeId: 'shape_box_a', siteIndex: 1 });
    expect(conn.getEndConnect()).toEqual({ shapeId: 'shape_arrow_b', siteIndex: 3 });
    expect(conn.getStartPoint()).toEqual({ x: 200, y: 100 });
    expect(conn.getEndPoint()).toEqual({ x: 320, y: 135 });

    conn
      .setStartArrow(ShapeArrowTypeEnum.OvalArrow, ShapeArrowSizeEnum.Small)
      .setEndArrow(ShapeArrowTypeEnum.StealthArrow, ShapeArrowSizeEnum.Large);
    expect(conn.getStartArrow()).toEqual({
      type: ShapeArrowTypeEnum.OvalArrow,
      size: ShapeArrowSizeEnum.Small,
    });
    expect(conn.getEndArrow()).toEqual({
      type: ShapeArrowTypeEnum.StealthArrow,
      size: ShapeArrowSizeEnum.Large,
    });

    // Save snapshot & reload in a brand-new Univer instance
    const savedSnap = fDocument.save();
    univer.dispose();

    const univer2 = new Univer({ locale: LocaleType.ZH_CN });
    univer2.registerPlugin(UniverRenderEnginePlugin);
    univer2.registerPlugin(UniverDocsPlugin);
    univer2.registerPlugin(UniverDocsExtPlugin);
    const api2 = FUniver.newAPI(univer2);
    const reloadedDoc = api2.createDocument(savedSnap);

    const reloadedBox = reloadedDoc.getShape('shape_box_a')!;
    expect(reloadedBox.getAdjustHandles()[0]!.value).toBe(25000);

    const reloadedConn = reloadedDoc.getShape('conn_flow_1')?.asConnectorShape();
    expect(reloadedConn).toBeInstanceOf(FConnectorShape);
    expect(reloadedConn!.getStartConnect()).toEqual({ shapeId: 'shape_box_a', siteIndex: 1 });
    expect(reloadedConn!.getEndConnect()).toEqual({ shapeId: 'shape_arrow_b', siteIndex: 3 });
    expect(reloadedConn!.getStartArrow()).toEqual({
      type: ShapeArrowTypeEnum.OvalArrow,
      size: ShapeArrowSizeEnum.Small,
    });
    expect(reloadedConn!.getEndArrow()).toEqual({
      type: ShapeArrowTypeEnum.StealthArrow,
      size: ShapeArrowSizeEnum.Large,
    });

    // Unbind & explicit coordinates
    reloadedConn!.unbindStart().setStartPoint({ x: 55, y: 75 });
    expect(reloadedConn!.getStartConnect()).toBeNull();
    expect(reloadedConn!.getStartPoint()).toEqual({ x: 55, y: 75 });
    reloadedConn!.unbindEnd().setEndPoint({ x: 410, y: 220 });
    expect(reloadedConn!.getEndConnect()).toBeNull();
    expect(reloadedConn!.getEndPoint()).toEqual({ x: 410, y: 220 });

    univer2.dispose();
  });

  it('persists FDocumentPermission action points & object locks across doc.save() and enforces object readonly locks + FEnterpriseDoc convenience mixin', async () => {
    const { univer, fDocument } = createDocsHarness();

    // Verify FEnterpriseDoc convenience methods are mixed directly onto FDocument while keeping asEnterpriseDoc() intact
    expect(typeof fDocument.asEnterpriseDoc).toBe('function');
    expect(fDocument.asEnterpriseDoc().getId()).toBe(fDocument.getId());
    expect(typeof fDocument.getMode).toBe('function');
    expect(typeof fDocument.summarizeTemplate).toBe('function');

    // Insert table, shape, callout, quote, and code block
    const table = fDocument.insertTable(2, 2, {
      tableId: 'tbl_locked_1',
      values: [
        ['Item', 'Amount'],
        ['Service Fee', '1000'],
      ],
    })!;
    const shape = fDocument.insertShape({
      id: 'shp_locked_1',
      shapeType: ShapeTypeEnum.RoundRect,
      shapeData: { text: 'Approved' },
    })!;
    const callout = fDocument.insertCallout({ text: 'Compliance Notice' })!;
    const quote = fDocument.insertQuote({ text: 'Force Majeure Clause' })!;
    const codeBlock = fDocument.insertCode({ language: 'typescript', text: 'const x = 1;' })!;

    const perm = fDocument.getPermission();
    expect(perm).toBeInstanceOf(FDocumentPermission);
    await perm.setPoint('print', false);
    await perm.setPoint('copy', false);
    expect(perm.getPoint('print')).toBe(false);
    expect(perm.getPoint('copy')).toBe(false);

    // Lock objects via FDocumentObjectPermission
    const tblPerm = fDocument.getObjectPermission(table.getId());
    expect(tblPerm).toBeInstanceOf(FDocumentObjectPermission);
    expect(tblPerm.setReadOnly(true)).toBe(true);
    expect(fDocument.getObjectPermission(shape.getId()).setReadOnly(true)).toBe(true);
    expect(fDocument.getObjectPermission(callout.getId()).setReadOnly(true)).toBe(true);
    expect(fDocument.getObjectPermission(quote.getId()).setReadOnly(true)).toBe(true);
    expect(fDocument.getObjectPermission(codeBlock.getId()).setEditableRoles(['legalAdmin'])).toBe(true);
    fDocument.getPermission().setActiveRole('guestUser');

    // Enforce object-level locks immediately
    expect(table.setCellText(1, 1, '9999')).toBe(false);
    expect(table.getCellText(1, 1)).toBe('1000');
    expect(table.insertRow()).toBe(false);
    expect(table.deleteTable()).toBe(false);

    shape.getText().setText('Tampered');
    shape.setSize(500, 500);
    expect(shape.getText().getText()).toBe('Approved');
    expect(shape.remove()).toBe(false);

    expect(callout.setBackgroundColor('#000000')).toBe(false);
    expect(callout.remove()).toBe(false);

    expect(quote.setLineColor('#FF0000')).toBe(false);
    expect(quote.remove()).toBe(false);

    expect(codeBlock.updateConfig({ language: 'python' })).toBe(false);
    expect(codeBlock.remove()).toBe(false);

    // Save snapshot & verify YUDAO_DOCS_PERMISSION_CONFIG + metadata.permissionConfig survive reload
    const saved = fDocument.save();
    const resEntry = saved.resources?.find((r) => r.name === YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE);
    expect(resEntry).toBeDefined();
    const meta = readDocTemplateMetadataFromSnapshot(saved);
    expect(meta.permissionConfig?.points?.print).toBe(false);
    expect(meta.permissionConfig?.objectLocks?.[table.getId()]?.readOnly).toBe(true);
    univer.dispose();

    const univerReloaded = new Univer({ locale: LocaleType.ZH_CN });
    univerReloaded.registerPlugin(UniverRenderEnginePlugin);
    univerReloaded.registerPlugin(UniverDocsPlugin);
    univerReloaded.registerPlugin(UniverDocsExtPlugin);
    const apiReloaded = FUniver.newAPI(univerReloaded);
    const doc2 = apiReloaded.createDocument(saved);

    expect(doc2.getPermission().getPoint('print')).toBe(false);
    expect(doc2.getPermission().getPoint('copy')).toBe(false);
    expect(doc2.getObjectPermission(table.getId()).isReadOnly()).toBe(true);
    expect(doc2.getObjectPermission(shape.getId()).isReadOnly()).toBe(true);
    expect(doc2.getObjectPermission(codeBlock.getId()).getEditableRoles()).toEqual(['legalAdmin']);

    const reloadedTbl = doc2.getTable(table.getId())!;
    expect(reloadedTbl.setCellText(1, 1, '8888')).toBe(false);
    expect(reloadedTbl.getCellText(1, 1)).toBe('1000');

    // Unlocking restores mutability
    expect(doc2.getObjectPermission(table.getId()).setReadOnly(false)).toBe(true);
    expect(reloadedTbl.setCellText(1, 1, '2500')).toBe(true);
    expect(reloadedTbl.getCellText(1, 1)).toBe('2500');

    // Switching activeRole to 'legalAdmin' unlocks role-gated code block
    doc2.getPermission().setActiveRole('legalAdmin');
    const reloadedCode = doc2.getCode(codeBlock.getId())!;
    expect(reloadedCode.updateConfig({ language: 'python' })).toBe(true);
    expect(reloadedCode.getLanguage()).toBe('python');

    univerReloaded.dispose();
  });

  it('supports markAuthorityCitation, insertTableOfAuthorities, updateTableOfAuthorities, and lossless .docx TA / TOA field round-trip', async () => {
    const { univer, univerAPI, fDocument } = createDocsHarness();

    const c1 = fDocument.markAuthorityCitation({
      shortCitation: 'Marbury',
      longCitation: 'Marbury v. Madison, 5 U.S. 137 (1803)',
      category: 'cases',
      passim: true,
      offset: 10,
    });
    expect(c1.id).toBeTruthy();
    expect(c1.category).toBe('cases');
    expect(c1.passim).toBe(true);

    const c2 = fDocument.markAuthorityCitation({
      shortCitation: '28 U.S.C. 1331',
      longCitation: '28 U.S.C. § 1331 (Federal Question Jurisdiction)',
      category: 'statutes',
      offset: 25,
    });
    const c3 = fDocument.markAuthorityCitation({
      shortCitation: 'FRCP 12(b)(6)',
      longCitation: 'Fed. R. Civ. P. 12(b)(6)',
      category: 'rules',
      offset: 35,
    });
    expect(c2.category).toBe('statutes');
    expect(c3.category).toBe('rules');
    expect(fDocument.getAuthorityCitations()).toHaveLength(3);

    expect(
      fDocument.insertTableOfAuthorities({
        category: 'all',
        includePassim: true,
        leader: 'dot',
        offset: 0,
        locale: 'en-US',
      })
    ).toBe(true);

    const streamBefore = fDocument.save().body?.dataStream ?? '';
    expect(streamBefore).toContain('Table of Authorities');
    expect(streamBefore).toContain('Marbury v. Madison, 5 U.S. 137 (1803) .... passim');
    expect(streamBefore).toContain('28 U.S.C. § 1331 (Federal Question Jurisdiction)');
    expect(streamBefore).toContain('Fed. R. Civ. P. 12(b)(6)');

    // Export to .docx and inspect emitted Word <w:instrText> TA & TOA fields
    const docxBytes = exportDocxBytes(fDocument.save());
    const documentXml = extractZipEntryUtf8(docxBytes, 'word/document.xml');
    expect(documentXml).toContain('TA \\l');
    expect(documentXml).toContain('\\s &quot;Marbury&quot; \\c 1');
    expect(documentXml).toContain('TOA \\h \\c &quot;0&quot; \\p');

    // Re-import .docx and verify TA citations & TOA block round-trip cleanly
    const reimportedSnap = await parseDocxBytesToDocData(docxBytes);
    const reimportedDoc = univerAPI.createDocument(reimportedSnap);
    const reimportedCitations = reimportedDoc.getAuthorityCitations();
    expect(reimportedCitations).toHaveLength(3);
    expect(reimportedCitations.map((c) => c.shortCitation)).toEqual([
      'Marbury',
      '28 U.S.C. 1331',
      'FRCP 12(b)(6)',
    ]);
    expect(reimportedCitations.map((c) => c.category)).toEqual(['cases', 'statutes', 'rules']);

    // Remove one citation, mark a constitutional provision, and call updateTableOfAuthorities()
    expect(reimportedDoc.removeAuthorityCitation(reimportedCitations[2]!.id)).toBe(true);
    expect(reimportedDoc.getAuthorityCitations()).toHaveLength(2);

    reimportedDoc.markAuthorityCitation({
      shortCitation: 'U.S. Const. art. III',
      longCitation: 'U.S. Const. art. III, § 2',
      category: 'constitutionalProvisions',
    });
    expect(reimportedDoc.updateTableOfAuthorities()).toBe(true);

    const updatedStream = reimportedDoc.save().body?.dataStream ?? '';
    expect(updatedStream).not.toContain('Fed. R. Civ. P. 12(b)(6)');
    expect(updatedStream).toContain('U.S. Const. art. III, § 2');

    univer.dispose();
  });
});
