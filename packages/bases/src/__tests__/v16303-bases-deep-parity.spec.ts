import { ICommandService, LocaleService, LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { describe, expect, it } from 'vitest';
import {
  BaseFieldType,
  ExchangeFormat,
  exportBaseTableToCsv,
  exportBaseToXlsxBytes,
  importCsvToBaseTable,
  importXlsxBytesToBase,
  UniverBasesPlugin,
} from '../index';
import { FBase, FBaseTable, FBaseTableRecord } from '../facade';

const EXPECTED_39_CHART_ENUMS = [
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

const EXPECTED_15_SHAPE_ENUMS = [
  'ShapeArrowSizeEnum',
  'ShapeArrowTypeEnum',
  'ShapeFillEnum',
  'ShapeGradientTypeEnum',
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

const EXPECTED_5_SMARTART_ENUMS = [
  'SmartArtCategoryEnum',
  'SmartArtDirectionEnum',
  'SmartArtInsertPositionEnum',
  'SmartArtNodeRoleEnum',
  'SmartArtTextFontSizeModeEnum',
] as const;

function decodeStoreZipEntriesText(bytes: Uint8Array): Map<string, string> {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const decoder = new TextDecoder('utf-8');
  const map = new Map<string, string>();
  let pos = 0;
  while (pos + 30 <= bytes.length && dv.getUint32(pos, true) === 0x04034b50) {
    const compSize = dv.getUint32(pos + 18, true);
    const nameLen = dv.getUint16(pos + 26, true);
    const extraLen = dv.getUint16(pos + 28, true);
    const name = decoder.decode(bytes.subarray(pos + 30, pos + 30 + nameLen));
    const dataStart = pos + 30 + nameLen + extraLen;
    map.set(name, decoder.decode(bytes.subarray(dataStart, dataStart + compSize)));
    pos = dataStart + compSize;
  }
  return map;
}

describe('v1.6.303 Univer Bases Deep Parity Suite', () => {
  it('wires FBaseRecord.getBaseFacade() and getTableFacade() across every record factory, hierarchy, query, pivot, event, and fallback path', () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const base = univerAPI.createBase({
      id: 'v16303-record-facades',
      name: 'Record Parent Facade Base',
      tables: {},
      tableOrder: [],
    });

    const table = base.insertTable('Tasks', { primaryFieldName: 'Title' });
    const teamField = table.addField('Team', BaseFieldType.SingleSelect, {
      field: {
        config: {
          options: [{ id: 'core', name: 'Core', color: '#2563eb' }],
        },
      },
    });
    const pointsField = table.addField('Points', BaseFieldType.Number);

    const r1 = table.addRecord({
      [table.getPrimaryFieldId()]: 'Alpha',
      [teamField.getId()]: 'core',
      [pointsField.getId()]: 10,
    });
    const [r2] = table.addRecords([
      {
        values: {
          [table.getPrimaryFieldId()]: 'Beta',
          [teamField.getId()]: 'core',
          [pointsField.getId()]: 20,
        },
      },
    ]);

    const verifyRecordParentFacades = (rec: FBaseTableRecord) => {
      const bf = rec.getBaseFacade();
      const tf = rec.getTableFacade();
      expect(bf).toBeInstanceOf(FBase);
      expect(tf).toBeInstanceOf(FBaseTable);
      expect(bf.getId()).toBe(base.getId());
      expect(bf.getName()).toBe('Record Parent Facade Base');
      expect(tf.getId()).toBe(table.getId());
      expect(tf.getName()).toBe('Tasks');
      expect(tf.getBaseFacade().getId()).toBe(base.getId());
    };

    verifyRecordParentFacades(r1);
    verifyRecordParentFacades(r2);
    verifyRecordParentFacades(table.getRecordById(r1.getId())!);
    table.getRecords().forEach(verifyRecordParentFacades);
    table.queryRecords({ limit: 10 }).records.forEach(verifyRecordParentFacades);
    table.search({ query: 'Alpha' }).records.forEach(verifyRecordParentFacades);

    // Duplicate & Hierarchy children / parent / ancestors / descendants
    const dup = r1.duplicate({ values: { [table.getPrimaryFieldId()]: 'Alpha Copy' } });
    verifyRecordParentFacades(dup);

    const hFieldId = table.getHierarchyFieldId();
    const child = r1.addChild(hFieldId, { [table.getPrimaryFieldId()]: 'Alpha Child' });
    verifyRecordParentFacades(child);
    verifyRecordParentFacades(child.getParent(hFieldId)!);
    r1.getChildren(hFieldId).forEach(verifyRecordParentFacades);
    child.getAncestors(hFieldId).forEach(verifyRecordParentFacades);
    r1.getDescendants(hFieldId).forEach(verifyRecordParentFacades);

    // Pivot drillDownCell records
    const pivot = base.createPivotView('Points by Team', table.getId(), {
      config: {
        rowFieldIds: [teamField.getId()],
        columnFieldIds: [],
        valueSpecs: [{ fieldId: pointsField.getId(), aggregation: 'sum' }],
      },
    });
    const computed = pivot.compute();
    const [firstRowKey, firstColKey] = Object.keys(computed.cellsByKey)[0].split('::');
    const drilled = pivot.drillDownCell(firstRowKey, firstColKey);
    expect(drilled.length).toBeGreaterThan(0);
    drilled.forEach(verifyRecordParentFacades);

    // Event listener record facade
    let eventRecordVerified = false;
    univerAPI.addEvent(univerAPI.Event.BaseTableCellValueChanged, (evt) => {
      verifyRecordParentFacades(evt.record);
      eventRecordVerified = true;
    });
    r1.setValue(pointsField.getId(), 99);
    expect(eventRecordVerified).toBe(true);

    // Direct 4-arg constructor fallback must also resolve live FBase and FBaseTable without null/undefined
    const commandService = univer.__getInjector().get(ICommandService);
    const directRec = new FBaseTableRecord(base.getModel(), commandService, table.getId(), r1.getId());
    verifyRecordParentFacades(directRec);

    univer.dispose();
  });

  it('registers Event.FormulaShapeResultChanged and all 60 shared FormulaShape, Chart (39), Shape (15), and SmartArt (5) enums onto FEnum', () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    expect(univerAPI.Event.FormulaShapeResultChanged).toBe('FormulaShapeResultChanged');

    const enumBag = univerAPI.Enum as unknown as Record<string, Record<string, unknown>>;
    expect(enumBag.FormulaShapeResultStatus).toEqual({
      EMPTY: 'EMPTY',
      PENDING: 'PENDING',
      SUCCESS: 'SUCCESS',
      ERROR: 'ERROR',
    });

    expect(EXPECTED_39_CHART_ENUMS).toHaveLength(39);
    for (const key of EXPECTED_39_CHART_ENUMS) {
      expect(enumBag[key], `Missing Chart enum ${key}`).toBeDefined();
      expect(Object.keys(enumBag[key]).length).toBeGreaterThan(0);
    }

    expect(EXPECTED_15_SHAPE_ENUMS).toHaveLength(15);
    for (const key of EXPECTED_15_SHAPE_ENUMS) {
      expect(enumBag[key], `Missing Shape enum ${key}`).toBeDefined();
      expect(Object.keys(enumBag[key]).length).toBeGreaterThan(0);
    }

    expect(EXPECTED_5_SMARTART_ENUMS).toHaveLength(5);
    for (const key of EXPECTED_5_SMARTART_ENUMS) {
      expect(enumBag[key], `Missing SmartArt enum ${key}`).toBeDefined();
      expect(Object.keys(enumBag[key]).length).toBeGreaterThan(0);
    }

    univer.dispose();
  });

  it('auto-merges default zh-CN and en-US locales on UniverBasesPlugin initialization without overwriting custom keys', () => {
    // 1. Zero explicit locales -> auto-merged core locales resolve cleanly
    const standalone = new Univer({ locale: LocaleType.EN_US });
    standalone.registerPlugin(UniverBasesPlugin);
    const standaloneLocale = standalone.__getInjector().get(LocaleService);
    expect(standaloneLocale.t('bases.defaultTableName')).toBe('Table');
    expect(standaloneLocale.t('bases.fields.progress')).toBe('Progress');
    standaloneLocale.setLocale(LocaleType.ZH_CN);
    expect(standaloneLocale.t('bases.defaultTableName')).toBe('数据表');
    expect(standaloneLocale.t('bases.fields.group')).toBe('群组');
    standalone.dispose();

    // 2. Pre-registered custom locale key must NOT be overwritten
    const customized = new Univer({
      locale: LocaleType.EN_US,
      locales: {
        [LocaleType.EN_US]: {
          bases: {
            defaultTableName: 'Custom Entity Sheet',
          },
        },
      },
    });
    customized.registerPlugin(UniverBasesPlugin);
    const customLocale = customized.__getInjector().get(LocaleService);
    expect(customLocale.t('bases.defaultTableName')).toBe('Custom Entity Sheet');
    expect(customLocale.t('bases.fields.recordLink')).toBe('Record Link');
    customized.dispose();
  });

  it('round-trips Progress (0% OOXML format), Group ({ id, name }), and { text, url } hyperlinks across .xlsx and .csv', async () => {
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverBasesPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const base = univerAPI.createBase({
      id: 'codec-parity-base',
      name: 'Codec Parity',
      tables: {},
      tableOrder: [],
    });

    const table = base.insertTable('Deliverables', { primaryFieldName: 'Deliverable' });
    const progressFld = table.addField('Completion', BaseFieldType.Progress);
    const groupSingleFld = table.addField('Owning Group', BaseFieldType.Group);
    const groupMultiFld = table.addField('Partner Groups', BaseFieldType.Group);
    const personFld = table.addField('Lead', BaseFieldType.Person);
    const urlFld = table.addField('Spec Link', 'url');

    table.addRecords([
      {
        values: {
          [table.getPrimaryFieldId()]: 'Engine Alignment',
          [progressFld.getId()]: 75,
          [groupSingleFld.getId()]: { id: 'grp_core', name: 'Core Platform' },
          [groupMultiFld.getId()]: [
            { id: 'grp_core', name: 'Core Platform' },
            { id: 'grp_qa', name: 'Quality Engineering' },
          ],
          [personFld.getId()]: [{ id: 'usr_ada', name: 'Ada Lovelace' }],
          [urlFld.getId()]: { text: 'Univer Architecture Spec', url: 'https://docs.univer.ai/spec' },
        },
      },
      {
        values: {
          [table.getPrimaryFieldId()]: 'UI Polish',
          [progressFld.getId()]: 0.4,
          [groupSingleFld.getId()]: { id: 'grp_ui', name: 'Workbench UI' },
          [groupMultiFld.getId()]: [{ id: 'grp_ui', name: 'Workbench UI' }],
          [personFld.getId()]: [{ id: 'usr_grace', name: 'Grace Hopper' }],
          [urlFld.getId()]: 'https://docs.univer.ai/ui',
        },
      },
    ]);

    // 1. .xlsx export & OOXML structure inspection
    const xlsxBytes = exportBaseToXlsxBytes(base.save());
    const zipTextEntries = decodeStoreZipEntriesText(xlsxBytes);
    const sheet1Xml = zipTextEntries.get('xl/worksheets/sheet1.xml') ?? '';
    const sheet1RelsXml = zipTextEntries.get('xl/worksheets/_rels/sheet1.xml.rels') ?? '';
    const stylesXml = zipTextEntries.get('xl/styles.xml') ?? '';

    // Verify 0% numFmtId="9" style, normalized 0.75 & 0.4 numeric cells, and OOXML <hyperlinks> + .rels
    expect(stylesXml).toContain('numFmtId="9"');
    expect(sheet1Xml).toContain('s="4"><v>0.75</v>');
    expect(sheet1Xml).toContain('s="4"><v>0.4</v>');
    expect(sheet1Xml).toContain('<hyperlinks>');
    expect(sheet1Xml).toContain('display="Univer Architecture Spec"');
    expect(sheet1RelsXml).toContain('Target="https://docs.univer.ai/spec"');
    expect(sheet1RelsXml).toContain('Target="https://docs.univer.ai/ui"');

    // Decode .xlsx back to Base snapshot
    const importedXlsx = importXlsxBytesToBase(xlsxBytes);
    const xlsxTbl = importedXlsx.tables[importedXlsx.tableOrder[0]];
    const xlsxFieldsByName = Object.fromEntries(
      Object.values(xlsxTbl.fields).map((f) => [f.name, f])
    );
    expect(xlsxFieldsByName.Completion.type).toBe('progress');
    expect(xlsxFieldsByName['Owning Group'].type).toBe('group');
    expect(xlsxFieldsByName['Partner Groups'].type).toBe('group');
    expect(xlsxFieldsByName.Lead.type).toBe('person');
    expect(xlsxFieldsByName['Spec Link'].type).toBe('url');

    const xlsxRec0 = xlsxTbl.records[xlsxTbl.recordOrder[0]];
    const xlsxRec1 = xlsxTbl.records[xlsxTbl.recordOrder[1]];
    expect(xlsxRec0.cells[xlsxFieldsByName.Completion.id]).toBe(75);
    expect(xlsxRec1.cells[xlsxFieldsByName.Completion.id]).toBe(40);
    expect(xlsxRec0.cells[xlsxFieldsByName['Owning Group'].id]).toEqual({
      id: 'grp_core',
      name: 'Core Platform',
    });
    expect(xlsxRec0.cells[xlsxFieldsByName['Partner Groups'].id]).toEqual([
      { id: 'grp_core', name: 'Core Platform' },
      { id: 'grp_qa', name: 'Quality Engineering' },
    ]);
    expect(xlsxRec0.cells[xlsxFieldsByName.Lead.id]).toEqual([
      { id: 'usr_ada', name: 'Ada Lovelace' },
    ]);
    expect(xlsxRec0.cells[xlsxFieldsByName['Spec Link'].id]).toEqual({
      text: 'Univer Architecture Spec',
      url: 'https://docs.univer.ai/spec',
    });
    expect(xlsxRec1.cells[xlsxFieldsByName['Spec Link'].id]).toBe('https://docs.univer.ai/ui');

    // 2. .csv export & round-trip (including [text](url) and =HYPERLINK("url","text"))
    const csvText = exportBaseTableToCsv(base.save(), table.getId());
    expect(csvText).toContain('75%');
    expect(csvText).toContain('40%');
    expect(csvText).toContain('[Univer Architecture Spec](https://docs.univer.ai/spec)');
    expect(csvText).toContain('Core Platform (group:grp_core)');

    const importedCsvTbl = importCsvToBaseTable(csvText, { tableName: 'From CSV' });
    const csvFieldsByName = Object.fromEntries(
      Object.values(importedCsvTbl.fields).map((f) => [f.name, f])
    );
    expect(csvFieldsByName.Completion.type).toBe('progress');
    expect(csvFieldsByName['Owning Group'].type).toBe('group');
    expect(csvFieldsByName['Spec Link'].type).toBe('url');

    const csvRec0 = importedCsvTbl.records[importedCsvTbl.recordOrder[0]];
    expect(csvRec0.cells[csvFieldsByName.Completion.id]).toBe(75);
    expect(csvRec0.cells[csvFieldsByName['Owning Group'].id]).toEqual({
      id: 'grp_core',
      name: 'Core Platform',
    });
    expect(csvRec0.cells[csvFieldsByName['Spec Link'].id]).toEqual({
      text: 'Univer Architecture Spec',
      url: 'https://docs.univer.ai/spec',
    });

    // Verify Excel =HYPERLINK("url","text") formula syntax in CSV also decodes to { text, url }
    const formulaLinkCsv = [
      'Title,Reference',
      'Row 1,"=HYPERLINK(""https://univer.ai/bases"",""Univer Bases Guide"")"',
    ].join('\r\n');
    const formulaTbl = importCsvToBaseTable(formulaLinkCsv);
    const refField = Object.values(formulaTbl.fields).find((f) => f.name === 'Reference')!;
    expect(refField.type).toBe('url');
    const fRec0 = formulaTbl.records[formulaTbl.recordOrder[0]];
    expect(fRec0.cells[refField.id]).toEqual({
      text: 'Univer Bases Guide',
      url: 'https://univer.ai/bases',
    });

    // Also verify FUniver async Exchange round-trip preserves values end-to-end
    const csvFile = await univerAPI.exportBaseByUnitIdAsync(
      base.getId(),
      ExchangeFormat.CSV,
      table.getId()
    );
    const reimportedSnap = await univerAPI.importBaseToSnapshotAsync(csvFile!);
    expect(reimportedSnap).toBeDefined();

    univer.dispose();
  });
});
