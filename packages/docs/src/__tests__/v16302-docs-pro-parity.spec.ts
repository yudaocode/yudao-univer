import {
  DocumentFlavor,
  ICommandService,
  LocaleType,
  TableAlignmentType,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import {
  DocsColumnUnsupportedDocumentFlavorError,
  ExchangeDocType,
} from '../facade';
import '../facade';
import {
  buildStructuredDocData,
  type CitationStyle,
  DeleteRepeatingSdtItemCommand,
  DeleteTableOfContentsCommand,
  DOC_CITATION_STYLES,
  DocsTableSetTableAlignCommand,
  DuplicateRepeatingSdtItemCommand,
  exportDocHtmlString,
  findSdtAtOffset,
  findTableOfContentsAtOffset,
  formatBibliographyEntry,
  formatCitationMarker,
  generateDocTableOfAuthorities,
  type IDocCitationSource,
  InsertDocRepeatingSectionCommand,
  InsertSdtCommand,
  InsertTableOfContentsCommand,
  isSdtContentLocked,
  isSdtWrapperLocked,
  RemoveSdtCommand,
  UniverDocsCalloutPlugin,
  UniverDocsChartPlugin,
  UniverDocsCodePlugin,
  UniverDocsColumnPlugin,
  UniverDocsExchangeClientPlugin,
  UniverDocsExtPlugin,
  UniverDocsFormulaPlugin,
  UniverDocsLatexPlugin,
  UniverDocsListPlugin,
  UniverDocsQuotePlugin,
  UniverDocsReferencePlugin,
  UniverDocsSdtPlugin,
  UniverDocsShapePlugin,
  UniverDocsTablePlugin,
  UniverDocsTocPlugin,
  UpdateSdtPropertiesCommand,
  UpdateSdtValueCommand,
  UpdateTableOfContentsCommand,
} from '../index';

function createDocsTestHarness(flavor: DocumentFlavor = DocumentFlavor.TRADITIONAL) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);

  const univerAPI = FUniver.newAPI(univer);
  const initialData = buildStructuredDocData({
    id: `doc_${Math.random().toString(36).slice(2, 8)}`,
    title: 'Pro Parity Spec Document',
    paragraphs: [{ segments: ['Initial paragraph'] }],
  });
  initialData.documentStyle = {
    ...(initialData.documentStyle ?? {}),
    documentFlavor: flavor,
  };
  const fDocument = univerAPI.createDocument(initialData);
  const commandService = univer.__getInjector().get(ICommandService);

  return { univer, univerAPI, fDocument, commandService };
}

describe('Docs & Docs-UI Pro 1.6.3 Clean-Room Parity Suite', () => {
  it('exposes all 14 Pro Docs enums on univerAPI.Enum', () => {
    const { univer, univerAPI } = createDocsTestHarness();
    const E = univerAPI.Enum;

    expect(E.DocsChartInsertAnchorKind.BodyOffset).toBe('bodyOffset');
    expect(E.DocsChartLayoutType.WRAP_SQUARE).toBeDefined();
    expect(E.DocsColumnPositionEnum.LEFT).toBe('left');
    expect(E.DocsColumnPositionEnum.RIGHT).toBe('right');
    expect(E.DocsListSelectionMode.Item).toBe('item');
    expect(E.DocsListSelectionMode.Level).toBe('level');
    expect(E.DocsListSelectionMode.List).toBe('list');
    expect(E.ListGlyphType.UPPER_LETTER).toBeDefined();
    expect(E.DocShapeAnchorPosition.PARAGRAPH_END).toBe('paragraphEnd');
    expect(E.DashStyleType.DASH).toBeDefined();
    expect(E.DashStyleType.DASHED).toBeDefined();
    expect(E.DocsTableBorderPreset.All).toBe('all');
    expect(E.DocsTableBorderPreset.Outer).toBe('outer');
    expect(E.DocsTableColumnInsertPosition.Left).toBe('left');
    expect(E.DocsTableColumnType.Date).toBe('date');
    expect(E.DocsTableInsertTablePosition.Offset).toBe('offset');
    expect(E.DocsTableRowInsertPosition.Below).toBe('below');
    expect(E.DocsTableSelectionKind.Cell).toBe('cell');
    expect(E.DocsTableSortDirection.Asc).toBe('asc');

    univer.dispose();
  });

  it('supports Callout, Quote, and Code blocks directly on official FDocument', () => {
    const { univer, univerAPI, fDocument } = createDocsTestHarness();

    // 1. Callouts (paragraph overload + options overload)
    const calloutPara = fDocument.appendParagraph('Important launch notice');
    const callout = fDocument.insertCallout(calloutPara, {
      config: { icon: '!', borderRadius: 10 },
    });
    expect(callout).not.toBeNull();
    expect(callout!.getText()).toContain('Important launch notice');
    expect(callout!.getConfig().icon).toBe('!');
    expect(callout!.getConfig().borderRadius).toBe(10);

    expect(callout!.setBackgroundColor('#FFF4E5')).toBe(true);
    expect(callout!.setBorder({ color: '#E6A23C', width: 2, style: univerAPI.Enum.DashStyleType.DASH })).toBe(true);
    expect(callout!.setTextColor('#5C3B00')).toBe(true);
    expect(callout!.setIcon('INFO')).toBe(true);
    expect(callout!.setIconVisible(false)).toBe(true);
    expect(callout!.getStyle().backgroundColor).toBe('#FFF4E5');
    expect(callout!.getStyle().border.color).toBe('#E6A23C');
    expect(callout!.getStyle().textColor).toBe('#5C3B00');
    expect(callout!.resetTextColor()).toBe(true);
    expect(callout!.describe()?.blockId).toBe(callout!.getId());

    const range = callout!.getRange()!;
    expect(fDocument.getCallout(callout!.getId())?.getId()).toBe(callout!.getId());
    expect(fDocument.getCalloutAt(range.startOffset)?.getId()).toBe(callout!.getId());
    expect(fDocument.findCalloutByText('Important launch')?.getId()).toBe(callout!.getId());
    expect(fDocument.findCallouts({ blockId: callout!.getId() })).toHaveLength(1);
    expect(callout!.unwrap()).toBe(true);
    expect(fDocument.getCallouts()).toHaveLength(0);

    const callout2 = fDocument.insertCallout({ text: 'Temporary callout' });
    expect(callout2).not.toBeNull();
    expect(callout2!.remove()).toBe(true);
    expect(fDocument.getCallouts()).toHaveLength(0);

    // 2. Quotes
    const quotePara = fDocument.appendParagraph('Decision: ship clean-room parity.');
    const quote = fDocument.insertQuote(quotePara);
    expect(quote).not.toBeNull();
    expect(quote!.getText()).toContain('Decision: ship clean-room parity.');
    expect(quote!.setStyle({ lineColor: '#5B5FC7', textColor: '#242424' })).toBe(true);
    expect(quote!.getStyle().lineColor).toBe('#5B5FC7');
    expect(quote!.setLineColor('#1D4ED8')).toBe(true);
    expect(quote!.setTextColor('#111827')).toBe(true);
    expect(quote!.describe()?.style.lineColor).toBe('#1D4ED8');
    expect(fDocument.findQuoteByText('Decision')?.getId()).toBe(quote!.getId());
    expect(fDocument.getQuoteAt(quote!.getRange()!.startOffset)?.getId()).toBe(quote!.getId());
    expect(quote!.unwrap()).toBe(true);
    expect(fDocument.getQuotes()).toHaveLength(0);

    // 3. Code blocks + exitCode + cancelEmptyCodeParagraph
    const codePara = fDocument.appendParagraph('function add(a: number, b: number) { return a + b; }');
    const code = fDocument.insertCode(codePara, {
      config: { language: 'typescript', lineNumbers: true, tabSize: 4 },
    });
    expect(code).not.toBeNull();
    expect(code!.getText()).toContain('function add');
    expect(code!.getCode()).toContain('function add');
    expect(code!.getConfig().language).toBe('typescript');
    expect(code!.updateConfig({ config: { language: 'javascript', wrap: true } })).toBe(true);
    expect(code!.getConfig().language).toBe('javascript');
    expect(code!.getConfig().wrap).toBe(true);
    expect(fDocument.findCodeByText('function add')?.getId()).toBe(code!.getId());
    expect(fDocument.getCodeAt(code!.getRange()!.startOffset)?.getId()).toBe(code!.getId());
    expect(fDocument.exitCode()).toBe(true);
    expect(code!.remove()).toBe(true);

    const emptyPara = fDocument.appendParagraph('');
    const emptyCode = fDocument.insertCode(emptyPara);
    expect(emptyCode).not.toBeNull();
    fDocument.setSelection(emptyCode!.getRange()!.startOffset + 1, emptyCode!.getRange()!.startOffset + 1);
    expect(fDocument.cancelEmptyCodeParagraph()).toBe(true);
    expect(fDocument.getCodes()).toHaveLength(0);

    univer.dispose();
  });

  it('supports modern ColumnGroups, FDocumentColumn (13 methods), and rejects Traditional docs with DocsColumnUnsupportedDocumentFlavorError', () => {
    // Traditional doc should throw DocsColumnUnsupportedDocumentFlavorError
    const trad = createDocsTestHarness(DocumentFlavor.TRADITIONAL);
    expect(() => trad.fDocument.insertColumnGroup(2)).toThrow(
      DocsColumnUnsupportedDocumentFlavorError
    );
    expect(trad.fDocument.getColumnGroups()).toEqual([]);
    trad.univer.dispose();

    // Modern doc supports full ColumnGroup + FDocumentColumn lifecycle
    const { univer, univerAPI, fDocument } = createDocsTestHarness(DocumentFlavor.MODERN);
    const group = fDocument.insertColumnGroup(3, {
      gap: 18,
      widthRatios: [1.2, 1, 0.8],
    });
    expect(group).not.toBeNull();
    expect(group!.getColumnCount()).toBe(3);
    expect(group!.getWidthRatios()).toEqual([1.2, 1, 0.8]);
    expect(group!.getConfig()?.gap).toEqual({ v: 18, u: 0 });
    expect(group!.describe().gap).toBe(18);

    const col0 = group!.getColumn(0)!;
    expect(col0.getIndex()).toBe(0);
    expect(col0.getColumnGroupId()).toBe(group!.getId());
    expect(col0.setText('Launch plan\nOwner: Core Team')).toBe(true);
    expect(col0.getText()).toBe('Launch plan\nOwner: Core Team');
    expect(col0.getParagraphs()).toHaveLength(2);
    expect(col0.setTextStyle({ bl: 1, fs: 11 })).toBe(true);
    expect(col0.getTextRange()?.getText()).toContain('Launch plan');

    const prepended = col0.insertParagraph(0, 'Executive Summary');
    expect(prepended.getText()).toBe('Executive Summary');
    const appended = col0.appendParagraph('Milestone Q4');
    expect(appended.getText()).toBe('Milestone Q4');
    expect(col0.getParagraphs()).toHaveLength(4);

    // Insert table inside column 2 via `getInsertOffset()`
    const col2 = group!.getColumn(2)!;
    const col2InsertOff = col2.getInsertOffset();
    expect(col2InsertOff).not.toBeNull();
    const nestedTable = fDocument.insertTableFromData(
      [
        ['Metric', 'Target'],
        ['Latency', '<10ms'],
      ],
      { offset: col2InsertOff! }
    );
    expect(nestedTable).not.toBeNull();

    // Add & delete column
    const addedCol = group!.addColumn(
      col2.getId(),
      univerAPI.Enum.DocsColumnPositionEnum.LEFT,
      'col-custom'
    );
    expect(addedCol?.getId()).toBe('col-custom');
    expect(group!.getColumnCount()).toBe(4);
    expect(group!.setWidthRatios([1, 1, 1, 1])).toBe(true);
    expect(group!.deleteColumn('col-custom')).toBe(true);
    expect(group!.getColumnCount()).toBe(3);

    expect(fDocument.findColumnGroupByText('Executive Summary')?.getId()).toBe(group!.getId());
    expect(fDocument.getColumnGroupAt(group!.getRange()!.startOffset)?.getId()).toBe(group!.getId());
    expect(group!.describe().columns).toHaveLength(3);
    expect(fDocument.deleteColumnGroup(group!.getId())).toBe(true);
    expect(fDocument.getColumnGroups()).toHaveLength(0);

    univer.dispose();
  });

  it('supports FDocumentList (13 methods) and FDocumentListItem (14 methods) across main body and headers', () => {
    const { univer, univerAPI, fDocument } = createDocsTestHarness(DocumentFlavor.TRADITIONAL);

    const p1 = fDocument.appendParagraph('Ship API');
    const p2 = fDocument.appendParagraph('Write Docs');
    const list = fDocument.setOrderedList(p1, { listId: 'roadmap-list' });
    expect(list).not.toBeNull();
    fDocument.insertList(p2, {
      listId: 'roadmap-list',
      listType: univerAPI.Enum.PresetListType.ORDER_LIST,
    });

    expect(list!.getId()).toBe('roadmap-list');
    expect(list!.getSegmentId()).toBe('');
    expect(list!.getItems()).toHaveLength(2);
    expect(list!.hasOrderedItems()).toBe(true);
    expect(list!.hasUnorderedItems()).toBe(false);
    expect(list!.isMixed()).toBe(false);
    expect(list!.setGlyphType(univerAPI.Enum.ListGlyphType.UPPER_LETTER)).toBe(true);
    expect(list!.setPrefixSuffix('Step ', ':')).toBe(true);
    expect(list!.setStartNumber(3)).toBe(true);
    expect(list!.demote()).toBe(true);
    expect(list!.promote()).toBe(true);

    const item = fDocument.findListItemByText('Ship API')!;
    expect(item).not.toBeNull();
    expect(item.getText()).toBe('Ship API');
    expect(item.isOrdered()).toBe(true);
    expect(item.isUnordered()).toBe(false);
    expect(item.describe()?.marker).toContain('Step C:');
    expect(fDocument.getListItem(item.getParagraphStartIndex())?.getText()).toBe('Ship API');
    expect(fDocument.getListItemAt(item.describe()!.startOffset)?.getText()).toBe('Ship API');
    expect(item.select(univerAPI.Enum.DocsListSelectionMode.Item)).toBe(true);

    // Item-scoped bullet override -> mixed list!
    const item2 = fDocument.findListItemByText('Write Docs')!;
    expect(
      item2.setGlyphSymbol('*', { mode: univerAPI.Enum.DocsListSelectionMode.Item })
    ).toBe(true);
    expect(item2.isUnordered()).toBe(true);
    expect(list!.isMixed()).toBe(true);

    // Header segment list
    const headerSegId = fDocument.ensurePageHeader();
    const hp = fDocument.appendParagraph('Header Checklist', headerSegId);
    const hList = fDocument.setBullet(hp);
    expect(hList?.getSegmentId()).toBe(headerSegId);
    expect(fDocument.getLists(headerSegId)).toHaveLength(1);
    expect(fDocument.describeListItems(headerSegId)).toHaveLength(1);

    univer.dispose();
  });

  it('supports enhanced FDocumentTable, FDocumentTableCell, and DocsTableSetTableAlignCommand', () => {
    const { univer, univerAPI, fDocument, commandService } = createDocsTestHarness(
      DocumentFlavor.TRADITIONAL
    );

    const table = fDocument.insertTableFromData(
      [
        ['Owner', 'Score', 'Status'],
        ['Bob', '85', 'Ready'],
        ['Alice', '95', 'Active'],
      ],
      { headerRowCount: 1 }
    );
    expect(table).not.toBeNull();
    expect(table!.getRowCount()).toBe(3);
    expect(table!.getColumnCount()).toBe(3);
    expect(table!.getHeaderRowCount()).toBe(1);

    // Row/column mutations
    expect(table!.appendRow()).toBe(true);
    expect(table!.getRowCount()).toBe(4);
    expect(table!.deleteRows(3, 1)).toBe(true);
    expect(table!.insertRowsAfter(2, 2)).toBe(true);
    expect(table!.getRowCount()).toBe(5);
    expect(table!.deleteRows(3, 2)).toBe(true);

    expect(table!.appendColumn()).toBe(true);
    expect(table!.getColumnCount()).toBe(4);
    expect(table!.deleteColumns(3, 1)).toBe(true);

    // Cell operations & margins
    const cell = table!.getCell(1, 2);
    expect(cell.getRowIndex()).toBe(1);
    expect(cell.getColumnIndex()).toBe(2);
    expect(cell.getTable().getId()).toBe(table!.getId());
    expect(cell.getText()).toBe('Ready');
    expect(cell.setText('Shipped')).toBe(true);
    expect(table!.getCellText(1, 2)).toBe('Shipped');
    expect(cell.setBackgroundColor('#E8F1FF')).toBe(true);
    expect(
      cell.setBorder({
        preset: univerAPI.Enum.DocsTableBorderPreset.Outer,
        color: '#2563EB',
        width: 2,
      })
    ).toBe(true);

    expect(cell.getMarginOverride()).toBeNull();
    expect(
      cell.setMargin({
        top: { v: 10 },
        bottom: { v: 10 },
        start: { v: 12 },
        end: { v: 12 },
      })
    ).toBe(true);
    expect(cell.getMarginOverride()?.top?.v).toBe(10);
    expect(cell.clearMarginOverride()).toBe(true);
    expect(cell.getMarginOverride()).toBeNull();

    // Sort, move rows/cols, merge/unmerge, title row, selection, and table align command
    expect(table!.sortByColumn(1, univerAPI.Enum.DocsTableSortDirection.Desc)).toBe(true);
    expect(table!.getCellText(1, 0)).toBe('Alice');
    expect(table!.moveRow(2, 1, univerAPI.Enum.DocsTableRowInsertPosition.Above)).toBe(true);
    expect(table!.getCellText(1, 0)).toBe('Bob');
    expect(table!.moveColumn(0, 2, univerAPI.Enum.DocsTableColumnInsertPosition.Right)).toBe(true);
    expect(table!.getCellText(0, 2)).toBe('Owner');

    expect(table!.setColumnWidth(0, 140)).toBe(true);
    expect(table!.setRowHeight(1, 32)).toBe(true);
    expect(table!.getRowHeight(1)?.val.v).toBe(32);
    expect(table!.distributeColumns()).toBe(true);
    expect(table!.distributeRows()).toBe(true);
    expect(table!.setColumnType(0, { type: univerAPI.Enum.DocsTableColumnType.Number })).toBe(true);
    expect(table!.getMetadata()?.columnTypes[0]?.type).toBe('number');

    expect(table!.insertTitleRow()).toBe(true);
    expect(table!.hasTitleRow()).toBe(true);
    expect(table!.setCellText(0, 0, 'Team Scorecard')).toBe(true);
    expect(fDocument.findTables({ titleText: 'Team Scorecard' })).toHaveLength(1);

    expect(table!.selectCell(1, 0)).toBe(true);
    expect(fDocument.getTableAtSelection()?.getId()).toBe(table!.getId());

    expect(
      commandService.syncExecuteCommand(DocsTableSetTableAlignCommand.id, {
        unitId: fDocument.getId(),
        tableId: table!.getId(),
        align: TableAlignmentType.CENTER,
      })
    ).toBe(true);
    expect(table!.getSource()?.align).toBe(TableAlignmentType.CENTER);

    expect(fDocument.deleteTable(table!.getId())).toBe(true);
    expect(fDocument.getTables()).toHaveLength(0);

    univer.dispose();
  });

  it('supports Doc Formulas and LaTeX on FDocument, FDocumentParagraph, and FDocumentTextRange', () => {
    const { univer, fDocument } = createDocsTestHarness();

    const p = fDocument.appendParagraph('Revenue: PLACEHOLDER USD');
    const placeholderRange = p.findText('PLACEHOLDER')!;
    const formula = placeholderRange.replaceWithFormula('=250*4', {
      numberFormat: { pattern: '$#,##0.00' },
    });
    expect(formula).not.toBeNull();
    expect(formula!.getFormula()).toBe('=250*4');
    expect(formula!.getResult()?.displayText).toBe('$1,000.00');
    expect(formula!.describe()?.result.displayText).toBe('$1,000.00');

    const appendedFormula = p.appendFormula('=10+5');
    expect(appendedFormula?.getResult()?.displayText).toBe('15');
    expect(fDocument.getFormulas()).toHaveLength(2);
    expect(fDocument.getFormulaAt(formula!.getRange()!.startOffset)?.getId()).toBe(formula!.getId());

    const exportedProjection = fDocument.saveFormulaDisplayTextSnapshot();
    expect(exportedProjection.body?.dataStream).toContain('$1,000.00');
    expect(exportedProjection.body?.dataStream).not.toContain('\uFFFC');
    // Live document still retains its formulas
    expect(fDocument.getFormulas()).toHaveLength(2);
    expect(appendedFormula!.convertToText()).toBe(true);
    expect(fDocument.getFormulas()).toHaveLength(1);

    // LaTeX on FDocumentParagraph & FDocumentTextRange
    const mathPara = fDocument.appendParagraph('Law: LTX_SLOT');
    const ltxSlot = mathPara.findText('LTX_SLOT')!;
    const ltx = ltxSlot.replaceWithLatex('E = mc^2');
    expect(ltx).not.toBeNull();
    expect(ltx!.getLatex()).toBe('E = mc^2');
    expect(ltx!.getConfig().kind).toBe('inline');
    expect(ltx!.update({ latex: '\\frac{a}{b}', kind: 'display' })).toBe(true);
    expect(ltx!.getConfig().kind).toBe('display');
    expect(fDocument.findLatexFormulaByText('\\frac{a}{b}')?.getId()).toBe(ltx!.getId());

    const prependedLtx = mathPara.prependLatex('\\alpha + \\beta');
    expect(prependedLtx).not.toBeNull();
    expect(fDocument.getLatexFormulas().length).toBeGreaterThanOrEqual(2);
    expect(prependedLtx!.replaceWithText('alpha+beta')).toBe(true);

    univer.dispose();
  });

  it('supports Footnotes & Endnotes with live segment editing and exporter synchronization', () => {
    const { univer, fDocument } = createDocsTestHarness(DocumentFlavor.TRADITIONAL);

    fDocument.appendParagraph('Citation target sentence.');
    const fnId = fDocument.insertFootnote(8, {
      body: {
        dataStream: 'Primary archival source\r\n',
        paragraphs: [{ startIndex: 23, paragraphId: 'fn_para_1' }],
      },
    });
    expect(fnId).toBeTruthy();
    expect(fDocument.getFootnotes()).toHaveLength(1);

    // `getParagraphs(noteId)` resolves via DocumentDataModel.noteModelMap!
    const noteParas = fDocument.getParagraphs(fnId!);
    expect(noteParas).toHaveLength(1);
    expect(noteParas[0]!.getText()).toBe('Primary archival source');

    const enId = fDocument.insertEndnote(12, 'Endnote commentary');
    expect(enId).toBeTruthy();
    expect(fDocument.getEndnotes()).toHaveLength(1);

    expect(
      fDocument.setFootnoteSettings({
        position: 'pageBottom',
        numberFormat: 'lowerRoman',
        startNumber: 2,
        restart: 'eachSect',
      })
    ).toBe(true);
    expect(fDocument.getFootnoteSettings()?.numberFormat).toBe('lowerRoman');

    // Verify HTML exporter sees synchronized notes
    const html = exportDocHtmlString(fDocument.save());
    expect(html).toContain('Primary archival source');
    expect(html).toContain('Endnote commentary');

    expect(fDocument.deleteFootnote(fnId!)).toBe(true);
    expect(fDocument.getFootnotes()).toHaveLength(0);
    expect(fDocument.deleteEndnote(enId!)).toBe(true);
    expect(fDocument.getEndnotes()).toHaveLength(0);

    univer.dispose();
  });

  it('supports Shapes, Charts (Builder + Comments), and Permissions', async () => {
    const { univer, univerAPI, fDocument } = createDocsTestHarness();

    const anchorPara = fDocument.getParagraphs()[0]!;
    const shape = fDocument.insertShape({
      shapeType: univerAPI.Enum.ShapeTypeEnum.RoundRect,
      placement: {
        anchor: {
          paragraphId: anchorPara.getId(),
          segmentId: anchorPara.getSegmentId(),
          position: univerAPI.Enum.DocShapeAnchorPosition.PARAGRAPH_END,
        },
        position: { horizontalOffset: 48, verticalOffset: 16 },
      },
      transform: { width: 200, height: 90, rotation: 15 },
    });
    expect(shape).not.toBeNull();
    shape!.getText().setText('KPI Badge').setColor('#1D4ED8').setBold(true);
    expect(shape!.getText().getText()).toBe('KPI Badge');
    shape!.setFormula({ formula: '=40+2' });
    expect(shape!.getText().getText()).toBe('42');
    await shape!.createCommentAsync('Check badge placement');
    expect((await shape!.listCommentsAsync()).length).toBeGreaterThanOrEqual(1);

    const chartInfo = fDocument
      .newChart(univerAPI.Enum.ChartTypeString.Line)
      .setSource([
        ['Quarter', 'ARR'],
        ['Q1', 120],
        ['Q2', 185],
      ])
      .setFloating()
      .setAbsolutePosition(80, 60)
      .setSize(480, 260)
      .setTitle('ARR Growth')
      .build();
    const fChart = await fDocument.insertChart(chartInfo);
    expect(fChart.unitId).toBe(fDocument.getId());
    expect(fChart.getDrawingId()).toBe(fChart.getId());
    expect(fChart.getInfo()?.title).toBe('ARR Growth');
    await fChart.setDataSource([
      ['Quarter', 'ARR'],
      ['Q3', 210],
      ['Q4', 260],
    ]);
    const rebuilt = fChart.toBuilder(univerAPI.Enum.ChartTypeString.Area).setSubtitle('H2').build();
    expect(await fChart.update(rebuilt)).toBe(true);
    expect(await fChart.exportImage()).toContain('data:image/svg+xml;base64,');
    await fChart.createCommentAsync('Verify Q4 projection');
    expect(fChart.getComments().length).toBeGreaterThanOrEqual(1);

    // Enterprise permission compatibility (`setReadOnly(true) === true` AND `await setReadOnly()`)
    const entDoc = univerAPI.getActiveEnterpriseDoc()!;
    expect(entDoc.getPermission().canEdit()).toBe(true);
    expect(entDoc.getPermission().setReadOnly(true)).toBe(true);
    expect(entDoc.getPermission().canEdit()).toBe(false);
    await entDoc.getPermission().setEditable(true);
    expect(entDoc.getPermission().canEdit()).toBe(true);

    univer.dispose();
  });

  it('supports canonical SDT commands, TOC commands, 12 Citation styles, TOA, FUniver exchange & Pro plugin classes', async () => {
    const { univer, univerAPI, fDocument, commandService } = createDocsTestHarness();

    // 1. Canonical SDT commands including `'docPartObj'` & repeating section duplicate/delete
    let docPartId = '';
    expect(
      commandService.syncExecuteCommand(InsertSdtCommand.id, {
        unitId: fDocument.getId(),
        kind: 'docPartObj',
        alias: 'Confidential Clause',
        docPart: { gallery: 'Legal Clauses', category: 'NDA', unique: true },
        initialValue: 'All materials remain strictly confidential.',
        onCreated: (id: string) => {
          docPartId = id;
        },
      })
    ).toBe(true);
    expect(docPartId).toBeTruthy();

    expect(
      commandService.syncExecuteCommand(UpdateSdtValueCommand.id, {
        unitId: fDocument.getId(),
        controlId: docPartId,
        value: 'Updated confidential clause.',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(UpdateSdtPropertiesCommand.id, {
        unitId: fDocument.getId(),
        controlId: docPartId,
        patch: { lock: 'contentLocked' },
      })
    ).toBe(true);

    const hitSdt = findSdtAtOffset(fDocument.save(), fDocument.save().body!.customRanges![0]!.startIndex);
    expect(hitSdt).not.toBeNull();
    expect(isSdtContentLocked(hitSdt!)).toBe(true);
    expect(isSdtWrapperLocked(hitSdt!)).toBe(false);

    expect(
      commandService.syncExecuteCommand(UpdateSdtPropertiesCommand.id, {
        unitId: fDocument.getId(),
        controlId: docPartId,
        patch: { lock: 'sdtContentLocked' },
      })
    ).toBe(true);
    const hitBothLocked = findSdtAtOffset(
      fDocument.save(),
      fDocument.save().body!.customRanges![0]!.startIndex
    );
    expect(isSdtContentLocked(hitBothLocked!)).toBe(true);
    expect(isSdtWrapperLocked(hitBothLocked!)).toBe(true);

    expect(
      commandService.syncExecuteCommand(RemoveSdtCommand.id, {
        unitId: fDocument.getId(),
        controlId: docPartId,
        force: true,
      })
    ).toBe(true);

    // Repeating section item duplicate/delete
    expect(
      commandService.syncExecuteCommand(InsertSdtCommand.id, {
        unitId: fDocument.getId(),
        id: 'rep_sec_1',
        kind: 'repeatingSection',
        alias: 'Signatories',
        initialValue: 'Signer Row 1',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(DuplicateRepeatingSdtItemCommand.id, {
        unitId: fDocument.getId(),
        controlId: 'rep_sec_1',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(DeleteRepeatingSdtItemCommand.id, {
        unitId: fDocument.getId(),
        controlId: 'rep_sec_1',
        itemIndex: 1,
      })
    ).toBe(true);

    // 2. Canonical TOC commands + `findTableOfContentsAtOffset`
    const h1 = fDocument.insertParagraph(0, '1. Architecture Overview');
    h1.setStyle({ namedStyleType: 2 as any });
    expect(
      commandService.syncExecuteCommand(InsertTableOfContentsCommand.id, {
        unitId: fDocument.getId(),
        offset: 0,
      })
    ).toBe(true);
    const tocRange = fDocument
      .save()
      .body?.customRanges?.find((r) => (r.properties as any)?.yudaoBlockKind === 'toc');
    expect(tocRange).toBeDefined();
    expect(findTableOfContentsAtOffset(fDocument.save(), tocRange!.startIndex)).not.toBeNull();
    expect(
      commandService.syncExecuteCommand(UpdateTableOfContentsCommand.id, {
        unitId: fDocument.getId(),
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(DeleteTableOfContentsCommand.id, {
        unitId: fDocument.getId(),
      })
    ).toBe(true);

    // 3. All 12 Citation styles & Table of Authorities (`generateDocTableOfAuthorities`)
    expect(DOC_CITATION_STYLES).toHaveLength(12);
    const sampleSource: IDocCitationSource = {
      id: 'src_roe',
      tag: 'Roe1973',
      author: 'Supreme Court',
      authors: ['Supreme Court'],
      title: 'Roe v. Wade, 410 U.S. 113',
      year: '1973',
      journal: 'U.S. Reports',
      volume: '410',
      pages: '113',
      authorityCategory: 'cases',
    };
    for (const style of DOC_CITATION_STYLES as readonly CitationStyle[]) {
      const marker = formatCitationMarker([sampleSource], ['src_roe'], style, { page: 115 });
      const bib = formatBibliographyEntry(sampleSource, 0, style);
      expect(marker.length).toBeGreaterThan(0);
      expect(bib.length).toBeGreaterThan(5);
    }

    const toaSnap = buildStructuredDocData({
      id: 'toa_doc',
      title: 'TOA Brief',
      paragraphs: [
        { segments: ['See Marbury v. Madison, 5 U.S. 137 (1803) and 28 U.S.C. § 1331.'] },
      ],
    });
    constentInsertField: {
      const ent = univerAPI.createEnterpriseDoc(toaSnap);
      ent.insertDocField('TA', '\\l "Marbury v. Madison, 5 U.S. 137 (1803)" \\s "Marbury" \\c 1', 4);
      ent.insertDocField('TA', '\\l "28 U.S.C. § 1331" \\s "28 USC 1331" \\c 2', 30);
      const toaRes = generateDocTableOfAuthorities(ent.save(), {
        insertIntoSnapshot: true,
        offset: 0,
        locale: 'en-US',
      });
      expect(toaRes.entries).toHaveLength(2);
      expect(toaRes.text).toContain('Cases');
      expect(toaRes.text).toContain('Statutes');
      expect(toaRes.snapshot?.body?.dataStream).toContain('Table of Authorities');
    }

    // 4. `FUniver` dual `importDocToUnitIdAsync` + snapshot JSON transform + `downloadFile`
    const jsonBlocks = await univerAPI.transformDocumentDataToSnapshotJsonAsync(fDocument.save());
    expect(jsonBlocks.snapshot.id).toBe(fDocument.getId());
    const roundTripped = await univerAPI.transformSnapshotJsonToDocumentDataAsync(jsonBlocks);
    expect(roundTripped.body?.dataStream).toBe(fDocument.save().body?.dataStream);

    const newUnitId = await univerAPI.importDocToUnitIdAsync('# Modern Imported Doc\n\nHello Pro', {
      format: 'md',
      docType: ExchangeDocType.MODERN,
    });
    expect(typeof newUnitId).toBe('string');
    expect(univerAPI.getDocument(newUnitId!)?.isModern()).toBe(true);

    const legacyReplaced = await univerAPI.importDocToUnitIdAsync(
      newUnitId!,
      '# Updated Legacy Overload\n\nUpdated text',
      { format: 'md' }
    );
    expect(legacyReplaced).toBe(true);
    expect(univerAPI.getDocument(newUnitId!)?.save().body?.dataStream).toContain(
      'Updated Legacy Overload'
    );

    expect(() =>
      univerAPI.downloadFile(new Uint8Array([1, 2, 3]), 'test-export', 'docx')
    ).not.toThrow();

    // 5. Canonical Pro plugin classes exist & expose `pluginName`
    const proPlugins = [
      UniverDocsCalloutPlugin,
      UniverDocsChartPlugin,
      UniverDocsCodePlugin,
      UniverDocsColumnPlugin,
      UniverDocsExchangeClientPlugin,
      UniverDocsFormulaPlugin,
      UniverDocsLatexPlugin,
      UniverDocsListPlugin,
      UniverDocsQuotePlugin,
      UniverDocsReferencePlugin,
      UniverDocsSdtPlugin,
      UniverDocsShapePlugin,
      UniverDocsTablePlugin,
      UniverDocsTocPlugin,
    ];
    for (const PluginCtor of proPlugins) {
      expect(typeof PluginCtor.pluginName).toBe('string');
      expect(PluginCtor.pluginName.length).toBeGreaterThan(5);
    }

    univer.dispose();
  });
});
