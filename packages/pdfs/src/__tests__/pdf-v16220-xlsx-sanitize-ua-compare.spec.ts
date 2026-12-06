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
import {
  PDFArray,
  PDFBool,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFRef,
  PDFString,
  StandardFonts,
} from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  AddPdfElementCommand,
  AddPdfPageCommand,
  AutoDetectPdfFormFieldsCommand,
  autoFixPdfAccessibilityUnit,
  buildPdfReadingOrderTree,
  computeWcagContrastRatio,
  convertPdfBytesToXlsxBytes,
  convertPdfUnitToDocxBytes,
  convertPdfUnitToXlsxBytes,
  createDefaultPdfUnitData,
  encryptPdfBytes,
  exportPdfBytes,
  inspectPdfAccessibility,
  type IPdfPageElement,
  PdfElementType,
  type PdfUnitModel,
  sanitizePdfBytes,
  SetPdfNativeTextSpansCommand,
  UniverPdfsPlugin,
} from '../index';

function parseStoredZipEntries(zipBytes: Uint8Array): Map<string, Uint8Array> {
  const entries = new Map<string, Uint8Array>();
  const dec = new TextDecoder();
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  let offset = 0;

  while (offset + 30 <= zipBytes.byteLength) {
    const sig = view.getUint32(offset, true);
    if (sig !== 0x04034b50) break;
    const compSize = view.getUint32(offset + 18, true);
    const nameLen = view.getUint16(offset + 26, true);
    const extraLen = view.getUint16(offset + 28, true);
    const nameStart = offset + 30;
    const dataStart = nameStart + nameLen + extraLen;
    const path = dec.decode(zipBytes.subarray(nameStart, nameStart + nameLen));
    entries.set(path, zipBytes.slice(dataStart, dataStart + compSize));
    offset = dataStart + compSize;
  }

  return entries;
}

const TINY_PNG_DATA_URL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

describe('Wave 1C: XLSX/DOCX Binary Converters, PDF Byte Sanitizer, PDF/UA Accessibility & AutoDetect Form Command (v1.6.220)', () => {
  it('converts IPdfDocumentData and PDF bytes into valid OOXML .xlsx and .docx archives with numeric cells, bold headers, cols & mergeCells', async () => {
    const unit = createDefaultPdfUnitData({
      id: 'xlsx-doc-unit',
      name: 'Annual Financial Statement',
    });
    const page1Id = unit.document.pageOrder[0];
    const page2Id = 'page-fin-2';
    unit.document.pageOrder.push(page2Id);
    unit.document.pages[page2Id] = {
      id: page2Id,
      title: 'Regional Summary',
      backgroundColor: '#FFFFFF',
    };

    unit.editState.elementsByPage[page1Id] = {
      'title-1': {
        id: 'title-1',
        type: PdfElementType.TEXT,
        name: 'Report Heading',
        content: '2026 Consolidated Revenue Ledger',
        style: { fontSize: 18, fontWeight: 'bold', color: '#1B1C1F' },
        transform: { left: 40, top: 32, width: 420, height: 28 },
      },
      'tbl-1': {
        id: 'tbl-1',
        type: PdfElementType.TABLE,
        name: 'Revenue Ledger',
        transform: { left: 40, top: 80, width: 480, height: 140 },
        columns: [
          { id: 'c1', header: 'Product Line', field: 'line', widthRatio: 3 },
          { id: 'c2', header: 'Units', field: 'units', widthRatio: 1, align: 'right' },
          { id: 'c3', header: 'Net Sales', field: 'sales', widthRatio: 2, align: 'right' },
        ],
        rows: [
          ['Enterprise Suite', '42', '$128,500.75'],
          ['Cloud Analytics', '105', '89400'],
          ['Serial Code Batch', '00192', '12.5'],
        ],
      },
    };
    unit.editState.elementOrderByPage[page1Id] = ['title-1', 'tbl-1'];

    unit.editState.elementsByPage[page2Id] = {
      'tbl-2': {
        id: 'tbl-2',
        type: PdfElementType.TABLE,
        name: 'Regional Breakdown',
        transform: { left: 40, top: 60, width: 420, height: 120 },
        columns: [
          { id: 'r1', header: 'Region', field: 'region', widthRatio: 2 },
          { id: 'r2', header: 'GrowthPct', field: 'growth', widthRatio: 1 },
        ],
        rows: [
          ['APAC', '24.8'],
          ['EMEA', '16.2'],
        ],
      },
    };
    unit.editState.elementOrderByPage[page2Id] = ['tbl-2'];

    // 1. Default per-table mode -> 2 worksheets (sheet1.xml, sheet2.xml)
    const xlsxBytes = convertPdfUnitToXlsxBytes(unit);
    expect(xlsxBytes[0]).toBe(0x50);
    expect(xlsxBytes[1]).toBe(0x4b);

    const zipEntries = parseStoredZipEntries(xlsxBytes);
    const dec = new TextDecoder();

    expect(zipEntries.has('[Content_Types].xml')).toBe(true);
    expect(zipEntries.has('_rels/.rels')).toBe(true);
    expect(zipEntries.has('xl/workbook.xml')).toBe(true);
    expect(zipEntries.has('xl/_rels/workbook.xml.rels')).toBe(true);
    expect(zipEntries.has('xl/styles.xml')).toBe(true);
    expect(zipEntries.has('xl/sharedStrings.xml')).toBe(true);
    expect(zipEntries.has('xl/worksheets/sheet1.xml')).toBe(true);
    expect(zipEntries.has('xl/worksheets/sheet2.xml')).toBe(true);

    const workbookXml = dec.decode(zipEntries.get('xl/workbook.xml')!);
    expect(workbookXml).toContain('name="Revenue Ledger"');
    expect(workbookXml).toContain('name="Regional Breakdown"');

    const stylesXml = dec.decode(zipEntries.get('xl/styles.xml')!);
    expect(stylesXml).toContain('<b/>');

    const sstXml = dec.decode(zipEntries.get('xl/sharedStrings.xml')!);
    expect(sstXml).toContain('2026 Consolidated Revenue Ledger');
    expect(sstXml).toContain('Product Line');
    expect(sstXml).toContain('Enterprise Suite');
    // Leading-zero identifier "00192" preserved as shared string rather than truncated integer
    expect(sstXml).toContain('00192');

    const sheet1Xml = dec.decode(zipEntries.get('xl/worksheets/sheet1.xml')!);
    // Merged title banner across A1:C1
    expect(sheet1Xml).toContain('<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>');
    // Custom column widths
    expect(sheet1Xml).toContain('<cols><col min="1" max="1"');
    // Bold header row (row 2 after title row 1) uses style s="1"
    expect(sheet1Xml).toContain('<c r="A2" t="s" s="1">');
    // Numeric cells emitted as <v> number without t="s"
    expect(sheet1Xml).toContain('<c r="B3" s="3"><v>42</v></c>');
    expect(sheet1Xml).toContain('<c r="C3" s="4"><v>128500.75</v></c>');
    expect(sheet1Xml).toContain('<c r="B4" s="3"><v>105</v></c>');
    expect(sheet1Xml).toContain('<c r="C4" s="3"><v>89400</v></c>');

    // 2. Round-trip raw PDF bytes -> convertPdfBytesToXlsxBytes (including encrypted PDF)
    const rawPdf = await PDFDocument.create();
    const helv = await rawPdf.embedFont(StandardFonts.Helvetica);
    const helvBold = await rawPdf.embedFont(StandardFonts.HelveticaBold);
    const pg = rawPdf.addPage([595, 842]);
    pg.drawText('Inventory Valuation Sheet', { x: 50, y: 780, size: 16, font: helvBold });
    pg.drawText('SKU', { x: 50, y: 740, size: 11, font: helvBold });
    pg.drawText('Stock', { x: 220, y: 740, size: 11, font: helvBold });
    pg.drawText('UnitCost', { x: 360, y: 740, size: 11, font: helvBold });
    pg.drawText('MTR-900', { x: 50, y: 716, size: 11, font: helv });
    pg.drawText('320', { x: 220, y: 716, size: 11, font: helv });
    pg.drawText('49.95', { x: 360, y: 716, size: 11, font: helv });
    const rawPdfBytes = await rawPdf.save();

    const encryptedPdfBytes = await encryptPdfBytes(rawPdfBytes, {
      enabled: true,
      userPassword: 'xlsx-open-pass',
      ownerPassword: 'xlsx-owner-pass',
    });

    const roundTripXlsx = await convertPdfBytesToXlsxBytes(encryptedPdfBytes, {
      password: 'xlsx-open-pass',
      sheetMode: 'per-page',
    });
    const rtZip = parseStoredZipEntries(roundTripXlsx);
    const rtSst = dec.decode(rtZip.get('xl/sharedStrings.xml')!);
    const rtSheet1 = dec.decode(rtZip.get('xl/worksheets/sheet1.xml')!);
    expect(rtSst).toContain('Inventory Valuation Sheet');
    expect(rtSst).toContain('MTR-900');
    expect(rtSheet1).toContain('<v>320</v>');
    expect(rtSheet1).toContain('<v>49.95</v>');
    expect(rtSheet1).toContain('<mergeCell ref="A1:C1"/>');

    // 3. Direct synchronous convertPdfUnitToDocxBytes(unit)
    const docxBytes = convertPdfUnitToDocxBytes(unit);
    const docxZip = parseStoredZipEntries(docxBytes);
    expect(docxZip.has('[Content_Types].xml')).toBe(true);
    expect(docxZip.has('word/document.xml')).toBe(true);
    expect(docxZip.has('word/styles.xml')).toBe(true);
    const docXml = dec.decode(docxZip.get('word/document.xml')!);
    expect(docXml).toContain('2026 Consolidated Revenue Ledger');
    expect(docXml).toContain('<w:tbl>');
    expect(docXml).toContain('Enterprise Suite');
  });

  it('strips /OpenAction, /AA, /Names->/JavaScript & /EmbeddedFiles, page /Annots JS/Launch, /Info, /Metadata & /PieceInfo via sanitizePdfBytes with exact counts', async () => {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const page = doc.addPage([595, 842]);
    page.drawText('Public Safe Contract Body', { x: 50, y: 760, size: 14, font });

    // Sensitive /Info metadata
    doc.setTitle('Public Contract Title');
    doc.setAuthor('Confidential Author Alice');
    doc.setCreator('Internal Authoring Suite');
    doc.setProducer('Internal PDF Producer');
    doc.setSubject('Private M&A Subject');
    doc.setKeywords(['secret', 'merger']);
    doc.setCreationDate(new Date('2026-05-01T00:00:00Z'));
    doc.setModificationDate(new Date('2026-05-02T00:00:00Z'));

    // Catalog /Metadata XMP & /PieceInfo
    const xmpBytes = new TextEncoder().encode('<x:xmpmeta>Secret XMP Payload</x:xmpmeta>');
    const xmpRef = doc.context.register(
      doc.context.stream(xmpBytes, { Type: 'Metadata', Subtype: 'XML' })
    );
    doc.catalog.set(PDFName.of('Metadata'), xmpRef);
    doc.catalog.set(
      PDFName.of('PieceInfo'),
      doc.context.obj({ PrivateApp: doc.context.obj({ Private: PDFString.of('HiddenEditorData') }) })
    );

    // 1. Catalog /OpenAction with JavaScript (1 action + 1 JS)
    const openJsActionRef = doc.context.register(
      doc.context.obj({
        Type: 'Action',
        S: 'JavaScript',
        JS: PDFString.of('app.alert("open-xss");'),
      })
    );
    doc.catalog.set(PDFName.of('OpenAction'), openJsActionRef);

    // 2. Catalog /Names -> /JavaScript (2 named scripts) & /EmbeddedFiles (1 embedded file)
    const namedJs1 = doc.context.register(
      doc.context.obj({ Type: 'Action', S: 'JavaScript', JS: PDFString.of('console.println("js1");') })
    );
    const namedJs2 = doc.context.register(
      doc.context.obj({ Type: 'Action', S: 'JavaScript', JS: PDFString.of('console.println("js2");') })
    );
    const efStreamRef = doc.context.register(
      doc.context.flateStream(new TextEncoder().encode('secret-attachment-payload'))
    );
    const filespecRef = doc.context.register(
      doc.context.obj({
        Type: 'Filespec',
        F: PDFString.of('secret.txt'),
        EF: doc.context.obj({ F: efStreamRef }),
      })
    );
    doc.catalog.set(
      PDFName.of('Names'),
      doc.context.obj({
        JavaScript: doc.context.obj({
          Names: doc.context.obj([PDFString.of('init1'), namedJs1, PDFString.of('init2'), namedJs2]),
        }),
        EmbeddedFiles: doc.context.obj({
          Names: doc.context.obj([PDFString.of('secret.txt'), filespecRef]),
        }),
      })
    );

    // 3. Page /AA (1 non-JS additional action) + Page /Annots (1 JS link annot + 1 Launch link annot)
    page.node.set(
      PDFName.of('AA'),
      doc.context.obj({
        O: doc.context.obj({ Type: 'Action', S: 'Named', N: 'NextPage' }),
      })
    );
    const jsAnnotRef = doc.context.register(
      doc.context.obj({
        Type: 'Annot',
        Subtype: 'Link',
        Rect: [50, 700, 200, 720],
        A: doc.context.obj({
          Type: 'Action',
          S: 'JavaScript',
          JS: PDFString.of('app.alert("annot-js");'),
        }),
      })
    );
    const launchAnnotRef = doc.context.register(
      doc.context.obj({
        Type: 'Annot',
        Subtype: 'Link',
        Rect: [50, 660, 200, 680],
        A: doc.context.obj({
          Type: 'Action',
          S: 'Launch',
          F: PDFString.of('cmd.exe'),
        }),
      })
    );
    page.node.set(PDFName.of('Annots'), doc.context.obj([jsAnnotRef, launchAnnotRef]));

    const dirtyBytes = await doc.save({ useObjectStreams: false });
    const { bytes: cleanBytes, report } = await sanitizePdfBytes(dirtyBytes);

    // Exact report counts:
    // JS = 1 (OpenAction) + 2 (Names/JavaScript) + 1 (jsAnnot) = 4
    // EmbeddedFiles = 1 (Names/EmbeddedFiles)
    // Actions = 1 (OpenAction) + 1 (Page /AA) + 1 (jsAnnot) + 1 (launchAnnot) = 4
    expect(report.pageCount).toBe(1);
    expect(report.removedJavaScriptCount).toBe(4);
    expect(report.removedEmbeddedFilesCount).toBe(1);
    expect(report.removedActionsCount).toBe(4);
    expect(report.clearedMetadataKeys).toEqual(
      expect.arrayContaining([
        'Author',
        'Creator',
        'Producer',
        'Subject',
        'Keywords',
        'CreationDate',
        'ModDate',
        'Metadata',
        'PieceInfo',
      ])
    );

    // Structural & physical verification on sanitized PDF
    const cleanDoc = await PDFDocument.load(cleanBytes, { updateMetadata: false });
    expect(cleanDoc.catalog.get(PDFName.of('OpenAction'))).toBeUndefined();
    expect(cleanDoc.catalog.get(PDFName.of('AA'))).toBeUndefined();
    expect(cleanDoc.catalog.get(PDFName.of('Names'))).toBeUndefined();
    expect(cleanDoc.catalog.get(PDFName.of('Metadata'))).toBeUndefined();
    expect(cleanDoc.catalog.get(PDFName.of('PieceInfo'))).toBeUndefined();
    expect(cleanDoc.getAuthor()).toBeUndefined();
    expect(cleanDoc.getCreator()).toBeUndefined();
    expect(cleanDoc.getProducer()).toBeUndefined();
    expect(cleanDoc.getSubject()).toBeUndefined();
    expect(cleanDoc.getTitle()).toBe('Public Contract Title');

    const cleanPage = cleanDoc.getPage(0);
    expect(cleanPage.node.get(PDFName.of('AA'))).toBeUndefined();
    const cleanAnnots = cleanPage.node.Annots();
    if (cleanAnnots) {
      for (let i = 0; i < cleanAnnots.size(); i++) {
        const aDict = cleanDoc.context.lookupMaybe(cleanAnnots.get(i), PDFDict);
        expect(aDict?.get(PDFName.of('A'))).toBeUndefined();
      }
    }

    // Swept indirect objects ensure stripped script & author strings are physically gone from bytes
    const rawCleanText = new TextDecoder('latin1').decode(cleanBytes);
    expect(rawCleanText).not.toContain('open-xss');
    expect(rawCleanText).not.toContain('annot-js');
    expect(rawCleanText).not.toContain('Confidential Author Alice');
    expect(rawCleanText).not.toContain('Secret XMP Payload');
  });

  it('builds multi-column reading order tree, detects all 6 PDF/UA issues, auto-fixes them, and exports taggedPdf /StructTreeRoot + /MarkInfo + /Lang', async () => {
    expect(computeWcagContrastRatio('#1B1C1F', '#FFFFFF')).toBeGreaterThan(14);
    expect(computeWcagContrastRatio('#CBD5E1', '#FFFFFF')).toBeLessThan(2);

    // Untidy unit intentionally containing all 6 accessibility defects + 2-column layout + table
    const defective = createDefaultPdfUnitData({
      id: 'ua-defective',
      name: 'Untitled PDF',
      locale: undefined,
    });
    const pid = defective.document.pageOrder[0];

    defective.editState.elementsByPage[pid] = {
      'h1-banner': {
        id: 'h1-banner',
        type: PdfElementType.TEXT,
        name: 'Doc Banner',
        content: 'Enterprise Compliance Policy',
        style: { fontSize: 22, fontWeight: 'bold', color: '#1B1C1F' },
        transform: { left: 40, top: 30, width: 500, height: 30 },
      },
      // Right column placed BEFORE left column in z-order to verify multi-column reading order sorting
      'col-right-1': {
        id: 'col-right-1',
        type: PdfElementType.TEXT,
        name: 'Right Col Top',
        content: 'Right column paragraph 1',
        style: { fontSize: 11, color: '#1B1C1F' },
        transform: { left: 320, top: 90, width: 220, height: 24 },
      },
      'col-right-2': {
        id: 'col-right-2',
        type: PdfElementType.TEXT,
        name: 'Right Col Bottom',
        content: 'Right column paragraph 2',
        style: { fontSize: 11, color: '#1B1C1F' },
        transform: { left: 320, top: 130, width: 220, height: 24 },
      },
      'col-left-h3-skip': {
        id: 'col-left-h3-skip',
        type: PdfElementType.TEXT,
        name: 'Skipped H3',
        content: 'Section 1.1 Subclause',
        // 14.5pt maps to H3 -> skips H2 directly after 22pt H1!
        style: { fontSize: 14.5, fontWeight: 'bold', color: '#1B1C1F' },
        transform: { left: 40, top: 90, width: 220, height: 24 },
      },
      'col-left-low-contrast': {
        id: 'col-left-low-contrast',
        type: PdfElementType.TEXT,
        name: 'Faint Caption',
        content: 'Low contrast grey note on white paper',
        style: { fontSize: 11, color: '#CBD5E1', backgroundColor: '#FFFFFF' },
        transform: { left: 40, top: 130, width: 220, height: 24 },
      },
      'img-no-alt': {
        id: 'img-no-alt',
        type: PdfElementType.IMAGE,
        name: 'Org Chart',
        src: TINY_PNG_DATA_URL,
        transform: { left: 40, top: 190, width: 120, height: 80 },
      },
      'form-no-label': {
        id: 'form-no-label',
        type: PdfElementType.TEXT,
        name: 'Text',
        formFieldName: 'employee_id',
        content: '',
        style: { fontSize: 11, color: '#1B1C1F' },
        transform: { left: 200, top: 200, width: 140, height: 24 },
      },
      'tbl-audit': {
        id: 'tbl-audit',
        type: PdfElementType.TABLE,
        name: 'Control Matrix',
        transform: { left: 40, top: 300, width: 500, height: 100 },
        columns: [
          { id: 'c1', header: 'Control ID', field: 'cid', widthRatio: 1 },
          { id: 'c2', header: 'Status', field: 'status', widthRatio: 2 },
        ],
        rows: [['ISO-01', 'Verified']],
      },
    };
    defective.editState.elementOrderByPage[pid] = [
      'h1-banner',
      'col-right-1',
      'col-right-2',
      'col-left-h3-skip',
      'col-left-low-contrast',
      'img-no-alt',
      'form-no-label',
      'tbl-audit',
    ];

    // 1. Multi-column reading order check: Banner -> Left Column (top-to-bottom) -> Right Column (top-to-bottom) -> Bottom items
    const tree = buildPdfReadingOrderTree(defective);
    const orderedIds = tree.map((n) => n.elementId);
    expect(orderedIds.slice(0, 5)).toEqual([
      'h1-banner',
      'col-left-h3-skip',
      'col-left-low-contrast',
      'col-right-1',
      'col-right-2',
    ]);
    const tableNode = tree.find((n) => n.elementId === 'tbl-audit');
    expect(tableNode?.role).toBe('Table');
    expect(tableNode?.children?.[0].role).toBe('TR');
    expect(tableNode?.children?.[0].children?.map((c) => c.role)).toEqual(['TH', 'TH']);
    expect(tableNode?.children?.[1].children?.map((c) => c.role)).toEqual(['TD', 'TD']);

    // 2. Accessibility inspection catches all 6 required issue codes
    const reportBefore = inspectPdfAccessibility(defective);
    expect(reportBefore.compliant).toBe(false);
    const codesBefore = reportBefore.issues.map((i) => i.code);
    expect(codesBefore).toEqual(
      expect.arrayContaining([
        'MISSING_DOCUMENT_TITLE',
        'MISSING_DOCUMENT_LANG',
        'FIGURE_MISSING_ALT_TEXT',
        'FORM_FIELD_MISSING_LABEL',
        'LOW_TEXT_CONTRAST',
        'HEADING_ORDER_SKIP',
      ])
    );

    // 3. Auto-fix resolves all 6 issue categories
    const fixed = autoFixPdfAccessibilityUnit(defective, {
      defaultLang: 'zh-CN',
      generateFallbackAltText: true,
    });
    const reportAfter = inspectPdfAccessibility(fixed);
    expect(reportAfter.issues).toEqual([]);
    expect(reportAfter.compliant).toBe(true);
    expect(reportAfter.lang).toBe('zh-CN');
    expect(reportAfter.taggedPdf).toBe(true);

    // 4. Export with options.taggedPdf = true and verify /Lang, /MarkInfo, /ViewerPreferences & /StructTreeRoot
    const taggedBytes = await exportPdfBytes(defective, undefined, {
      taggedPdf: true,
      lang: 'zh-CN',
    });
    const taggedDoc = await PDFDocument.load(taggedBytes);
    expect((taggedDoc.catalog.get(PDFName.of('Lang')) as PDFString).decodeText()).toBe('zh-CN');

    const markInfo = taggedDoc.context.lookup(taggedDoc.catalog.get(PDFName.of('MarkInfo')), PDFDict);
    expect(markInfo.get(PDFName.of('Marked'))).toBe(PDFBool.True);

    const viewerPrefs = taggedDoc.context.lookup(
      taggedDoc.catalog.get(PDFName.of('ViewerPreferences')),
      PDFDict
    );
    expect(viewerPrefs.get(PDFName.of('DisplayDocTitle'))).toBe(PDFBool.True);

    const structTreeRoot = taggedDoc.context.lookup(
      taggedDoc.catalog.get(PDFName.of('StructTreeRoot')),
      PDFDict
    );
    expect((structTreeRoot.get(PDFName.of('Type')) as PDFName).decodeText()).toBe('StructTreeRoot');
    expect(structTreeRoot.get(PDFName.of('ParentTree'))).toBeInstanceOf(PDFRef);
    expect(structTreeRoot.get(PDFName.of('RoleMap'))).toBeInstanceOf(PDFRef);

    // Also verify nested Table -> TR -> TH/TD StructElem hierarchy
    const rootKids = taggedDoc.context.lookup(structTreeRoot.get(PDFName.of('K')), PDFArray);
    const docElem = taggedDoc.context.lookup(rootKids.get(0), PDFDict);
    const docKids = taggedDoc.context.lookup(docElem.get(PDFName.of('K')), PDFArray);
    let foundTableWithTr = false;
    for (let i = 0; i < docKids.size(); i++) {
      const kDict = taggedDoc.context.lookup(docKids.get(i), PDFDict);
      if ((kDict.get(PDFName.of('S')) as PDFName).decodeText() === 'Table') {
        const tblKids = taggedDoc.context.lookup(kDict.get(PDFName.of('K')), PDFArray);
        expect(tblKids.size()).toBeGreaterThanOrEqual(3); // [mcid, TR(head), TR(row0)]
        const trHead = taggedDoc.context.lookup(tblKids.get(1), PDFDict);
        expect((trHead.get(PDFName.of('S')) as PDFName).decodeText()).toBe('TR');
        const thKids = taggedDoc.context.lookup(trHead.get(PDFName.of('K')), PDFArray);
        const firstTh = taggedDoc.context.lookup(thKids.get(0), PDFDict);
        expect((firstTh.get(PDFName.of('S')) as PDFName).decodeText()).toBe('TH');
        expect((firstTh.get(PDFName.of('ActualText')) as PDFHexString).decodeText()).toBe('Control ID');
        foundTableWithTr = true;
      }
    }
    expect(foundTableWithTr).toBe(true);
  });

  it('executes AutoDetectPdfFormFieldsCommand with Undo/Redo and exposes toDocxBytes / toXlsxBytes / toPptxBytes on FPdf', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const instanceService = injector.get(IUniverInstanceService);

    const unitModel = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
      UniverInstanceType.UNIVER_PDF,
      { id: 'fpdf-wave1c', name: 'Application Form' }
    );
    instanceService.focusUnit(unitModel.getUnitId());

    commandService.syncExecuteCommand(AddPdfPageCommand.id);
    const [p1, p2] = unitModel.getPageOrder();

    commandService.syncExecuteCommand(SetPdfNativeTextSpansCommand.id, {
      unitId: unitModel.getUnitId(),
      nativeTextSpansByPage: {
        [p1]: [
          {
            id: 'sp-1',
            pageId: p1,
            pageIndex: 0,
            text: 'Applicant Name:',
            left: 48,
            top: 80,
            width: 96,
            height: 16,
            fontSize: 12,
          },
          {
            id: 'sp-2',
            pageId: p1,
            pageIndex: 0,
            text: '[ ] Agree to Terms',
            left: 48,
            top: 120,
            width: 120,
            height: 16,
            fontSize: 12,
          },
        ],
        [p2]: [
          {
            id: 'sp-3',
            pageId: p2,
            pageIndex: 1,
            text: 'Authorized Signature: ________',
            left: 48,
            top: 200,
            width: 190,
            height: 18,
            fontSize: 12,
          },
        ],
      },
    });

    let detectedViaCmd: IPdfPageElement[] = [];
    expect(
      commandService.syncExecuteCommand(AutoDetectPdfFormFieldsCommand.id, {
        unitId: unitModel.getUnitId(),
        scope: 'all',
        onDetected: (els: IPdfPageElement[]) => {
          detectedViaCmd = els;
        },
      })
    ).toBe(true);

    expect(detectedViaCmd).toHaveLength(3);
    expect(unitModel.getPageElementsOrdered(p1)).toHaveLength(2);
    expect(unitModel.getPageElementsOrdered(p2)).toHaveLength(1);
    expect(unitModel.getPageElementsOrdered(p2)[0].type).toBe(PdfElementType.SIGNATURE);

    // Undo removes all 3 auto-detected elements; Redo restores them
    expect(await commandService.executeCommand(UndoCommand.id)).toBe(true);
    expect(unitModel.getPageElementsOrdered(p1)).toHaveLength(0);
    expect(unitModel.getPageElementsOrdered(p2)).toHaveLength(0);

    expect(await commandService.executeCommand(RedoCommand.id)).toBe(true);
    expect(unitModel.getPageElementsOrdered(p1)).toHaveLength(2);
    expect(unitModel.getPageElementsOrdered(p2)).toHaveLength(1);

    // Verify FPdf facade methods
    const fPdf = univerAPI.getActivePdf()!;
    expect(fPdf).toBeTruthy();

    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId: p1,
      elementType: PdfElementType.TABLE,
      element: {
        id: 'fpdf-tbl',
        name: 'Fee Schedule',
        columns: [
          { id: 'c1', header: 'Item', field: 'item', widthRatio: 2 },
          { id: 'c2', header: 'Fee', field: 'fee', widthRatio: 1 },
        ],
        rows: [['Filing Fee', '250']],
      },
    });

    const docxBytes = fPdf.toDocxBytes();
    const xlsxBytes = fPdf.toXlsxBytes();
    const pptxBytes = fPdf.toPptxBytes();

    expect(parseStoredZipEntries(docxBytes).has('word/document.xml')).toBe(true);
    expect(parseStoredZipEntries(xlsxBytes).has('xl/workbook.xml')).toBe(true);
    expect(parseStoredZipEntries(pptxBytes).has('ppt/presentation.xml')).toBe(true);

    const accReport = fPdf.inspectAccessibility();
    expect(accReport.tagTree.length).toBeGreaterThan(0);
    fPdf.autoFixAccessibility({ defaultLang: 'zh-CN' });
    expect(fPdf.inspectAccessibility().compliant).toBe(true);

    const sanitized = await fPdf.sanitizeBytes();
    expect(sanitized.bytes.byteLength).toBeGreaterThan(100);
    expect(sanitized.report.pageCount).toBe(2);

    univer.dispose();
  });
});
